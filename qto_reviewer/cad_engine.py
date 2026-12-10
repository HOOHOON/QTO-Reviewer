import ctypes
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
from collections import Counter, defaultdict
from typing import Any, Callable, Dict, List, Optional, Tuple

from .models import AuditIssue, RebarRowSummary

REBAR_DIA_RE = re.compile(r"(?<![A-Za-z])(?:SHD|UHD|HD|SD|H|D)(10|13|16|19|22|25|29|32|35|38|41)(?!\d)", re.IGNORECASE)
STEEL_SPEC_RE = re.compile(r"(?<![A-Za-z])(H|LS|L|S)\s*-?\s*(\d+(?:\.\d+)?)\s*[x×\*]\s*(\d+(?:\.\d+)?)(?:\s*[x×\*]\s*(\d+(?:\.\d+)?))?(?:\s*[x×\*]\s*(\d+(?:\.\d+)?))?", re.IGNORECASE)
BARE_HBEAM_RE = re.compile(r"(?<!\d)(\d{3})\s*[x×\*]\s*(\d{3})\s*[x×\*]\s*(\d+(?:\.\d+)?)\s*[x×\*]\s*(\d+(?:\.\d+)?)(?!\d)", re.IGNORECASE)
SUBTITLE_TAG_RE = re.compile(r"(#\d+|A\d+|P\d+|발진|도달|분기구|환기구|집수정)")
NUM_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^-?\d+(?:\.\d+)?$")


def is_cad_unit_weight_mismatch(material_type: str, cad_uw: Optional[float], ks_uw: Optional[float]) -> bool:
    """Unified KS unit-weight mismatch criterion shared by CADAuditor and Excel exporter."""
    if cad_uw is None or ks_uw is None or ks_uw <= 1e-6:
        return False
    rel_err = abs(cad_uw - ks_uw) / ks_uw
    if material_type == "STEEL":
        return rel_err > 0.03
    return rel_err > 0.025 and abs(cad_uw - ks_uw) > 0.015


def detect_dxf_encoding(dxf_path: str) -> str:
    """Detect whether an ASCII DXF is UTF-8 or legacy Korean CP949 (ANSI_949)."""
    try:
        with open(dxf_path, "rb") as fb:
            head = fb.read(65536)
        if b"ANSI_949" in head:
            try:
                head.decode("utf-8")
            except UnicodeDecodeError:
                return "cp949"
        try:
            head.decode("utf-8")
            return "utf-8"
        except UnicodeDecodeError:
            return "cp949"
    except Exception:
        return "utf-8"


def _dxf_has_eof(dxf_path: str) -> bool:
    """Verify converted DXF actually reached EOF (prevents caching truncated ODA outputs)."""
    try:
        sz = os.path.getsize(dxf_path)
        if sz <= 100:
            return False
        with open(dxf_path, "rb") as fb:
            fb.seek(max(0, sz - 128))
            tail = fb.read(128)
        return b"EOF" in tail
    except Exception:
        return False


def load_common_rules() -> Dict[str, Any]:
    rule_path = os.path.join(os.path.dirname(__file__), "rules", "common_ks.json")
    with open(rule_path, "r", encoding="utf-8") as fp:
        return json.load(fp)


def find_oda_converter() -> Optional[str]:
    candidates = glob.glob(r"C:\Program Files\ODA\*\ODAFileConverter.exe") + \
                 glob.glob(r"C:\Program Files (x86)\ODA\*\ODAFileConverter.exe")
    if candidates:
        candidates.sort(reverse=True)
        return candidates[0]
    return shutil.which("ODAFileConverter")


def _hide_process_windows(target_pid: int) -> None:
    """Belt-and-suspenders Win32 guard to keep ODAFileConverter Qt GUI windows completely hidden."""
    if os.name != "nt":
        return
    try:
        user32 = ctypes.windll.user32
        enum_proc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _cb(hwnd, _lparam):
            pid = ctypes.c_ulong()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value == target_pid and user32.IsWindowVisible(hwnd):
                user32.ShowWindow(hwnd, 0)  # SW_HIDE
            return True

        user32.EnumWindows(enum_proc(_cb), 0)
    except Exception:
        pass


def batch_convert_dwgs_to_dxf(
    dwg_files: List[str],
    cache_dir: str,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, str]:
    """
    Batch-convert DWG files to ACAD2018 ASCII DXF using ODAFileConverter completely hidden
    (zero GUI popup!), caching by (path, size, mtime) so repeat runs are instant.
    Calls optional progress_cb(done_count, total_count, detail_text) live during conversion.
    Returns {original_dwg_path: dxf_path}.
    """
    os.makedirs(cache_dir, exist_ok=True)
    result: Dict[str, str] = {}
    need_convert: List[Tuple[str, str, str]] = []  # (src, staged_name, final_dxf_path)

    for src in dwg_files:
        if src.lower().endswith(".dxf"):
            if os.path.isfile(src):
                result[src] = src
            continue
        try:
            st = os.stat(src)
        except OSError:
            continue
        sig = hashlib.md5(f"{src}|{st.st_size}|{st.st_mtime}".encode("utf-8")).hexdigest()[:12]
        base = os.path.splitext(os.path.basename(src))[0]
        safe_base = re.sub(r'[<>:"/\\|?*]', "_", base)[:60]
        final_dxf = os.path.join(cache_dir, f"{safe_base}_{sig}.dxf")
        if os.path.exists(final_dxf) and _dxf_has_eof(final_dxf):
            result[src] = final_dxf
        else:
            need_convert.append((src, f"{safe_base}_{sig}.dwg", final_dxf))

    total_dwgs = len(dwg_files)
    cached_cnt = len(result)
    if not need_convert:
        if progress_cb and total_dwgs:
            progress_cb(total_dwgs, total_dwgs, f"도면 캐시 재사용 ({total_dwgs}개 즉시 준비)")
        return result

    oda = find_oda_converter()
    if not oda:
        return result

    stage_in = tempfile.mkdtemp(prefix="_stage_in_", dir=cache_dir)
    stage_out = tempfile.mkdtemp(prefix="_stage_out_", dir=cache_dir)

    try:
        staged_to_src: Dict[str, str] = {}
        staged_need: List[Tuple[str, str, str]] = []
        for src, staged_dwg, final_dxf in need_convert:
            try:
                shutil.copy2(src, os.path.join(stage_in, staged_dwg))
                staged_to_src[os.path.splitext(staged_dwg)[0].lower() + ".dxf"] = src
                staged_need.append((src, staged_dwg, final_dxf))
            except OSError:
                continue

        if not staged_need:
            return result

        if progress_cb:
            progress_cb(cached_cnt, total_dwgs, f"백그라운드 도면 변환 시작 (신규 {len(staged_need)}개 / 전체 {total_dwgs}개)")

        try:
            si = None
            if os.name == "nt":
                si = subprocess.STARTUPINFO()
                si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                si.wShowWindow = 0  # SW_HIDE — suppresses ODA Qt GUI window cleanly!

            proc = subprocess.Popen(
                [oda, stage_in, stage_out, "ACAD2018", "DXF", "0", "1", "*.dwg"],
                startupinfo=si,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            t_start = time.time()
            last_reported = -1
            while proc.poll() is None:
                _hide_process_windows(proc.pid)
                if progress_cb:
                    try:
                        dxf_entries = [fn for fn in os.listdir(stage_out) if fn.lower().endswith(".dxf")]
                        done_now = len(dxf_entries)
                    except Exception:
                        dxf_entries = []
                        done_now = 0
                    if done_now != last_reported:
                        last_reported = done_now
                        latest_hint = ""
                        if dxf_entries:
                            try:
                                newest = max(dxf_entries, key=lambda fn: os.path.getmtime(os.path.join(stage_out, fn)))
                                orig_p = staged_to_src.get(newest.lower(), "")
                                if orig_p:
                                    latest_hint = f" · 최근: {os.path.basename(orig_p)}"
                            except Exception:
                                pass
                        progress_cb(
                            min(cached_cnt + done_now, total_dwgs),
                            total_dwgs,
                            f"백그라운드 도면 변환 중 ({done_now}/{len(staged_need)}개 완료{latest_hint})",
                        )
                if time.time() - t_start > 300:
                    try:
                        proc.kill()
                        proc.wait(timeout=5)
                    except Exception:
                        pass
                    break
                time.sleep(0.12)
        except Exception:
            pass

        for src, staged_dwg, final_dxf in staged_need:
            out_name = os.path.splitext(staged_dwg)[0] + ".dxf"
            out_path = os.path.join(stage_out, out_name)
            if os.path.exists(out_path) and _dxf_has_eof(out_path):
                try:
                    shutil.move(out_path, final_dxf)
                    result[src] = final_dxf
                except OSError:
                    pass

        if progress_cb:
            progress_cb(len(result), total_dwgs, f"도면 변환 완료 ({len(result)}/{total_dwgs}개)")
    finally:
        shutil.rmtree(stage_in, ignore_errors=True)
        shutil.rmtree(stage_out, ignore_errors=True)
    return result


def _clean_dxf_text(s: str) -> str:
    if not s:
        return ""
    s = (
        s.replace("\\P", " ")
        .replace("\\~", " ")
        .replace("%%C", "Ø").replace("%%c", "Ø")
        .replace("%%D", "°").replace("%%d", "°")
        .replace("%%P", "±").replace("%%p", "±")
    )
    # Strip AutoCAD underline/overline toggles (%%U, %%O) and MTEXT non-semicolon toggles (\L, \l, \O, \o, \K, \k)
    s = re.sub(r"%%[UuOo]", "", s)
    s = re.sub(r"\\[LlOoKk]", "", s)
    # Decode AutoCAD \U+XXXX unicode escapes
    s = re.sub(r"\\U\+([0-9A-Fa-f]{4})", lambda m: chr(int(m.group(1), 16)), s)
    # Preserve stacked fractions/superscripts like m\S2^; -> m2, \S1/2; -> 1/2
    s = re.sub(
        r"\\S([^;^#/]*)[/^#]([^;]*);",
        lambda m: (f"{m.group(1)}/{m.group(2)}" if (m.group(1) and m.group(2)) else (m.group(1) or m.group(2))),
        s,
    )
    # Strip semicolon-terminated MTEXT formatting codes (\H0.8x;, \A1;, \f...;, \C...;, \W...;, \Q...;, \T...;, \p...;)
    s = re.sub(r"\\[AaCcFfHhPpQqTtWw][^;]*;", "", s)
    s = s.replace("{", "").replace("}", "")
    return re.sub(r"\s+", " ", s).strip()


def _parse_float(s: str) -> Optional[float]:
    if not s:
        return None
    t = s.strip().replace(",", "")
    if NUM_RE.fullmatch(t):
        try:
            return float(t)
        except Exception:
            return None
    return None


def fast_stream_dxf_texts_and_inserts(dxf_path: str) -> Tuple[List[Tuple[str, float, float]], List[Tuple[float, float, str, float]]]:
    """
    Ultra-fast streaming parser for ASCII DXF ENTITIES section (~1s for 150MB DXF!).
    Returns:
      inserts: [(block_name, x, y)]
      texts:   [(x, y, clean_text, height)]
    """
    inserts: List[Tuple[str, float, float]] = []
    texts: List[Tuple[float, float, str, float]] = []
    in_entities = False
    cur_type: Optional[str] = None
    cur_data: Dict[str, str] = {}

    dxf_enc = detect_dxf_encoding(dxf_path)
    with open(dxf_path, "r", encoding=dxf_enc, errors="replace") as fp:
        while True:
            cl = fp.readline()
            if not cl:
                break
            vl = fp.readline()
            if not vl:
                break
            code = cl.strip()
            val = vl.rstrip("\r\n")

            if code == "0":
                if cur_type == "INSERT":
                    try:
                        inserts.append((cur_data.get("2", ""), float(cur_data.get("10", 0)), float(cur_data.get("20", 0))))
                    except Exception:
                        pass
                elif cur_type in ("TEXT", "MTEXT"):
                    raw_t = (cur_data.get("3", "") + cur_data.get("1", "")).strip()
                    clean_t = _clean_dxf_text(raw_t)
                    if clean_t:
                        try:
                            # Per DXF spec, justified TEXT (72!=0 or 73!=0) uses alignment point (11, 21)
                            use_align = (
                                cur_type == "TEXT"
                                and "11" in cur_data and "21" in cur_data
                                and (int(float(cur_data.get("72", "0") or 0)) != 0 or int(float(cur_data.get("73", "0") or 0)) != 0)
                            )
                            tx = float(cur_data["11"]) if use_align else float(cur_data.get("10", 0))
                            ty = float(cur_data["21"]) if use_align else float(cur_data.get("20", 0))
                            texts.append((
                                tx,
                                ty,
                                clean_t,
                                float(cur_data.get("40", 150)),
                            ))
                        except Exception:
                            pass
                cur_type = None
                cur_data = {}

                if val == "SECTION":
                    c2 = fp.readline().strip()
                    v2 = fp.readline().strip()
                    if c2 == "2" and v2 == "ENTITIES":
                        in_entities = True
                elif val == "ENDSEC" and in_entities:
                    break
                elif in_entities and val in ("INSERT", "TEXT", "MTEXT"):
                    cur_type = val
            elif cur_type is not None:
                if code == "3" and cur_type == "MTEXT":
                    cur_data["3"] = cur_data.get("3", "") + val
                elif code in ("1", "2", "10", "20", "11", "21", "40", "72", "73"):
                    cur_data[code] = val

    return inserts, texts


def _normalize_steel_spec(txt: str, allow_bare_h: bool = False) -> Optional[str]:
    up = (txt or "").upper()
    m = STEEL_SPEC_RE.search(up)
    if m:
        prefix = m.group(1).upper()
        dims = [g for g in m.groups()[1:] if g]
        return f"{prefix}-{'X'.join(dims)}"
    if allow_bare_h:
        m2 = BARE_HBEAM_RE.search(up)
        if m2:
            return f"H-{'X'.join(m2.groups())}"
    return None


_CAD_CONC_NOTE_RE = re.compile(
    r"(?:fck\s*[:=]?\s*\d{2}\s*MPa|(?:20|25|40)\s*-\s*(?:18|21|24|27|30|35|40|45|50)\s*-\s*(?:8|12|15|18|21))",
    re.IGNORECASE,
)
_CAD_REBAR_GRADE_RE = re.compile(r"\bSD\s*(?:300|350|400|500|600)\b", re.IGNORECASE)
_CAD_STEEL_GRADE_RE = re.compile(r"\b(?:SM\d{3}[A-Z]?|SS\d{3}|SHN\d{3}|STP\d{3}|STK\d{3}|SPSR\d{3}|HSB\d{3})\b", re.IGNORECASE)
_CAD_NOTE_KW = (
    "fck", "mpa", "sd400", "sd500", "sd600", "피복", "할증", "방수", "지수",
    "신축이음", "교량받침", "그라우팅", "주입", "연장", "경간", "설계기준",
    "콘크리트", "가시설", "말뚝", "숏크리트", "록볼트", "계측", "배수",
    "공법", "일반사항", "강종", "강재", "지반", "지하수위", "발파", "무근",
)


def _extract_cad_design_notes(fname: str, texts: List[Tuple[float, float, str, float]]) -> Dict[str, Any]:
    """Extract concrete strength, rebar/steel grades, and concise engineering NOTE lines from DXF texts."""
    conc_specs: List[str] = []
    rebar_grades: List[str] = []
    steel_grades: List[str] = []
    notes: List[str] = []
    seen_c, seen_r, seen_s, seen_n = set(), set(), set(), set()

    for _, _, raw_txt, _ in texts:
        s = re.sub(r"\s+", " ", (raw_txt or "")).strip()
        if len(s) < 4 or len(s) > 140:
            continue
        for m in _CAD_CONC_NOTE_RE.finditer(s):
            tok = re.sub(r"\s+", "", m.group(0))
            if tok.upper() not in seen_c:
                seen_c.add(tok.upper())
                conc_specs.append(tok)
        for m in _CAD_REBAR_GRADE_RE.finditer(s):
            tok = re.sub(r"\s+", "", m.group(0)).upper()
            if tok not in seen_r:
                seen_r.add(tok)
                rebar_grades.append(tok)
        for m in _CAD_STEEL_GRADE_RE.finditer(s):
            tok = m.group(0).upper()
            if tok not in seen_s:
                seen_s.add(tok)
                steel_grades.append(tok)
        if len(notes) < 8 and 10 <= len(s) <= 110:
            low = s.lower()
            if any(k in low for k in _CAD_NOTE_KW):
                # Skip pure table/dimension noise (mostly digits/punctuation)
                alpha_cnt = sum(1 for ch in s if ch.isalpha() or ("\uac00" <= ch <= "\ud7a3"))
                if alpha_cnt >= 4 and s not in seen_n:
                    seen_n.add(s)
                    notes.append(s)

    return {
        "file": fname,
        "concrete_specs": conc_specs[:8],
        "rebar_grades": rebar_grades[:6],
        "steel_grades": steel_grades[:8],
        "notes": notes,
    }


class CADAuditor:
    """
    Universal CAD material-table & geometry auditor.
    Works across power tunnels, bridges, culverts, and exploded title-block drawings.
    """

    def __init__(self):
        self.common_rules = load_common_rules()
        self.ks_rebar: Dict[str, float] = self.common_rules["ks_rebar_unit_weight_kg_per_m"]
        self.ks_steel: Dict[str, float] = {
            k.upper(): v for k, v in self.common_rules["ks_steel_section_unit_weight_kg_per_m"].items()
        }
        self._issue_seq = 0

    def _next_id(self) -> str:
        self._issue_seq += 1
        return f"CAD-{self._issue_seq:04d}"

    def audit_dxf_file(self, original_dwg_path: str, dxf_path: str) -> Tuple[List[AuditIssue], List[RebarRowSummary], Dict[str, Any]]:
        fname = os.path.basename(original_dwg_path)
        inserts, texts = fast_stream_dxf_texts_and_inserts(dxf_path)

        # Count title blocks generically
        tb_count = sum(1 for blk, _, _ in inserts if any(k in blk.upper() for k in ("도각", "도곽", "TITLE", "BORDER", "FRAME")))
        meta = {
            "file": fname,
            "inserts": len(inserts),
            "texts": len(texts),
            "title_blocks": tb_count,
            "design_notes": _extract_cad_design_notes(fname, texts),
        }

        issues: List[AuditIssue] = []
        summaries: List[RebarRowSummary] = []

        # Anchor-based detection of ALL rebar & steel material tables in the DXF!
        # Works even when 57 drawings are in one DWG OR when title blocks are exploded!
        uw_anchors = [
            t for t in texts
            if any(k in t[2].replace(" ", "").upper() for k in ("단위중량", "단위무게", "단중", "UNITWT", "UNITWEIGHT"))
        ]

        if not uw_anchors:
            return issues, summaries, meta

        # Estimate fallback median text height
        heights = sorted(t[3] for t in texts if 0.5 <= t[3] <= 2000)
        med_h = heights[len(heights) // 2] if heights else 150.0

        # Scale-invariant anchor deduplication (using each anchor's OWN text height ah!)
        dedup_anchors: List[Tuple[float, float, str, float]] = []
        for a in sorted(uw_anchors, key=lambda x: (-x[1], x[0])):
            ah_eff = a[3] if 0.5 <= a[3] <= 2000 else med_h
            if not any(abs(a[0] - b[0]) < ah_eff * 5.0 and abs(a[1] - b[1]) < ah_eff * 2.8 for b in dedup_anchors):
                dedup_anchors.append((a[0], a[1], a[2], ah_eff))

        # Pass 1: Extract each table's scale-invariant header columns & horizontal span
        table_specs: List[Dict[str, Any]] = []
        for ax, ay, atxt, ah in dedup_anchors:
            hdr_band = [
                t for t in texts
                if abs(t[1] - ay) <= ah * 2.8 and (ax - ah * 62.0) <= t[0] <= (ax + ah * 42.0)
            ]
            col_x: Dict[str, float] = {"uw": ax}
            len_header_is_mm = False
            len_header_is_cm = False
            for hx, hy, htxt, _ in hdr_band:
                hc = htxt.replace(" ", "")
                hcl = hc.lower()
                if any(k in hc for k in ("직경", "규격", "호칭", "치수")) or hcl in ("dia", "size", "spec"):
                    if "spec" not in col_x or abs(hx - ax) < abs(col_x["spec"] - ax):
                        col_x["spec"] = hx
                elif any(k in hc for k in ("총길이", "전체길이", "합계길이")) or "totallen" in hcl:
                    if "tot_len" not in col_x or abs(hx - ax) < abs(col_x["tot_len"] - ax):
                        col_x["tot_len"] = hx
                elif any(k in hc for k in ("총중량", "총무게", "정미중량", "중량합계")) or "totalwt" in hcl:
                    if "tot_w" not in col_x or abs(hx - ax) < abs(col_x["tot_w"] - ax):
                        col_x["tot_w"] = hx
                elif any(k in hc for k in ("할증수량", "할증중량", "할증포함", "설계중량")):
                    if "add_w" not in col_x or abs(hx - ax) < abs(col_x["add_w"] - ax):
                        col_x["add_w"] = hx
                elif hc.startswith("길이") or hcl in ("len", "length", "l(m)", "l(mm)"):
                    if "len" not in col_x or abs(hx - ax) < abs(col_x["len"] - ax):
                        col_x["len"] = hx
                        len_header_is_mm = ("mm" in hcl)
                        len_header_is_cm = ("cm" in hcl)
                elif any(k in hc for k in ("개수", "갯수", "수량", "본수")) or hcl in ("qty", "no.", "ea"):
                    if "qty" not in col_x or abs(hx - ax) < abs(col_x["qty"] - ax):
                        col_x["qty"] = hx

            # Detect 2-line split '(mm)' or '(cm)' unit text directly beneath the '길이' header (A-4)
            if "len" in col_x and not len_header_is_mm and not len_header_is_cm:
                lx = col_x["len"]
                for hx, hy, htxt, _ in hdr_band:
                    if abs(hx - lx) <= ah * 3.0 and hy < ay:
                        h_low = htxt.replace(" ", "").lower()
                        if "(mm)" in h_low or h_low == "mm":
                            len_header_is_mm = True
                            break
                        if "(cm)" in h_low or h_low == "cm":
                            len_header_is_cm = True
                            break

            xs_hdr = list(col_x.values())
            hdr_min = min(xs_hdr)
            hdr_max = max(xs_hdr)
            # Estimate single column pitch from adjacent headers
            sorted_xs = sorted(xs_hdr)
            pitches = [sorted_xs[i + 1] - sorted_xs[i] for i in range(len(sorted_xs) - 1) if sorted_xs[i + 1] - sorted_xs[i] > ah * 1.5]
            col_pitch = (sum(pitches) / len(pitches)) if pitches else ah * 8.5

            raw_xmin = hdr_min - col_pitch * 1.6
            raw_xmax = hdr_max + col_pitch * 1.4
            if "spec" in col_x:
                raw_xmin = min(col_x["spec"] - col_pitch * 1.6, raw_xmin)
            if "add_w" in col_x:
                raw_xmax = col_x["add_w"] + col_pitch * 0.9
            elif "tot_w" in col_x:
                raw_xmax = col_x["tot_w"] + col_pitch * 1.6

            table_specs.append({
                "ax": ax, "ay": ay, "atxt": atxt, "ah": ah,
                "hdr_band": hdr_band, "col_x": col_x,
                "hdr_min": hdr_min, "hdr_max": hdr_max, "col_pitch": col_pitch,
                "x_min": raw_xmin, "x_max": raw_xmax,
                "len_header_is_mm": len_header_is_mm,
                "len_header_is_cm": len_header_is_cm,
            })

        # Pass 2: Strictly clip adjacent SIDE-BY-SIDE tables (never clip vertically stacked tables!)
        for i, ts in enumerate(table_specs):
            ax, ay, ah = ts["ax"], ts["ay"], ts["ah"]
            for j, ospec in enumerate(table_specs):
                if i == j:
                    continue
                ox, oy = ospec["ax"], ospec["ay"]
                if abs(oy - ay) < ah * 38.0:
                    if ox > ax and ospec["hdr_min"] > ts["hdr_max"] - ah * 2.0:
                        mid_edge = (ts["hdr_max"] + ospec["hdr_min"]) / 2.0
                        ts["x_max"] = min(ts["x_max"], mid_edge)
                    elif ox < ax and ospec["hdr_max"] < ts["hdr_min"] + ah * 2.0:
                        mid_edge = (ospec["hdr_max"] + ts["hdr_min"]) / 2.0
                        ts["x_min"] = max(ts["x_min"], mid_edge)

        for t_idx, ts in enumerate(table_specs, 1):
            ax, ay, ah = ts["ax"], ts["ay"], ts["ah"]
            hdr_band = ts["hdr_band"]
            col_x = ts["col_x"]
            col_pitch = ts["col_pitch"]
            x_min, x_max = ts["x_min"], ts["x_max"]
            len_header_is_mm = ts["len_header_is_mm"]
            len_header_is_cm = ts.get("len_header_is_cm", False)
            y_tol = max(ah * 0.58, 0.4)

            # Collect table body texts below header (scale-invariant vertical window!)
            y_floor = ay - ah * 130.0
            for ospec in table_specs:
                ox, oy = ospec["ax"], ospec["ay"]
                if abs(ox - ax) < ah * 28.0 and oy < ay - ah * 4.0:
                    y_floor = max(y_floor, oy + ah * 3.0)

            body = [
                t for t in texts
                if x_min <= t[0] <= x_max and y_floor <= t[1] < ay - ah * 0.8
            ]
            if not body:
                continue

            # Find closest drawing title + optional structure-tag subtitle (e.g. '수직전력구 구조도 (수직전력구#4_발진)')
            title_cands = [
                t for t in texts
                if (x_min - ah * 110.0) <= t[0] <= (x_max + ah * 80.0) and (ay - ah * 150.0) <= t[1] <= (ay + ah * 110.0)
                and not re.match(r"^\d+\.\s", t[2])
                and "시방규정" not in t[2]
                and len(t[2]) <= 45
                and any(k in t[2] for k in ("구조도", "상세도", "재료표", "수직구", "수직전력구", "교대", "교각", "거더", "슬래브", "안전벽", "GUIDE", "CAP"))
            ]
            title_cands.sort(key=lambda t: abs(t[0] - ax) + abs(t[1] - ay))
            if title_cands:
                mt = title_cands[0]
                drawing_title = mt[2][:45]
                # If main title lacks a tag (#4, A1, P1), look for a nearby subtitle in the same title block!
                if not SUBTITLE_TAG_RE.search(drawing_title):
                    sub_cands = [
                        t for t in texts
                        if abs(t[0] - mt[0]) <= ah * 35.0 and abs(t[1] - mt[1]) <= ah * 25.0
                        and t[2] != mt[2] and len(t[2]) <= 32
                        and SUBTITLE_TAG_RE.search(t[2])
                    ]
                    if sub_cands:
                        sub_cands.sort(key=lambda t: abs(t[0] - mt[0]) + abs(t[1] - mt[1]))
                        drawing_title = f"{drawing_title} {sub_cands[0][2]}"[:60]
            else:
                drawing_title = fname

            # Group body texts into visual rows by scale-invariant Y tolerance
            body.sort(key=lambda t: (-t[1], t[0]))
            rows: List[List[Tuple[float, float, str, float]]] = []
            for it in body:
                if not rows or abs(it[1] - rows[-1][0][1]) > y_tol:
                    rows.append([it])
                else:
                    rows[-1].append(it)
            for r in rows:
                r.sort(key=lambda x: x[0])

            # Detect whether this table is kgf-based steel table vs ton-based rebar table
            hdr_blob = " ".join(t[2] for t in hdr_band)
            body_blob_top = " ".join(t[2] for t in body[:40])
            is_hbeam_table = ("H-형강" in body_blob_top) or ("H형강" in body_blob_top) or ("RING BEAM" in drawing_title.upper())
            m_sur = re.search(r"(?:ADD|할증)\s*(\d+(?:\.\d+)?)\s*%|(\d+(?:\.\d+)?)\s*%\s*(?:할증|ADD)", hdr_blob + " " + body_blob_top, re.I)
            table_surcharge_pct = float(m_sur.group(1) or m_sur.group(2)) if m_sur else None

            current_rebar_dia: Optional[str] = None
            seen_total = False
            spec_tol = max(col_pitch * 0.65, ah * 4.5)
            table_mm_mix_hits: List[Tuple[str, float, float]] = []  # (raw_mm_str, row_y, tot_len)

            for r_cells in rows:
                if seen_total:
                    break
                row_y = r_cells[0][1]
                row_line = " | ".join(c[2] for c in r_cells)
                if "NOTE" in row_line.upper() or "시방규정" in row_line:
                    break

                # Track active rebar diameter strictly inside THIS table's spec column
                for cx, cy, ctxt, _ in r_cells:
                    if "spec" in col_x and abs(cx - col_x["spec"]) <= spec_tol:
                        md = REBAR_DIA_RE.search(ctxt)
                        if md:
                            current_rebar_dia = md.group(1)
                    elif "spec" not in col_x and cx < ax - col_pitch * 1.2:
                        md = REBAR_DIA_RE.search(ctxt)
                        if md:
                            current_rebar_dia = md.group(1)

                # Stop after "총 계" row
                if re.search(r"총\s*계", row_line):
                    seen_total = True
                    continue

                # Helper: assign each numeric cell in row to its NEAREST header column (closest cell wins, not leftmost!)
                col_nums_best: Dict[str, Tuple[float, float, str]] = {}
                max_col_gap = max(col_pitch * 0.75, ah * 4.5)
                for cx, _, ctxt, _ in r_cells:
                    fv = _parse_float(ctxt)
                    if fv is None:
                        continue
                    best_k, best_hx = min(col_x.items(), key=lambda kv: abs(cx - kv[1]))
                    dist = abs(cx - best_hx)
                    if dist <= max_col_gap:
                        if best_k not in col_nums_best or dist < col_nums_best[best_k][0]:
                            col_nums_best[best_k] = (dist, fv, ctxt)
                col_nums: Dict[str, Tuple[float, str]] = {k: (v[1], v[2]) for k, v in col_nums_best.items()}
                svg_half_h = max(ah * 22.0, (x_max - x_min) * 0.35)

                # 1) Check individual rebar detail row: len * qty == tot_len (only when header is in meters, NOT mm/cm!)
                if not len_header_is_mm and not len_header_is_cm and "len" in col_nums and "qty" in col_nums and "tot_len" in col_nums:
                    v_len, raw_len_s = col_nums["len"]
                    v_qty, _ = col_nums["qty"]
                    v_tlen, _ = col_nums["tot_len"]
                    if v_tlen > 0 and v_qty > 0:
                        prod = v_len * v_qty
                        if abs(prod / 1000.0 - v_tlen) / v_tlen < 0.01 and abs(prod - v_tlen) / v_tlen > 0.5:
                            if v_len < 1000 and "." not in raw_len_s:
                                table_mm_mix_hits.append((raw_len_s, row_y, v_tlen))
                        elif abs(prod - v_tlen) > max(0.2, v_tlen * 0.02) and abs(prod / 1000.0 - v_tlen) > max(0.2, v_tlen * 0.02):
                            if 0.05 <= v_len <= 25.0 and 1 <= v_qty <= 50000 and v_qty == int(v_qty):
                                issues.append(AuditIssue(
                                    issue_id=self._next_id(),
                                    severity="확정오류", source="CAD", category="CAD표총길이계산오류",
                                    file_name=fname, file_path=original_dwg_path,
                                    sheet_or_drawing=drawing_title, location=f"표#{t_idx} (Y={row_y:.0f})",
                                    item_name=f"철근(H{current_rebar_dia or '?'}) 총길이 검산",
                                    current_value=v_tlen, expected_value=round(prod, 3),
                                    diff_value=round(prod - v_tlen, 3), unit="m",
                                    formula_or_expr=f"{v_len}m × {int(v_qty)} = {round(prod,3)}m ≠ 표기 {v_tlen}m",
                                    detail=f"도면 재료표에서 길이({v_len}m)×개수({int(v_qty)})={round(prod,3)}m이나 표기 총길이가 {v_tlen}m로 불일치.",
                                    instruction=f"도면 재료표 해당 행의 길이·개수·총길이({v_tlen}m vs {round(prod,3)}m)를 검산 정정할 것.",
                                    rule_ref="CAD 재료표 사칙연산 검산",
                                    meta={"dxf_path": dxf_path, "cx": (x_min + x_max) / 2.0, "cy": row_y, "half_w": (x_max - x_min) * 0.65, "half_h": svg_half_h, "row_y": row_y},
                                ))

                # 2) Check Steel section row (e.g. LS-90x90x10, H-300x305x15x15) using ordered arithmetic triple!
                #    Guard: middle number 'b' MUST be aligned with the unit-weight header column (prevents len*qty=tot_len match!)
                row_nums = [(cx, fv, ctxt) for cx, _, ctxt, _ in r_cells for fv in [_parse_float(ctxt)] if fv is not None]
                steel_spec = _normalize_steel_spec(row_line, allow_bare_h=is_hbeam_table)
                if steel_spec and steel_spec in self.ks_steel:
                    ks_uw = self.ks_steel[steel_spec]
                    cad_uw = cad_tlen = cad_w = cad_add = None
                    qty_x_s = col_x.get("qty", -1e9)
                    for i in range(len(row_nums) - 2):
                        bx = row_nums[i + 1][0]
                        if abs(bx - col_x["uw"]) > abs(bx - qty_x_s):
                            continue
                        if abs(bx - col_x["uw"]) > max_col_gap * 1.2:
                            continue
                        a, b, c = row_nums[i][1], row_nums[i + 1][1], row_nums[i + 2][1]
                        if a > 0 and b >= 5.0 and c > 0:
                            if abs(a * b - c) <= max(0.5, c * 0.02):
                                cad_tlen, cad_uw, cad_w = a, b, c
                                is_kgf_row = True
                                if i + 3 < len(row_nums):
                                    cad_add = row_nums[i + 3][1]
                                break
                            elif abs(a * b / 1000.0 - c) <= max(0.05, c * 0.02):
                                cad_tlen, cad_uw, cad_w = a, b, c
                                is_kgf_row = False
                                if i + 3 < len(row_nums):
                                    cad_add = row_nums[i + 3][1]
                                break
                    if cad_uw is not None:
                        exp_w = round(cad_tlen * ks_uw, 3) if is_kgf_row else round(cad_tlen * ks_uw / 1000.0, 3)
                        summaries.append(RebarRowSummary(
                            drawing_file=fname, drawing_path=original_dwg_path,
                            table_id=f"T{t_idx}", drawing_title=drawing_title,
                            material_type="STEEL", spec=steel_spec,
                            total_length=cad_tlen, cad_unit_weight=cad_uw, ks_unit_weight=ks_uw,
                            cad_weight=cad_w, ks_expected_weight=exp_w, cad_add_weight=cad_add,
                            unit="kgf" if is_kgf_row else "ton", y_coord=row_y, x_coord=ax,
                        ))
                        if is_cad_unit_weight_mismatch("STEEL", cad_uw, ks_uw):
                            issues.append(AuditIssue(
                                issue_id=self._next_id(),
                                severity="확정오류", source="CAD", category="CAD단위중량오기",
                                file_name=fname, file_path=original_dwg_path,
                                sheet_or_drawing=drawing_title, location=f"표#{t_idx} {steel_spec}",
                                item_name=f"형강 {steel_spec}",
                                current_value=cad_w, expected_value=exp_w,
                                diff_value=round(exp_w - cad_w, 3),
                                unit="kgf" if is_kgf_row else "ton",
                                formula_or_expr=f"총길이 {cad_tlen}m × 단위중량 {cad_uw} (KS={ks_uw})",
                                detail=f"도면 재료표에서 {steel_spec} 단위중량을 KS 표준({ks_uw} kg/m)이 아닌 {cad_uw} kg/m로 오기입하여 중량이 왜곡됨.",
                                instruction=f"도면 재료표의 {steel_spec} 단위중량을 {ks_uw} kg/m로 정정(적정 중량 {exp_w}).",
                                rule_ref="KS D 3502 형강 표준단위중량",
                                meta={"dxf_path": dxf_path, "cx": (x_min + x_max) / 2.0, "cy": row_y, "half_w": (x_max - x_min) * 0.65, "half_h": svg_half_h, "row_y": row_y},
                            ))
                    continue

                # 3) Check Rebar Subtotal Row using scale- & alignment-invariant ordered arithmetic triple:
                #    [tot_len, unit_weight (0.4..11.5), tot_weight (ton or kg), optional add_weight]
                cad_uw = cad_tlen = cad_w = cad_add = None
                rebar_is_kg = False
                qty_x = col_x.get("qty", -1e9)
                for i in range(len(row_nums) - 2):
                    bx = row_nums[i + 1][0]
                    a, b, c = row_nums[i][1], row_nums[i + 1][1], row_nums[i + 2][1]
                    b_raw = row_nums[i + 1][2]
                    # Unit weight is always a decimal string (e.g. 0.995, 3.980) and closer to uw column than qty column
                    if "." not in b_raw:
                        continue
                    if abs(bx - col_x["uw"]) > abs(bx - qty_x):
                        continue
                    if a > 0 and 0.4 <= b <= 11.5 and c > 0:
                        if abs(a * b / 1000.0 - c) <= max(0.05, c * 0.03):
                            cad_tlen, cad_uw, cad_w = a, b, c
                            rebar_is_kg = False
                            if i + 3 < len(row_nums) and c * 0.99 <= row_nums[i + 3][1] <= c * 1.25:
                                cad_add = row_nums[i + 3][1]
                            break
                        elif abs(a * b - c) <= max(0.5, c * 0.03):
                            cad_tlen, cad_uw, cad_w = a, b, c
                            rebar_is_kg = True
                            if i + 3 < len(row_nums) and c * 0.99 <= row_nums[i + 3][1] <= c * 1.25:
                                cad_add = row_nums[i + 3][1]
                            break

                # Validate this is truly a rebar subtotal row
                if cad_uw is not None and 0.4 <= cad_uw <= 11.5 and cad_tlen is not None and cad_tlen > 0 and cad_w is not None:
                    divisor = 1.0 if rebar_is_kg else 1000.0
                    unit_lbl = "kgf" if rebar_is_kg else "ton"
                    calc_from_cad_uw = cad_tlen * cad_uw / divisor
                    if abs(calc_from_cad_uw - cad_w) <= max(0.5 if rebar_is_kg else 0.05, cad_w * 0.03):
                        dia_key = current_rebar_dia
                        ks_uw = self.ks_rebar.get(dia_key) if dia_key else None
                        ks_exp_w = round(cad_tlen * ks_uw / divisor, 3) if ks_uw else None

                        summaries.append(RebarRowSummary(
                            drawing_file=fname, drawing_path=original_dwg_path,
                            table_id=f"T{t_idx}", drawing_title=drawing_title,
                            material_type="REBAR", spec=f"H{dia_key}" if dia_key else "H?",
                            total_length=cad_tlen, cad_unit_weight=cad_uw, ks_unit_weight=ks_uw,
                            cad_weight=cad_w, ks_expected_weight=ks_exp_w, cad_add_weight=cad_add,
                            unit=unit_lbl, y_coord=row_y, x_coord=ax,
                        ))

                        # Check KS rebar unit weight mismatch! (Unified with exporter.py!)
                        if is_cad_unit_weight_mismatch("REBAR", cad_uw, ks_uw):
                            issues.append(AuditIssue(
                                issue_id=self._next_id(),
                                severity="확정오류", source="CAD", category="CAD단위중량오기",
                                file_name=fname, file_path=original_dwg_path,
                                sheet_or_drawing=drawing_title, location=f"표#{t_idx} H{dia_key} 소계",
                                item_name=f"철근 H{dia_key} 단위중량",
                                current_value=cad_w, expected_value=ks_exp_w,
                                diff_value=round(ks_exp_w - cad_w, 3), unit=unit_lbl,
                                formula_or_expr=f"총길이 {cad_tlen}m × CAD단위중량 {cad_uw} (KS H{dia_key}={ks_uw})",
                                detail=f"도면 철근재료표에서 H{dia_key} 총길이 {cad_tlen}m에 KS 표준 단위중량({ks_uw} kg/m) 대신 {cad_uw} kg/m를 잘못 적용 (표기 {cad_w}{unit_lbl} vs 적정 {ks_exp_w}{unit_lbl}).",
                                instruction=f"도면 철근재료표 H{dia_key} 단위중량을 {ks_uw} kg/m로 정정(NET {ks_exp_w}{unit_lbl}, 3% 할증 {round(ks_exp_w*1.03,3)}{unit_lbl}).",
                                rule_ref="KS D 3504 이형철근 표준단위중량",
                                meta={"dxf_path": dxf_path, "cx": (x_min + x_max) / 2.0, "cy": row_y, "half_w": (x_max - x_min) * 0.65, "half_h": svg_half_h, "row_y": row_y},
                            ))

                        # Check surcharge arithmetic if cad_add is present
                        if cad_add is not None and cad_w > 0:
                            allowed_rates = [table_surcharge_pct] if table_surcharge_pct is not None else [3.0, 5.0, 6.0]
                            best_rate = min(allowed_rates, key=lambda rt: abs(cad_w * (1 + rt / 100.0) - cad_add))
                            exp_add = round(cad_w * (1 + best_rate / 100.0), 3)
                            if abs(cad_add - exp_add) > max(0.015, cad_w * 0.005):
                                issues.append(AuditIssue(
                                    issue_id=self._next_id(),
                                    severity="검토필요", source="CAD", category="CAD할증계산오류",
                                    file_name=fname, file_path=original_dwg_path,
                                    sheet_or_drawing=drawing_title, location=f"표#{t_idx} H{dia_key or '?'} 소계",
                                    item_name=f"철근 H{dia_key or '?'} {best_rate:g}% 할증",
                                    current_value=cad_add, expected_value=exp_add,
                                    diff_value=round(exp_add - cad_add, 3), unit=unit_lbl,
                                    formula_or_expr=f"{cad_w} × {1 + best_rate/100.0:.2f} = {exp_add} ≠ {cad_add}",
                                    detail=f"도면 철근재료표 할증수량({cad_add}{unit_lbl})이 NET({cad_w}{unit_lbl})×{1+best_rate/100.0:.2f}({exp_add}{unit_lbl})과 불일치.",
                                    instruction=f"도면 철근재료표 할증수량을 {exp_add}{unit_lbl}로 검산 정정할 것.",
                                    rule_ref=f"철근 {best_rate:g}% 할증 기준",
                                    meta={"dxf_path": dxf_path, "cx": (x_min + x_max) / 2.0, "cy": row_y, "half_w": (x_max - x_min) * 0.65, "half_h": svg_half_h, "row_y": row_y},
                                ))

            # Emit 1 grouped 참고알림 per table for <1m mm-in-m-column cosmetic unit notation
            if table_mm_mix_hits:
                ex_vals = ", ".join(h[0] for h in table_mm_mix_hits[:4])
                first_y = table_mm_mix_hits[0][1]
                issues.append(AuditIssue(
                    issue_id=self._next_id(),
                    severity="참고알림", source="CAD", category="CAD표단위혼용",
                    file_name=fname, file_path=original_dwg_path,
                    sheet_or_drawing=drawing_title, location=f"표#{t_idx} ({len(table_mm_mix_hits)}행)",
                    item_name=f"1m미만 철근길이 mm혼용 표기 ({len(table_mm_mix_hits)}행)",
                    current_value=f"{ex_vals}{' 등' if len(table_mm_mix_hits) > 4 else ''}",
                    expected_value="m 단위 통일 권장",
                    diff_value=0, unit="m",
                    formula_or_expr=f"총길이 계산 정상 (mm 혼용 {len(table_mm_mix_hits)}행)",
                    detail=f"m 단위 길이 열에 1m 미만 철근({ex_vals} 등 {len(table_mm_mix_hits)}행)을 mm로 혼용 표기함 (총길이 계산 자체는 정상).",
                    instruction="도면 표기 통일 시 소수 m 단위(예: 0.621)로 정리 권장 (수량 변동 없음).",
                    rule_ref="CAD 재료표 단위 표기 통일",
                    meta={"dxf_path": dxf_path, "cx": (x_min + x_max) / 2.0, "cy": first_y, "half_w": (x_max - x_min) * 0.65, "half_h": max(ah * 22.0, (x_max - x_min) * 0.35), "row_y": first_y},
                ))

        return issues, summaries, meta
