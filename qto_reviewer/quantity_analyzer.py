"""
Trade-level (공종별) Material Quantity Aggregation, Engineering Sanity Check & Scale/Length Analysis.
Pure deterministic engine (zero hardcoded filenames or project names, 100% offline capable).
Flags genuine engineering outliers without printing rigid min~max reference ranges.
"""
import math
import os
import re
from collections import defaultdict
from typing import Any, Dict, List, Optional, Set, Tuple

from .excel_auditor import (
    CONC_SPEC_RE,
    get_hidden_cols,
    get_hidden_rows,
    in_bounds,
    is_non_print_sheet,
    parse_print_areas,
)
from .models import AuditIssue, ScopeConfig

# Master summary workbook patterns (aggregated across trades)
MASTER_FILE_RE = re.compile(
    r"(총괄\s*수량|총괄\s*집계|주요\s*자재|자재\s*집계표|전체\s*집계|총괄표)",
    re.IGNORECASE,
)

# Normalized trade classification rules (ordered by specificity — A-5 expanded)
TRADE_RULES: List[Tuple[str, re.Pattern]] = [
    ("지하연속벽", re.compile(r"지하연속벽|슬러리월|slurry|d[\-\s]?wall", re.I)),
    ("기초·말뚝공", re.compile(r"말뚝|파일|pile|phc|강관말뚝|현장타설말뚝|기초공|케이슨", re.I)),
    ("토공", re.compile(r"토공|토적|굴착|터파기|절토|성토|사토|잔토|비탈면", re.I)),
    ("가시설공", re.compile(r"가시설|흙막이|복공|가도|가교|cip|scw|시트파일|sheet\s*pile|어스앵커|스트럿|띠장", re.I)),
    ("보강·차수공", re.compile(r"보강공|약액주입|차수공|그라우팅|언더피닝|지반개량|jsp|lw|sgr|소일네일|락볼트", re.I)),
    ("배수공", re.compile(r"배수공|우수관|오수관|측구|집수정|암거배수|흄관|vr관|배수로", re.I)),
    ("포장·부대공", re.compile(r"포장공|포장|아스콘|부대공|신축이음|방호벽|가드레일|안전시설|표지판|차선도색|진입도로|조경", re.I)),
    ("옹벽공", re.compile(r"옹벽|보강토", re.I)),
    ("교량 상부공", re.compile(r"상부|슬래브|거더|bicon|psc|빔|거더교|강교|교면|신축장치", re.I)),
    ("교량 하부공", re.compile(r"하부|교대|교각|교좌|받침", re.I)),
    ("전기·기계설비", re.compile(r"전기설비|전기공|조명|환기설비|기계설비|소방|자동제어|계측", re.I)),
    ("구조물공", re.compile(r"구조물|본체|전력구|공동구|박스|터널|수직구|라멘|암거|저류조|펌프장", re.I)),
    ("관로·포설공", re.compile(r"포설|관로|배관|맨홀|상수도|하수도|통신관", re.I)),
]

# Subtotal/total row label detector (avoid double counting!)
SUBTOTAL_LABEL_RE = re.compile(
    r"^(?:소\s*계|합\s*계|총\s*계|총\s*합|계|합|total|sub\s*total|sum)$",
    re.IGNORECASE,
)
NOTE_PREFIX_RE = re.compile(r"^\s*[\*※주▶◆■\(\[]|고재|작업부산물|할증률|참고")

# Rebar diameter pattern
REBAR_DIA_RE = re.compile(r"\b(?:SD\d+\s*)?(?:SHD|HD|SD|H|D)\s*[=:]?\s*(10|13|16|19|22|25|29|32|35)\b", re.I)

# Station / length patterns for auto project length estimation
# Format A: NO.7+12.0 ~ NO.15+6.6 (Korean civil 20m station spacing)
STA_NO_RE = re.compile(r"NO\.?\s*(\d+)\s*\+\s*(\d+(?:\.\d+)?)", re.I)
# Format B: STA. 0+000 ~ 1+250 (1000m km+m station spacing when 3-digit meter or explicit km)
STA_KM_RE = re.compile(r"STA\.?\s*(\d+)\s*\+\s*(\d{3}(?:\.\d+)?)", re.I)
# Format C: Explicit length declaration (총연장, 교장, 연장, L=...)
EXPLICIT_LEN_RE = re.compile(
    r"(?:총\s*연\s*장|교\s*장|구\s*간\s*연\s*장|연\s*장)\s*[:=：]?\s*(?:L\s*=\s*)?(\d{1,5}(?:,\d{3})*(?:\.\d+)?)\s*(km|m)\b",
    re.I,
)
_NON_STRUCT_LEN_RE = re.compile(r"말뚝|파일|PILE|철근|강관|케이블|천공|보링|압입|그라우팅", re.I)

# Unit normalization
UNIT_M3 = {"m3", "㎥", "m³", "cbm", "루베"}
UNIT_M2 = {"m2", "㎡", "m²", "sqm", "헤베"}
UNIT_TON = {"ton", "tonf", "t", "톤"}
UNIT_KG = {"kg", "kgf"}
UNIT_M = {"m", "lm"}


def _clean_text(v: Any) -> str:
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\n", " ")).strip()


def _norm_unit(u: Any) -> str:
    if not isinstance(u, str):
        return ""
    s = u.strip().replace(" ", "").lower()
    s = s.replace("m^3", "m3").replace("m^2", "m2")
    if s in UNIT_M3:
        return "m3"
    if s in UNIT_M2:
        return "m2"
    if s in UNIT_TON:
        return "ton"
    if s in UNIT_KG:
        return "kg"
    if s in UNIT_M:
        return "m"
    return s


def _classify_trade(file_name: str, rel_path: str = "", sheet_names: Optional[List[str]] = None) -> Tuple[str, bool]:
    """Return (trade_name, is_master_summary_file)."""
    bn = os.path.splitext(file_name)[0]
    is_master = bool(MASTER_FILE_RE.search(bn))
    if is_master:
        return ("총괄·자재집계", True)
    # Prefer filename first, then relative folder path
    for label, pat in TRADE_RULES:
        if pat.search(bn):
            return (label, False)
    if rel_path:
        for label, pat in TRADE_RULES:
            if pat.search(rel_path):
                return (label, False)
    if sheet_names:
        joined = " ".join(sheet_names[:6])
        for label, pat in TRADE_RULES:
            if pat.search(joined):
                return (label, False)
    return ("기타공종", False)


def _select_primary_summary_sheets(wb_f, cfg: ScopeConfig) -> Dict[str, List[str]]:
    """
    Pick ONLY top-level summary sheets per workbook to prevent double-counting sub-structure sheets.
    Returns dict with keys: general, rebar, steel, concrete.
    """
    visible_sheets: List[str] = []
    for sname in wb_f.sheetnames:
        ws = wb_f[sname]
        if cfg.exclude_hidden_sheets and ws.sheet_state != "visible":
            continue
        if is_non_print_sheet(sname, cfg):
            continue
        visible_sheets.append(sname)

    rebar_cands: List[Tuple[int, str]] = []
    steel_cands: List[Tuple[int, str]] = []
    conc_cands: List[Tuple[int, str]] = []
    gen_cands: List[Tuple[int, str]] = []

    for idx, sn in enumerate(visible_sheets):
        s_clean = sn.replace(" ", "")
        # Skip raw detail/calculation sheets
        if any(k in s_clean for k in ("산근", "산출근거", "토적표", "본당수량", "단위수량", "자재집계산출")):
            continue
        if re.search(r"철근집계|철수총집|철근총집|철근수량집계", s_clean):
            prio = 0 if ("총집" in s_clean or "총괄" in s_clean) else (2 if re.search(r"#\d+|A\d+|P\d+|SITE", s_clean, re.I) else 1)
            rebar_cands.append((prio * 100 + idx, sn))
            continue
        if re.search(r"강재집계|강종별", s_clean):
            prio = 0 if ("총" in s_clean) else 1
            steel_cands.append((prio * 100 + idx, sn))
            continue
        if re.search(r"레미콘집계|콘크리트집계", s_clean):
            prio = 0 if ("총" in s_clean) else 1
            conc_cands.append((prio * 100 + idx, sn))
            continue
        if re.search(r"내역서적용|주요자재집계|자재집계|총괄집계|총집|수량집계|토공집계|가시설집계|보강공집계|포장공집계|집계표|집계|요약표", s_clean):
            # Penalize sub-structure summary sheets like '수직구#1 수량집계', 'A1 토공 집', 'SITE1_일수_집'
            is_sub = bool(re.search(r"#\d+|\bA\d+\b|\bP\d+\b|SITE\d*|블럭\d*|선형\d*|교대총|교각총", s_clean, re.I))
            if "내역서적용" in s_clean or "총괄" in s_clean or "총집" in s_clean:
                prio = 0 if not is_sub else 2
            elif "주요자재" in s_clean or "자재집계" in s_clean:
                prio = 1 if not is_sub else 3
            else:
                prio = 1 if not is_sub else 3
            gen_cands.append((prio * 100 + idx, sn))

    rebar_cands.sort(key=lambda x: x[0])
    steel_cands.sort(key=lambda x: x[0])
    conc_cands.sort(key=lambda x: x[0])
    gen_cands.sort(key=lambda x: x[0])

    # Pick the top unified summary sheet if present (prio < 2), or all per-structure summary sheets when no unified sheet exists
    def _pick_role(cands: List[Tuple[int, str]]) -> List[str]:
        if not cands:
            return []
        if cands[0][0] < 200:
            return [cands[0][1]]
        return [sn for _, sn in cands]

    selected = {
        "general": _pick_role(gen_cands),
        "rebar": _pick_role(rebar_cands),
        "steel": _pick_role(steel_cands),
        "concrete": _pick_role(conc_cands),
    }
    return selected


def _detect_header_cols(row_cells: List[Tuple[int, Any]]) -> Optional[Dict[str, Any]]:
    """
    Detect if a row is a summary table header row and return column indices:
    {'unit_col': int|None, 'qty_col': int|None, 'exclude_cols': set[int]}
    """
    texts: Dict[int, str] = {}
    for c, v in row_cells:
        if isinstance(v, str) and v.strip():
            texts[c] = re.sub(r"\s+", "", v.strip()).lower()
    if len(texts) < 2:
        return None

    unit_col = None
    qty_col = None
    exclude_cols: Set[int] = set()
    has_label_hdr = False

    for c, t in sorted(texts.items()):
        if any(k in t for k in ("공종", "품명", "구분", "항목", "직경", "명칭", "자재명")):
            has_label_hdr = True
        if t in ("단위", "unit") or t.startswith("단위("):
            unit_col = c
        elif t in ("합계", "계", "총계", "총합", "수량", "적용수량", "설계수량", "변경수량", "당초수량", "최종수량", "정미량", "소계", "물량"):
            # Prefer rightmost total/sum column before surcharge/remarks
            qty_col = c
        elif any(k in t for k in ("할증", "비고", "단가", "금액", "단위중량", "%", "율", "적요", "산출근거", "증감")):
            exclude_cols.add(c)

    if unit_col is None and not (has_label_hdr and qty_col is not None):
        return None

    return {
        "unit_col": unit_col,
        "qty_col": qty_col,
        "exclude_cols": exclude_cols,
        "max_hdr_col": max(texts.keys()),
    }


def _refine_subheader_cols(hdr: Dict[str, Any], row_cells: List[Tuple[int, Any]]) -> bool:
    """Refine qty_col/exclude_cols when a 2-row merged header has sub-headers (e.g. 토공 | 구조물 | 합계)."""
    if any(isinstance(v, (int, float)) and not isinstance(v, bool) for _, v in row_cells):
        return False
    texts: Dict[int, str] = {}
    for c, v in row_cells:
        if isinstance(v, str) and v.strip():
            texts[c] = re.sub(r"\s+", "", v.strip()).lower()
    if not texts:
        return False
    matched_sub = False
    base_qty_c = hdr.get("qty_col") or 0
    for c, t in sorted(texts.items()):
        if t in ("합계", "계", "총계", "총합", "적용수량", "설계수량", "변경수량", "소계", "물량") and c >= base_qty_c:
            hdr["qty_col"] = c
            matched_sub = True
        elif any(k in t for k in ("할증", "비고", "단가", "금액", "단위중량", "%", "율", "증감")):
            hdr["exclude_cols"].add(c)
            matched_sub = True
    return matched_sub


def _extract_length_hints_from_sheet(sname: str, text_tokens: List[str], hints: Dict[str, Any]) -> None:
    """Collect station numbers and explicit project length declarations."""
    # Filter out individual pile/rebar/cable length tokens before scanning
    filtered_tokens = [tok for tok in text_tokens[:120] if not _NON_STRUCT_LEN_RE.search(tok)]
    joined = f"{sname} " + " ".join(filtered_tokens)
    # 1. Explicit length declarations (총연장, 교장, 구간연장, 연장)
    for m in EXPLICIT_LEN_RE.finditer(joined):
        ctx_start = max(0, m.start() - 18)
        if _NON_STRUCT_LEN_RE.search(joined[ctx_start : m.end()]):
            continue
        try:
            val = float(m.group(1).replace(",", ""))
            if m.group(2).lower() == "km":
                val *= 1000.0
            if 5.0 <= val <= 100000.0:
                hints["explicit_lengths"].append((val, f"{sname}: {m.group(0)[:30]}"))
        except Exception:
            pass

    # 2. Station numbers (NO.k+m -> 20m spacing)
    for m in STA_NO_RE.finditer(joined):
        try:
            st_no = int(m.group(1))
            st_off = float(m.group(2))
            if st_no <= 5000 and st_off < 100.0:
                pos_m = st_no * 20.0 + st_off
                hints["sta_no_positions"].append(pos_m)
        except Exception:
            pass

    # 3. KM Station numbers (STA. 0+850 -> 1000m spacing)
    for m in STA_KM_RE.finditer(joined):
        try:
            km = int(m.group(1))
            mm = float(m.group(2))
            if km <= 500 and mm < 1000.0:
                hints["sta_km_positions"].append(km * 1000.0 + mm)
        except Exception:
            pass


def _finalize_detected_length(hints: Dict[str, Any]) -> Tuple[Optional[float], str]:
    """Choose the most reliable project length estimate (m)."""
    # Priority 1: Explicit length declaration (median/max realistic value)
    if hints["explicit_lengths"]:
        # Prefer explicit '총연장' or '교장' if present
        explicit = hints["explicit_lengths"]
        best = max(explicit, key=lambda x: (1 if ("총" in x[1] or "교장" in x[1]) else 0, x[0]))
        return (round(best[0], 1), f"산출서 표기 ({best[1]})")

    # Priority 2: KM Station span
    km_pos = hints["sta_km_positions"]
    if len(km_pos) >= 2:
        span = max(km_pos) - min(km_pos)
        if 10.0 <= span <= 50000.0:
            return (round(span, 1), f"측점 범위 자동 추정 (STA {min(km_pos):.0f}m ~ {max(km_pos):.0f}m)")

    # Priority 3: NO. Station span (20m intervals)
    no_pos = hints["sta_no_positions"]
    if len(no_pos) >= 2:
        span = max(no_pos) - min(no_pos)
        if 10.0 <= span <= 50000.0:
            return (round(span, 1), f"측점 범위 자동 추정 (NO. 구간 차 {span:.1f}m)")

    return (None, "자동 미감지 (상단 입력창에 프로젝트 연장 입력 가능)")


def _make_empty_bucket(trade_name: str, is_master: bool = False) -> Dict[str, Any]:
    return {
        "trade": trade_name,
        "is_master": is_master,
        "files": [],
        "sheets_used": [],
        "concrete_rc_m3": 0.0,
        "concrete_plain_m3": 0.0,
        "concrete_pour_m3": 0.0,
        "concrete_by_spec": defaultdict(float),
        "rebar_net_ton": 0.0,
        "rebar_work_ton": 0.0,
        "rebar_by_dia": defaultdict(float),
        "formwork_m2": 0.0,
        "excavation_m3": 0.0,
        "backfill_m3": 0.0,
        "spoil_m3": 0.0,
        "steel_ton": 0.0,
        "shotcrete_m3": 0.0,
        "waterproof_m2": 0.0,
        "pavement_m2": 0.0,
        "grouting_qty": 0.0,
        "grouting_unit": "",
        "other_items": defaultdict(lambda: [0.0, ""]),
        "line_items": defaultdict(lambda: [0.0, ""]),
    }


def _parse_sheet_into_bucket(
    ws_f,
    ws_v,
    role: str,
    cfg: ScopeConfig,
    bucket: Dict[str, Any],
    fname: str,
    sname: str,
) -> None:
    """Extract normalized material quantities from a primary summary sheet into bucket."""
    hrows = get_hidden_rows(ws_f) if cfg.exclude_hidden_rows else set()
    hcols = get_hidden_cols(ws_f) if cfg.exclude_hidden_cols else set()
    bounds = parse_print_areas(ws_f) if cfg.restrict_to_print_area else []

    rows_vis: Dict[int, List[Tuple[int, Any]]] = defaultdict(list)
    for (r, c), cell in ws_v._cells.items():
        if cell.value is None:
            continue
        if (r in hrows) or (c in hcols) or (not in_bounds(r, c, bounds)):
            continue
        rows_vis[r].append((c, cell.value))

    if not rows_vis:
        return

    hdr: Optional[Dict[str, Any]] = None
    hdr_row: int = -10
    last_c1 = ""
    last_c2 = ""
    # Track if this sheet already populated rebar from dedicated rebar table
    for r in sorted(rows_vis.keys()):
        cells = sorted(rows_vis[r], key=lambda x: x[0])

        # Check for (new) table header row
        maybe_hdr = _detect_header_cols(cells)
        if maybe_hdr is not None:
            hdr = maybe_hdr
            hdr_row = r
            last_c1 = ""
            last_c2 = ""
            continue
        if hdr is not None and r == hdr_row + 1 and _refine_subheader_cols(hdr, cells):
            continue

        # Build row text columns (all label columns 1..label_max_c before unit_col!)
        unit_col = hdr["unit_col"] if hdr else None
        qty_col = hdr["qty_col"] if hdr else None
        exclude_cols = hdr["exclude_cols"] if hdr else set()
        label_max_c = min(6, (unit_col - 1)) if (unit_col and unit_col > 1) else 3

        cell_dict = {c: v for c, v in cells}
        label_cols_raw = [_clean_text(cell_dict.get(cc)) for cc in range(1, label_max_c + 1)]
        c1_raw = label_cols_raw[0] if len(label_cols_raw) >= 1 else ""
        c2_raw = label_cols_raw[1] if len(label_cols_raw) >= 2 else ""
        c3_raw = label_cols_raw[2] if len(label_cols_raw) >= 3 else ""

        # Skip section titles with no numbers
        has_num = any(
            isinstance(v, (int, float)) and not isinstance(v, bool)
            for c, v in cells
            if c > 1 and c not in exclude_cols
        )
        if c1_raw:
            # Reset carry-forward when a new major category starts
            if not SUBTOTAL_LABEL_RE.match(c1_raw):
                last_c1 = c1_raw
                last_c2 = c2_raw
        elif c2_raw and not SUBTOTAL_LABEL_RE.match(c2_raw):
            last_c2 = c2_raw

        if not has_num:
            continue

        # Check subtotal / total / note rows across ALL label columns (prevents double-counting!)
        row_label_parts = [p for p in label_cols_raw if p]
        if any(SUBTOTAL_LABEL_RE.match(p) for p in row_label_parts):
            continue
        if any(NOTE_PREFIX_RE.search(p) for p in row_label_parts[:2]):
            continue

        # Determine unit
        unit_raw = cell_dict.get(unit_col) if unit_col else None
        unit = _norm_unit(unit_raw)
        if not unit:
            for c, v in cells:
                if c <= 6 and isinstance(v, str):
                    u_try = _norm_unit(v)
                    if u_try in ("m3", "m2", "ton", "kg", "m"):
                        unit = u_try
                        break

        # Determine quantity value
        qty: Optional[float] = None
        if qty_col and qty_col in cell_dict and isinstance(cell_dict[qty_col], (int, float)) and not isinstance(cell_dict[qty_col], bool):
            qty = float(cell_dict[qty_col])
        else:
            # Pick rightmost numeric cell that is NOT in exclude_cols and AFTER unit_col (or > label_max_c)
            min_num_c = (unit_col + 1) if unit_col else (label_max_c + 1)
            # Some sheets (e.g. 내역서적용수량) put 수량 BEFORE 단위 (C3=수량, C4=단위)
            num_cands = [
                (c, float(v))
                for c, v in cells
                if isinstance(v, (int, float))
                and not isinstance(v, bool)
                and c not in exclude_cols
                and c != unit_col
                and c >= 2
            ]
            # Prefer columns >= min_num_c first; if none, take rightmost before unit_col
            after_u = [x for x in num_cands if x[0] >= min_num_c]
            if after_u:
                # If multiple columns exist without a '계' header (e.g. multi-trade columns), sum only if no total col;
                # actually almost all Korean summary tables have total at rightmost non-excluded col
                qty = after_u[-1][1]
            elif num_cands:
                qty = num_cands[-1][1]

        if qty is None or not math.isfinite(qty) or qty <= 1e-6:
            continue

        # Build full semantic description using carry-forward category + all row label columns
        # Avoid leaking an unrelated major category (e.g. '콘크리트 타설') into a clearly distinct child trade row ('터파기', '거푸집', etc.)
        row_own_txt = " ".join(p for p in label_cols_raw if p)
        independent_item = bool(
            not c1_raw
            and any(k in row_own_txt for k in ("터파기", "굴착", "되메우기", "되메움", "잔토", "사토", "거푸집", "유로폼", "방수", "아스콘", "포장", "숏크리트"))
        )
        prefix_parts = [] if independent_item else [last_c1, last_c2]
        full_label = " ".join(
            dict.fromkeys(p for p in (*prefix_parts, *label_cols_raw) if p)
        )
        full_up = full_label.upper()

        # Record clean per-trade line item (BOM) for deep AI engineering analysis
        bom_label = full_label[:48].strip()
        if bom_label and unit and not any(k in bom_label for k in ("소계", "합계", "총계")):
            prev_li = bucket["line_items"][(bom_label, unit)]
            prev_li[0] += qty
            prev_li[1] = unit

        # ---------------- Classification into material buckets ----------------
        # 1. Dedicated rebar summary sheet OR rebar rows (avoid stealing steel pipes/rockbolts/H-piles matching D25)
        m_dia = REBAR_DIA_RE.search(full_label)
        is_steel_item_kw = any(k in full_up for k in ("H-PILE", "H-BEAM", "H형강", "강재", "형강", "강관", "록볼트", "ROCK", "앵커", "ANCHOR", "스트러트", "띠장", "강지보", "강널말뚝"))
        is_rebar_row = (
            role == "rebar"
            or "철근" in full_label
            or (m_dia is not None and unit in ("ton", "kg") and not is_steel_item_kw)
        )
        if is_rebar_row and unit in ("ton", "kg"):
            # Exclude non-structural rebar byproducts/accessories
            if any(k in full_label for k in ("고재", "운반", "스페이서", "스페이셔", "커플러", "정착", "결속선", "폐기", "부산물", "단가")):
                continue
            ton_val = qty / 1000.0 if unit == "kg" else qty
            is_work = any(k in full_label for k in ("가공", "조립", "배근"))
            if is_work:
                bucket["rebar_work_ton"] += ton_val
            else:
                bucket["rebar_net_ton"] += ton_val
                if m_dia:
                    bucket["rebar_by_dia"][f"H{m_dia.group(1)}"] += ton_val
            continue

        # 2. Shotcrete (must check before concrete!)
        if any(k in full_up for k in ("숏크리트", "SHOTCRETE", "S/C")) and unit == "m3":
            bucket["shotcrete_m3"] += qty
            continue

        # 3. Concrete (separate placement vs material/spec to prevent 2x double counting!)
        m_spec = CONC_SPEC_RE.search(full_label)
        is_conc_row = (
            role == "concrete"
            or m_spec is not None
            or any(k in full_label for k in ("레미콘", "콘크리트", "타설"))
        )
        if is_conc_row and unit == "m3":
            if any(k in full_label for k in ("깨기", "철거", "폐콘크리트", "폐기물", "절단", "치핑", "몰탈", "모르타르", "그라우트", "양생", "동바리")):
                continue
            spec_str = "-".join(m_spec.groups()) if m_spec else ""
            is_pour = any(k in full_label for k in ("타설", "펌프카", "크레인", "슈트", "인력타설"))
            if is_pour and not any(k in full_label for k in ("레미콘",)):
                bucket["concrete_pour_m3"] += qty
                if spec_str and not bucket["concrete_by_spec"].get(spec_str):
                    bucket["concrete_by_spec"][spec_str] += qty
                continue
            is_plain = (
                any(k in full_label for k in ("무근", "버림", "보도", "속채움", "채움"))
                or (m_spec is not None and int(m_spec.group(2)) <= 18 and "철근" not in full_label)
            )
            if is_plain and "철근" not in full_label:
                bucket["concrete_plain_m3"] += qty
            else:
                bucket["concrete_rc_m3"] += qty
            if spec_str:
                bucket["concrete_by_spec"][spec_str] += qty
            continue

        # 4. Formwork (거푸집)
        if any(k in full_label for k in ("거푸집", "유로폼", "합판", "강재폼", "갱폼", "슬립폼", "터널폼", "무늬폼", "문양거푸집")) and unit == "m2":
            if not any(k in full_label for k in ("동바리", "비계", "양생", "스페이서", "스페이셔", "박리제")):
                bucket["formwork_m2"] += qty
                continue

        # 5. Earthwork (터파기 / 되메우기 / 잔토처리)
        if unit == "m3":
            if any(k in full_label for k in ("되메우기", "되메움", "뒷채움", "성토", "다짐토")):
                if "부설" not in full_label or "되메" in full_label or "뒷채움" in full_label:
                    bucket["backfill_m3"] += qty
                    continue
            if any(k in full_label for k in ("잔토", "사토", "토사운반", "암운반", "버력", "사토운반", "토사처리", "암버력")):
                bucket["spoil_m3"] += qty
                continue
            if any(k in full_label for k in ("터파기", "굴착", "흙깎기", "발파", "줄파기", "절토", "지중굴착")):
                if not any(k in full_label for k in ("운반", "적재", "상차", "사토", "잔토", "다짐")):
                    bucket["excavation_m3"] += qty
                    continue

        # 6. Structural Steel / Temporary Steel (강재, H-PILE, H-BEAM, 스트러트, 복공판 등)
        is_steel_row = (
            role == "steel"
            or any(k in full_up for k in ("H-PILE", "H-BEAM", "H형강", "강재", "형강", "띠장", "스트러트", "STRUT", "복공판", "강관", "강널말뚝", "SHEET PILE", "강교", "강판", "BRACING", "강지보"))
        )
        if is_steel_row and unit in ("ton", "kg"):
            if not any(k in full_label for k in ("고재", "운반", "손료", "가공", "설치", "해체", "인발", "도장", "폐기")):
                ton_val = qty / 1000.0 if unit == "kg" else qty
                bucket["steel_ton"] += ton_val
                continue

        # 7. Waterproofing (방수)
        if any(k in full_label for k in ("방수", "시트방수", "도막방수", "배면방수", "교면방수")) and unit == "m2":
            bucket["waterproof_m2"] += qty
            continue

        # 8. Pavement (포장)
        if any(k in full_label for k in ("아스콘", "포장", "표층", "기층", "보조기층", "기계포설")) and unit == "m2":
            if not any(k in full_label for k in ("깨기", "절단", "철거")):
                bucket["pavement_m2"] += qty
                continue

        # 9. Grouting / Water-cutoff (약액주입 / 그라우팅) — never sum incompatible units!
        if any(k in full_up for k in ("약액주입", "그라우팅", "주입공", "LW", "SGR", "JSP", "차수")) and unit in ("m3", "m", "공"):
            if not bucket["grouting_unit"]:
                bucket["grouting_unit"] = unit
            if bucket["grouting_unit"] == unit:
                bucket["grouting_qty"] += qty
            continue

        # 10. Other notable materials (for transparency on "기타 사항")
        if unit in ("m3", "m2", "ton", "m", "ea", "본", "공", "개소") and qty >= 1.0:
            short_lbl = (c1_raw or last_c1 or c2_raw or "")[:22]
            if short_lbl and not any(k in short_lbl for k in ("소계", "합계", "계", "비고")):
                prev = bucket["other_items"][(short_lbl, unit)]
                prev[0] += qty
                prev[1] = unit


def _merge_workbook_into_bucket(
    wb_f,
    wb_v,
    sel: Dict[str, List[str]],
    cfg: ScopeConfig,
    target_bucket: Dict[str, Any],
    fname: str,
) -> None:
    """
    Parse a workbook's selected summary sheets into per-role temporary buckets first,
    then merge into target_bucket WITHOUT double-counting when a workbook has both
    a combined '자재집계' sheet and dedicated '철근집계'/'레미콘집계'/'강재집계' sheets!
    """
    role_buckets: Dict[str, Dict[str, Any]] = {}
    for role, snames in sel.items():
        if not snames:
            continue
        rb = _make_empty_bucket(role)
        for sn in snames:
            target_bucket["sheets_used"].append(f"{fname}[{sn}]")
            _parse_sheet_into_bucket(wb_f[sn], wb_v[sn], role, cfg, rb, fname, sn)
        role_buckets[role] = rb

    gen = role_buckets.get("general")
    reb = role_buckets.get("rebar")
    stl = role_buckets.get("steel")
    cnc = role_buckets.get("concrete")

    # 1. Concrete: prefer dedicated concrete sheet if populated, else general
    conc_src = cnc if (cnc and (cnc["concrete_rc_m3"] + cnc["concrete_plain_m3"]) > 0.01) else gen
    if conc_src:
        target_bucket["concrete_rc_m3"] += conc_src["concrete_rc_m3"]
        target_bucket["concrete_plain_m3"] += conc_src["concrete_plain_m3"]
        for sp, v in conc_src["concrete_by_spec"].items():
            target_bucket["concrete_by_spec"][sp] += v
    if gen:
        target_bucket["concrete_pour_m3"] += gen["concrete_pour_m3"]

    # 2. Rebar: prefer dedicated rebar sheet if populated, else general (never sum both!)
    reb_src = reb if (reb and reb["rebar_net_ton"] > 0.001) else gen
    if reb_src:
        target_bucket["rebar_net_ton"] += reb_src["rebar_net_ton"]
        for dia, v in reb_src["rebar_by_dia"].items():
            target_bucket["rebar_by_dia"][dia] += v
    if gen:
        target_bucket["rebar_work_ton"] += gen["rebar_work_ton"]

    # 3. Steel: prefer dedicated steel sheet if populated, else general (never sum both!)
    stl_src = stl if (stl and stl["steel_ton"] > 0.001) else gen
    if stl_src:
        target_bucket["steel_ton"] += stl_src["steel_ton"]

    # 4. All other quantities come from general sheet
    if gen:
        for k in ("formwork_m2", "excavation_m3", "backfill_m3", "spoil_m3", "shotcrete_m3", "waterproof_m2", "pavement_m2"):
            target_bucket[k] += gen[k]
        if gen["grouting_unit"] and gen["grouting_qty"] > 0:
            if not target_bucket["grouting_unit"]:
                target_bucket["grouting_unit"] = gen["grouting_unit"]
            if target_bucket["grouting_unit"] == gen["grouting_unit"]:
                target_bucket["grouting_qty"] += gen["grouting_qty"]
        for key, (val, u) in gen["other_items"].items():
            prev = target_bucket["other_items"][key]
            prev[0] += val
            prev[1] = u
        for key, (val, u) in gen["line_items"].items():
            prev = target_bucket["line_items"][key]
            prev[0] += val
            prev[1] = u

    # Merge dedicated rebar/steel/concrete BOM items only if not already captured in general
    for extra_src in (reb_src, stl_src, conc_src):
        if extra_src and extra_src is not gen:
            for key, (val, u) in extra_src["line_items"].items():
                if key not in target_bucket["line_items"]:
                    target_bucket["line_items"][key][0] += val
                    target_bucket["line_items"][key][1] = u


class QuantityAnalyzer:
    """
    Aggregates trade-level & project-wide quantities across all audited workbooks,
    estimates project length, evaluates engineering consistency & smart outliers
    (without showing rigid min~max reference ranges).
    """

    def __init__(self, cfg: ScopeConfig):
        self.cfg = cfg
        self._seq = 0

    def _next_id(self) -> str:
        self._seq += 1
        return f"QA-{self._seq:04d}"

    def analyze(
        self,
        workbooks_f: Dict[str, Any],
        workbooks_v: Dict[str, Any],
        path_map: Dict[str, str],
        project_dir: str,
        cad_tables: Optional[List[Any]] = None,
    ) -> Tuple[Dict[str, Any], List[Dict[str, Any]], List[AuditIssue]]:
        trade_buckets: Dict[str, Dict[str, Any]] = {}
        master_buckets: List[Dict[str, Any]] = []
        length_hints: Dict[str, Any] = {
            "explicit_lengths": [],
            "sta_no_positions": [],
            "sta_km_positions": [],
        }

        # Pass 1: Classify files & collect length hints + per-trade material totals
        file_infos: List[Tuple[str, str, str, str, bool]] = []
        for wkey in sorted(workbooks_f.keys()):
            fpath = path_map.get(wkey, wkey)
            fname = os.path.basename(fpath)
            try:
                rel = os.path.relpath(fpath, project_dir)
            except Exception:
                rel = fname
            wb_f = workbooks_f[wkey]
            trade, is_master = _classify_trade(fname, rel, wb_f.sheetnames)
            file_infos.append((wkey, fpath, fname, trade, is_master))

        has_non_master = any(not is_m for _, _, _, _, is_m in file_infos)

        for wkey, fpath, fname, trade, is_master in file_infos:
            wb_f = workbooks_f[wkey]
            wb_v = workbooks_v[wkey]

            # Collect length hints from all visible print sheets (lightweight scan, skipping hidden rows/cols)
            for sname in wb_f.sheetnames:
                ws_f = wb_f[sname]
                if self.cfg.exclude_hidden_sheets and ws_f.sheet_state != "visible":
                    continue
                if is_non_print_sheet(sname, self.cfg):
                    continue
                hrows_l = get_hidden_rows(ws_f) if self.cfg.exclude_hidden_rows else set()
                hcols_l = get_hidden_cols(ws_f) if self.cfg.exclude_hidden_cols else set()
                ws_v = wb_v[sname]
                tokens = []
                for (r, c), cell in ws_v._cells.items():
                    if r <= 40 and r not in hrows_l and c not in hcols_l and isinstance(cell.value, str) and len(cell.value.strip()) >= 2:
                        tokens.append(cell.value.strip())
                _extract_length_hints_from_sheet(sname, tokens, length_hints)

            # Pick primary summary sheets
            sel = _select_primary_summary_sheets(wb_f, self.cfg)
            if not any(sel.values()):
                continue

            if is_master and has_non_master:
                mb = _make_empty_bucket(f"총괄표 ({os.path.splitext(fname)[0][:24]})", is_master=True)
                mb["files"].append(fname)
                _merge_workbook_into_bucket(wb_f, wb_v, sel, self.cfg, mb, fname)
                master_buckets.append(mb)
            else:
                # If project ONLY has master files, treat it as regular bucket
                b_key = trade if not is_master else "전체 공종 (총괄표)"
                if b_key not in trade_buckets:
                    trade_buckets[b_key] = _make_empty_bucket(b_key, is_master=False)
                b = trade_buckets[b_key]
                b["files"].append(fname)
                _merge_workbook_into_bucket(wb_f, wb_v, sel, self.cfg, b, fname)

        detected_length_m, length_source = _finalize_detected_length(length_hints)

        # Build finalized trade rows + project totals
        trade_order = [
            "토공", "가시설공", "지하연속벽", "구조물공", "교량 하부공", "교량 상부공",
            "옹벽공", "보강·차수공", "관로·포설공", "포장·부대공", "기타공종", "전체 공종 (총괄표)",
        ]
        ordered_keys = sorted(
            trade_buckets.keys(),
            key=lambda k: (trade_order.index(k) if k in trade_order else 99, k),
        )

        # Compute project totals first (for share % calculation)
        def _resolve_conc(b: Dict[str, Any]) -> float:
            c_mat = b["concrete_rc_m3"] + b["concrete_plain_m3"]
            return c_mat if c_mat > 0.01 else b["concrete_pour_m3"]

        def _resolve_rebar(b: Dict[str, Any]) -> float:
            return b["rebar_net_ton"] if b["rebar_net_ton"] > 0.001 else b["rebar_work_ton"]

        tot_conc = sum(_resolve_conc(trade_buckets[k]) for k in ordered_keys)
        tot_conc_rc = sum(trade_buckets[k]["concrete_rc_m3"] for k in ordered_keys)
        tot_conc_plain = sum(trade_buckets[k]["concrete_plain_m3"] for k in ordered_keys)
        tot_rebar = sum(_resolve_rebar(trade_buckets[k]) for k in ordered_keys)
        tot_form = sum(trade_buckets[k]["formwork_m2"] for k in ordered_keys)
        tot_excav = sum(trade_buckets[k]["excavation_m3"] for k in ordered_keys)
        tot_backfill = sum(trade_buckets[k]["backfill_m3"] for k in ordered_keys)
        tot_spoil = sum(trade_buckets[k]["spoil_m3"] for k in ordered_keys)
        tot_steel = sum(trade_buckets[k]["steel_ton"] for k in ordered_keys)
        tot_shot = sum(trade_buckets[k]["shotcrete_m3"] for k in ordered_keys)
        tot_wp = sum(trade_buckets[k]["waterproof_m2"] for k in ordered_keys)
        tot_pave = sum(trade_buckets[k]["pavement_m2"] for k in ordered_keys)

        conc_by_spec_all: Dict[str, float] = defaultdict(float)
        rebar_by_dia_all: Dict[str, float] = defaultdict(float)

        trades_out: List[Dict[str, Any]] = []
        anomalies: List[Dict[str, Any]] = []
        ratio_checks: List[Dict[str, Any]] = []
        issues: List[AuditIssue] = []

        for k in ordered_keys:
            b = trade_buckets[k]
            conc = _resolve_conc(b)
            conc_rc = b["concrete_rc_m3"]
            conc_plain = b["concrete_plain_m3"]
            conc_pour = b["concrete_pour_m3"]
            rebar = _resolve_rebar(b)
            form = b["formwork_m2"]
            excav = b["excavation_m3"]
            backfill = b["backfill_m3"]
            spoil = b["spoil_m3"]
            steel = b["steel_ton"]
            shot = b["shotcrete_m3"]
            wp = b["waterproof_m2"]
            pave = b["pavement_m2"]

            for sp, v in b["concrete_by_spec"].items():
                conc_by_spec_all[sp] += v
            for dia, v in b["rebar_by_dia"].items():
                rebar_by_dia_all[dia] += v

            # Engineering ratios (computed on RC concrete when available, else total concrete)
            rc_base = conc_rc if conc_rc >= 5.0 else conc
            rebar_ratio = round((rebar * 1000.0) / rc_base, 1) if (rc_base >= 5.0 and rebar > 0.001) else None
            form_ratio = round(form / conc, 2) if (conc >= 5.0 and form > 0.1) else None

            # Smart outlier / anomaly checks (NO rigid range text!)
            trade_flags: List[Dict[str, str]] = []

            # 1. Rebar ratio outlier check
            if conc_rc >= 30.0 and rebar <= 0.001 and k not in ("토공", "포장·부대공", "보강·차수공"):
                msg = f"{k}에 철근콘크리트({conc_rc:,.1f}㎥)가 계상되었으나 철근 수량이 집계되지 않음 — 철근집계 누락 또는 무근 분류 여부 확인"
                trade_flags.append({"level": "확인필요", "type": "철근미집계", "message": msg})
                anomalies.append({"trade": k, "level": "확인필요", "category": "철근비·누락의심", "metric": f"RC {conc_rc:,.1f}㎥ / 철근 0t", "message": msg})
            elif rebar_ratio is not None and (conc_rc >= 20.0 or (conc_plain <= 0.01 and rc_base >= 20.0)):
                if rebar_ratio > 380.0:
                    msg = f"{k} 철근비({rebar_ratio:,.1f} kg/㎥)가 콘크리트량({rc_base:,.1f}㎥) 대비 매우 높음 — 철근 단위(kg↔ton) 혼용, 중복 집계 또는 가시설 철근 합산 여부 확인"
                    trade_flags.append({"level": "이상치", "type": "철근비과다", "message": msg})
                    anomalies.append({"trade": k, "level": "이상치", "category": "철근비 이상치", "metric": f"{rebar_ratio:,.1f} kg/㎥", "message": msg})
                    issues.append(AuditIssue(
                        issue_id=self._next_id(), severity="검토필요", source="QUANTITY", category="공종물량이상치",
                        file_name=", ".join(b["files"][:2]), file_path="",
                        sheet_or_drawing=k, location="철근비 검토",
                        item_name=f"{k} 철근비 과다 의심",
                        current_value=f"{rebar_ratio} kg/㎥", expected_value="단위·중복 집계 확인",
                        diff_value="", unit="kg/㎥",
                        formula_or_expr=f"철근 {rebar:,.2f}t ÷ 콘크리트 {rc_base:,.2f}㎥",
                        detail=msg,
                        instruction=f"{k}의 철근({rebar:,.2f}t)과 콘크리트({rc_base:,.2f}㎥) 수량에 중복 집계나 단위 착오(kg↔ton)가 없는지 확인할 것.",
                        rule_ref="공종별 물량 타당성(철근비 이상치)",
                    ))
                elif rebar_ratio < 20.0:
                    msg = f"{k} 철근비({rebar_ratio:,.1f} kg/㎥)가 콘크리트량({rc_base:,.1f}㎥) 대비 매우 낮음 — 일부 철근 시트 미반영 또는 무근 콘크리트 혼입 여부 확인"
                    trade_flags.append({"level": "이상치", "type": "철근비과소", "message": msg})
                    anomalies.append({"trade": k, "level": "이상치", "category": "철근비 이상치", "metric": f"{rebar_ratio:,.1f} kg/㎥", "message": msg})

            # 2. Formwork ratio outlier check (skip slurry wall / ground improvement / earthwork)
            if conc >= 40.0 and k in ("구조물공", "교량 하부공", "교량 상부공", "옹벽공"):
                if form <= 0.1:
                    msg = f"{k}에 콘크리트({conc:,.1f}㎥)가 계상되었으나 거푸집 면적이 집계되지 않음 — 거푸집 항목 누락 또는 프리캐스트(PC) 공법 여부 확인"
                    trade_flags.append({"level": "확인필요", "type": "거푸집미집계", "message": msg})
                    anomalies.append({"trade": k, "level": "확인필요", "category": "거푸집 누락의심", "metric": f"콘크리트 {conc:,.1f}㎥ / 거푸집 0㎡", "message": msg})
                elif form_ratio is not None and (form_ratio > 10.0 or form_ratio < 0.3):
                    direction = "매우 높음" if form_ratio > 10.0 else "매우 낮음"
                    msg = f"{k} 거푸집비({form_ratio:,.2f} ㎡/㎥)가 콘크리트량({conc:,.1f}㎥) 대비 {direction} — 거푸집 면적 중복/누락 또는 단위 착오 확인"
                    trade_flags.append({"level": "이상치", "type": "거푸집비이상", "message": msg})
                    anomalies.append({"trade": k, "level": "이상치", "category": "거푸집비 이상치", "metric": f"{form_ratio:,.2f} ㎡/㎥", "message": msg})

            # 3. Concrete Material vs Placement (타설량) consistency check
            c_mat = conc_rc + conc_plain
            if c_mat >= 20.0 and conc_pour >= 20.0:
                diff_pct = abs(conc_pour - c_mat) / max(c_mat, 1e-6) * 100.0
                if diff_pct > 8.0:
                    msg = f"{k} 콘크리트 규격 합계({c_mat:,.1f}㎥)와 타설 수량 합계({conc_pour:,.1f}㎥)가 {diff_pct:.1f}% 차이남 — 무근 제외 여부 또는 타설 누락·중복 확인"
                    trade_flags.append({"level": "이상치", "type": "타설불일치", "message": msg})
                    anomalies.append({"trade": k, "level": "이상치", "category": "콘크리트↔타설 불일치", "metric": f"{c_mat:,.1f} vs {conc_pour:,.1f}㎥", "message": msg})
                    issues.append(AuditIssue(
                        issue_id=self._next_id(), severity="검토필요", source="QUANTITY", category="자재↔시공물량불일치",
                        file_name=", ".join(b["files"][:2]), file_path="",
                        sheet_or_drawing=k, location="콘크리트·타설 대조",
                        item_name=f"{k} 콘크리트량 vs 타설량 불일치",
                        current_value=f"타설 {conc_pour:,.1f}㎥", expected_value=f"콘크리트 {c_mat:,.1f}㎥",
                        diff_value=round(c_mat - conc_pour, 2), unit="㎥",
                        formula_or_expr=f"규격합계 {c_mat:,.1f}㎥ vs 타설합계 {conc_pour:,.1f}㎥ (차이 {diff_pct:.1f}%)",
                        detail=msg,
                        instruction=f"{k} 집계표에서 콘크리트(레미콘) 물량과 펌프카/인력 타설 물량의 불일치 사유(할증·무근 제외·누락)를 확인할 것.",
                        rule_ref="콘크리트 자재량 ↔ 타설량 정합성",
                    ))

            # 4. Rebar Net vs Rebar Work (가공조립) consistency check
            # Skip slurry wall (uses 철근망 제작/설치 for main wall and 가공조립 only for guide wall)
            if k != "지하연속벽" and b["rebar_net_ton"] >= 2.0 and b["rebar_work_ton"] >= 2.0:
                diff_pct = abs(b["rebar_net_ton"] - b["rebar_work_ton"]) / max(b["rebar_net_ton"], 1e-6) * 100.0
                if diff_pct > 10.0:
                    msg = f"{k} 철근 집계량({b['rebar_net_ton']:,.2f}t)과 철근 가공조립량({b['rebar_work_ton']:,.2f}t)이 {diff_pct:.1f}% 차이남 — 할증(3%) 적용 구분 또는 반영 누락 확인"
                    trade_flags.append({"level": "이상치", "type": "철근가공불일치", "message": msg})
                    anomalies.append({"trade": k, "level": "이상치", "category": "철근↔가공조립 불일치", "metric": f"{b['rebar_net_ton']:,.2f} vs {b['rebar_work_ton']:,.2f}t", "message": msg})

            # 5. Earthwork Mass Balance (토공 수지)
            if excav >= 50.0 and (backfill > 0.1 or spoil > 0.1):
                out_earth = backfill + spoil
                ratio_e = (out_earth / excav) * 100.0
                if ratio_e > 145.0 or ratio_e < 45.0:
                    direction = "초과" if ratio_e > 145.0 else "부족"
                    msg = f"{k} 토공 수지 이상: 터파기({excav:,.1f}㎥) 대비 되메우기({backfill:,.1f}㎥)+잔토처리({spoil:,.1f}㎥) 합계({out_earth:,.1f}㎥)가 {ratio_e:.0f}%로 크게 {direction}함"
                    trade_flags.append({"level": "확인필요", "type": "토공수지이상", "message": msg})
                    anomalies.append({"trade": k, "level": "확인필요", "category": "토공 수지 불균형", "metric": f"처리/굴착 {ratio_e:.0f}%", "message": msg})

            # Top other notable items (up to 3)
            top_others = sorted(
                [(lbl, round(val, 2), u) for (lbl, _), (val, u) in b["other_items"].items() if val > 0.1],
                key=lambda x: x[1],
                reverse=True,
            )[:3]

            # Compact full trade BOM (prioritize major structural units m3/ton/m2/m before EA/kg accessories)
            _unit_prio = {"m3": 0, "ton": 0, "m2": 1, "m": 2, "공": 3, "본": 3, "개소": 3}
            line_items_list = sorted(
                [
                    {"item": lbl, "qty": round(val, 2), "unit": u}
                    for (lbl, _), (val, u) in b["line_items"].items()
                    if val > 0.001
                ],
                key=lambda x: (_unit_prio.get(x["unit"], 5), -x["qty"]),
            )[:30]

            # Build per-trade summary row
            verdict = "적정"
            if any(f["level"] == "이상치" for f in trade_flags):
                verdict = "이상치 의심"
            elif trade_flags:
                verdict = "확인 필요"

            row_obj = {
                "trade": k,
                "files": b["files"],
                "sheets_used": b["sheets_used"],
                "concrete_m3": round(conc, 2),
                "concrete_rc_m3": round(conc_rc, 2),
                "concrete_plain_m3": round(conc_plain, 2),
                "concrete_pour_m3": round(conc_pour, 2),
                "concrete_share_pct": round(conc / tot_conc * 100.0, 1) if tot_conc > 0.01 else 0.0,
                "rebar_ton": round(rebar, 3),
                "rebar_work_ton": round(b["rebar_work_ton"], 3),
                "rebar_share_pct": round(rebar / tot_rebar * 100.0, 1) if tot_rebar > 0.001 else 0.0,
                "formwork_m2": round(form, 2),
                "formwork_share_pct": round(form / tot_form * 100.0, 1) if tot_form > 0.01 else 0.0,
                "excavation_m3": round(excav, 2),
                "backfill_m3": round(backfill, 2),
                "spoil_m3": round(spoil, 2),
                "excavation_share_pct": round(excav / tot_excav * 100.0, 1) if tot_excav > 0.01 else 0.0,
                "steel_ton": round(steel, 3),
                "shotcrete_m3": round(shot, 2),
                "waterproof_m2": round(wp, 2),
                "pavement_m2": round(pave, 2),
                "grouting_qty": round(b["grouting_qty"], 2),
                "grouting_unit": b["grouting_unit"],
                "rebar_ratio_kg_m3": rebar_ratio,
                "formwork_ratio_m2_m3": form_ratio,
                "other_items": [{"name": n, "qty": q, "unit": u} for n, q, u in top_others],
                "line_items": line_items_list,
                "verdict": verdict,
                "flags": trade_flags,
            }
            trades_out.append(row_obj)

            if rebar_ratio is not None or form_ratio is not None:
                ratio_checks.append({
                    "trade": k,
                    "concrete_m3": round(conc, 2),
                    "rebar_ton": round(rebar, 3),
                    "formwork_m2": round(form, 2),
                    "rebar_kg_per_m3": rebar_ratio,
                    "formwork_m2_per_m3": form_ratio,
                    "verdict": verdict,
                })

        # Cross-check: Individual Trade Sums vs Primary Master Summary Workbook (avoid 2x summing overlapping master files)
        master_comparisons: List[Dict[str, Any]] = []
        if master_buckets and trades_out:
            primary_mb = max(master_buckets, key=lambda mb: (_resolve_conc(mb) + _resolve_rebar(mb) * 10.0 + mb["steel_ton"] * 5.0))
            m_conc = _resolve_conc(primary_mb)
            m_rebar = _resolve_rebar(primary_mb)
            m_steel = primary_mb["steel_ton"]
            m_files = list(primary_mb["files"])
            master_comparisons.append({
                "files": m_files,
                "concrete_m3": round(m_conc, 2),
                "rebar_ton": round(m_rebar, 3),
                "steel_ton": round(m_steel, 3),
                "trade_sum_concrete_m3": round(tot_conc, 2),
                "trade_sum_rebar_ton": round(tot_rebar, 3),
                "trade_sum_steel_ton": round(tot_steel, 3),
            })
            if m_conc >= 30.0 and tot_conc >= 30.0:
                diff_c = abs(m_conc - tot_conc) / max(m_conc, tot_conc) * 100.0
                if diff_c > 8.0:
                    msg = f"공종별 산출서 콘크리트 합계({tot_conc:,.1f}㎥)와 총괄자재집계표({m_conc:,.1f}㎥)가 {diff_c:.1f}% 차이남 — 총괄표 최신 반영 누락 또는 일부 공종 제외 여부 확인"
                    anomalies.append({"trade": "프로젝트 전체", "level": "이상치", "category": "총괄표↔공종합계 불일치", "metric": f"콘크리트 {diff_c:.1f}% 차이", "message": msg})
                    issues.append(AuditIssue(
                        issue_id=self._next_id(), severity="검토필요", source="CROSS-FILE", category="총괄표물량불일치",
                        file_name=", ".join(m_files[:2]), file_path="",
                        sheet_or_drawing="총괄표 ↔ 공종별 합계", location="콘크리트 총계",
                        item_name="전체 콘크리트 총괄표 대조",
                        current_value=f"총괄표 {m_conc:,.1f}㎥", expected_value=f"공종합계 {tot_conc:,.1f}㎥",
                        diff_value=round(tot_conc - m_conc, 2), unit="㎥",
                        formula_or_expr=f"공종별 합계 {tot_conc:,.1f}㎥ vs 총괄집계표 {m_conc:,.1f}㎥ (차이 {diff_c:.1f}%)",
                        detail=msg,
                        instruction="개별 공종 수량산출서와 총괄(자재)집계표의 콘크리트 수량이 일치하도록 최신본으로 재집계할 것.",
                        rule_ref="공종별 수량 합계 ↔ 총괄자재집계표 정합성",
                    ))
            if m_rebar >= 5.0 and tot_rebar >= 5.0:
                diff_r = abs(m_rebar - tot_rebar) / max(m_rebar, tot_rebar) * 100.0
                if diff_r > 8.0:
                    msg = f"공종별 산출서 철근 합계({tot_rebar:,.2f}t)와 총괄자재집계표({m_rebar:,.2f}t)가 {diff_r:.1f}% 차이남 — 할증(3%) 포함 여부 또는 공종 반영 누락 확인"
                    anomalies.append({"trade": "프로젝트 전체", "level": "이상치", "category": "총괄표↔공종합계 불일치", "metric": f"철근 {diff_r:.1f}% 차이", "message": msg})
                    issues.append(AuditIssue(
                        issue_id=self._next_id(), severity="검토필요", source="CROSS-FILE", category="총괄표물량불일치",
                        file_name=", ".join(m_files[:2]), file_path="",
                        sheet_or_drawing="총괄표 ↔ 공종별 합계", location="철근 총계",
                        item_name="전체 철근 총괄표 대조",
                        current_value=f"총괄표 {m_rebar:,.2f}t", expected_value=f"공종합계 {tot_rebar:,.2f}t",
                        diff_value=round(tot_rebar - m_rebar, 3), unit="ton",
                        formula_or_expr=f"공종별 합계 {tot_rebar:,.2f}t vs 총괄집계표 {m_rebar:,.2f}t (차이 {diff_r:.1f}%)",
                        detail=msg,
                        instruction="개별 공종 철근 수량(정미/할증 구분)과 총괄(자재)집계표의 철근 수량 일치 여부를 확인할 것.",
                        rule_ref="공종별 수량 합계 ↔ 총괄자재집계표 정합성",
                    ))

        # Per-meter extreme outlier check when length is auto-detected
        if detected_length_m and detected_length_m >= 5.0:
            conc_per_m = tot_conc / detected_length_m
            rebar_per_m = tot_rebar / detected_length_m
            if conc_per_m > 180.0:
                anomalies.append({
                    "trade": "프로젝트 전체", "level": "이상치", "category": "연장대비 이상치",
                    "metric": f"콘크리트 {conc_per_m:,.1f} ㎥/m",
                    "message": f"추정 연장({detected_length_m:,.1f}m) 대비 m당 콘크리트({conc_per_m:,.1f} ㎥/m)가 매우 큼 — 실제 총연장 입력 보정 또는 중복 집계 확인",
                })
            if rebar_per_m > 35.0:
                anomalies.append({
                    "trade": "프로젝트 전체", "level": "이상치", "category": "연장대비 이상치",
                    "metric": f"철근 {rebar_per_m:,.2f} ton/m",
                    "message": f"추정 연장({detected_length_m:,.1f}m) 대비 m당 철근({rebar_per_m:,.2f} ton/m)이 매우 큼 — 실제 총연장 입력 보정 또는 단위(kg↔ton) 확인",
                })

        # CAD rebar total for cross-reference display (normalize kg/kgf -> ton)
        cad_rebar_total = 0.0
        if cad_tables:
            for t in cad_tables:
                if getattr(t, "material_type", "") == "REBAR" and getattr(t, "cad_weight", None):
                    w_val = float(t.cad_weight)
                    u_str = str(getattr(t, "unit", "ton") or "ton").strip().lower()
                    if u_str in ("kg", "kgf"):
                        w_val /= 1000.0
                    cad_rebar_total += w_val

        overall_rebar_ratio = round((tot_rebar * 1000.0) / tot_conc_rc, 1) if (tot_conc_rc >= 5.0 and tot_rebar > 0.001) else (
            round((tot_rebar * 1000.0) / tot_conc, 1) if (tot_conc >= 5.0 and tot_rebar > 0.001) else None
        )
        overall_form_ratio = round(tot_form / tot_conc, 2) if (tot_conc >= 5.0 and tot_form > 0.1) else None

        analysis = {
            "detected_length_m": detected_length_m,
            "user_length_m": detected_length_m,
            "length_source": length_source,
            "totals": {
                "concrete_m3": round(tot_conc, 2),
                "concrete_rc_m3": round(tot_conc_rc, 2),
                "concrete_plain_m3": round(tot_conc_plain, 2),
                "rebar_ton": round(tot_rebar, 3),
                "formwork_m2": round(tot_form, 2),
                "excavation_m3": round(tot_excav, 2),
                "backfill_m3": round(tot_backfill, 2),
                "spoil_m3": round(tot_spoil, 2),
                "steel_ton": round(tot_steel, 3),
                "shotcrete_m3": round(tot_shot, 2),
                "waterproof_m2": round(tot_wp, 2),
                "pavement_m2": round(tot_pave, 2),
                "rebar_ratio_kg_m3": overall_rebar_ratio,
                "formwork_ratio_m2_m3": overall_form_ratio,
                "cad_rebar_total_ton": round(cad_rebar_total, 3),
            },
            "concrete_by_spec": [
                {"spec": sp, "m3": round(v, 2)}
                for sp, v in sorted(conc_by_spec_all.items(), key=lambda x: -x[1])
            ][:12],
            "rebar_by_dia": [
                {"dia": d, "ton": round(v, 3)}
                for d, v in sorted(rebar_by_dia_all.items(), key=lambda x: int(x[0][1:]) if x[0][1:].isdigit() else 99)
            ],
            "trades": trades_out,
            "master_comparisons": master_comparisons,
            "anomalies": anomalies,
            "cad_notes": {},
            "ai_deep_review": None,
        }
        return analysis, ratio_checks, issues
