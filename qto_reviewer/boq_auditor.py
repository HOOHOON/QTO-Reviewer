"""
Dedicated BOQ (내역서) <-> QTO (수량산출서) Cross-Audit Engine (B-1).
Completely isolated from QTO <-> CAD review mode.

Performs 6 core deterministic engineering audits:
  1. BOQ internal arithmetic & formula integrity (amount != qty * unit_price, mat+lab+exp sum,
     Excel formula errors, hidden-row SUM inclusion, adjacent SUM omission)
  2. Missing unit price (qty > 0, price == 0) & zero-qty ghost lines (price > 0, qty == 0)
  3. BOQ <-> QTO quantity mismatch with exact KRW cost impact (diff_qty * unit_price)
  4. Unit mismatch & 1,000x scale error (ton<->kg, m<->km/mm, m3<->m2)
  5. QTO -> BOQ omission & unverified BOQ line items (excluding lump-sum / indirect overhead)
  6. Duplicate-item unit-price divergence & 일위대가/단가산출서 unit-price cross-check
"""
import os
import re
from collections import defaultdict
from dataclasses import dataclass
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from openpyxl.utils import column_index_from_string, get_column_letter

from .excel_auditor import (
    CONC_SPEC_RE,
    EXCEL_ERRORS,
    SUM_RANGE_RE,
    eval_simple_excel_formula,
    get_hidden_cols,
    get_hidden_rows,
    in_bounds,
    is_non_print_sheet,
    parse_print_areas,
)
from .excel_loader import _select_latest_revisions, _should_skip_path, load_workbooks_pair
from .models import AuditIssue, ScopeConfig
from .quantity_analyzer import _select_primary_summary_sheets

BOQ_FILE_KW_RE = re.compile(
    r"(내역서|설계내역|공사내역|표준화내역|일위대가|단가산출|단가표|공사비|원가계산|실행내역|도급내역|boq)",
    re.IGNORECASE,
)
QTO_FILE_KW_RE = re.compile(
    r"(수량산출|수량집계|산출서|집계표|물량|토적|총괄수량|자재집계|qto)",
    re.IGNORECASE,
)

UNIT_PRICE_SHEET_RE = re.compile(r"(일위대가|단가산출|자재단가|기계경비|중기사용료|노임단가)", re.IGNORECASE)
OVERHEAD_SHEET_RE = re.compile(r"(원가계산서|공사비총괄|도급총괄|제경비|총괄표지|표지|목차|간지)", re.IGNORECASE)
SUBTOTAL_ROW_RE = re.compile(
    r"^(?:소\s*계|합\s*계|총\s*계|총\s*합\s*계|계|합|순공사원가|재료비계|노무비계|경비계|공사비계|total|sub\s*total|sum)$",
    re.IGNORECASE,
)
OVERHEAD_ITEM_RE = re.compile(
    r"(공통가설|안전관리비|산업안전|품질관리비|환경보전비|교통처리|이윤|일반관리비|부가가치세|"
    r"퇴직공제|국민건강|국민연금|산재보험|고용보험|노인장기요양|건설기계대여|하자보수|"
    r"시운전|준공도서|준공정리|계측관리|시험비|현장정리|운반비\(식\)|제잡비|공사이행)",
    re.IGNORECASE,
)
MAJOR_MAT_RE = re.compile(r"(콘크리트|레미콘|철근|거푸집|강재|형강|H[\-\s]?BEAM|터파기|굴착|되메우기|잔토|말뚝|파일|방수|포장|아스콘)", re.IGNORECASE)

_LEADING_NUM_RE = re.compile(r"^(?:[\(\[]?\d+(?:[\.\-]\d+)*[\)\]\.]?\s*|[①-⑳]\s*|[가-하]\.\s*|[-·•*※▶]\s*)")
_REBAR_SPEC_RE = re.compile(r"(?<![A-Za-z])(?:SHD|HD|SD|H|D)\s*-?\s*(10|13|16|19|22|25|29|32|35|38|41)(?!\d)", re.IGNORECASE)
_STEEL_SPEC_RE = re.compile(r"(?<![A-Za-z])(H|LS|L|S)\s*-?\s*(\d+(?:\.\d+)?)\s*[x×\*]\s*(\d+(?:\.\d+)?)(?:\s*[x×\*]\s*(\d+(?:\.\d+)?))?(?:\s*[x×\*]\s*(\d+(?:\.\d+)?))?", re.IGNORECASE)

_UNIT_CANON = {
    "m3": "m3", "㎥": "m3", "m³": "m3", "m^3": "m3", "cbm": "m3", "루베": "m3",
    "m2": "m2", "㎡": "m2", "m²": "m2", "m^2": "m2", "sqm": "m2", "헤베": "m2",
    "ton": "ton", "tonf": "ton", "t": "ton", "톤": "ton", "mt": "ton",
    "kg": "kg", "kgf": "kg",
    "m": "m", "lm": "m", "rm": "m",
    "km": "km",
    "mm": "mm",
    "cm": "cm",
    "ea": "ea", "개": "ea", "개소": "ea", "공": "ea", "본": "ea", "주": "ea", "조": "ea", "대": "ea", "매": "ea", "장": "ea", "set": "ea",
    "식": "ls", "일식": "ls", "ls": "ls", "l.s": "ls", "l/s": "ls",
    "인": "man", "일": "day", "hr": "hr", "시간": "hr", "회": "time",
}
_UNIT_SCALE_PAIRS: Dict[Tuple[str, str], float] = {
    ("ton", "kg"): 1000.0,
    ("kg", "ton"): 0.001,
    ("km", "m"): 1000.0,
    ("m", "km"): 0.001,
    ("m", "mm"): 1000.0,
    ("mm", "m"): 0.001,
    ("m", "cm"): 100.0,
    ("cm", "m"): 0.01,
}


def _clean_s(v: Any) -> str:
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\n", " ")).strip()


def _norm_unit_boq(u: Any) -> str:
    s = _clean_s(u).replace(" ", "").lower()
    if not s:
        return ""
    return _UNIT_CANON.get(s, s)


def _norm_text_for_match(s: str) -> str:
    t = _clean_s(s)
    t = _LEADING_NUM_RE.sub("", t)
    t = t.replace("×", "x").replace("＊", "*").replace("㎥", "m3").replace("㎡", "m2")
    t = re.sub(r"[\s\(\)\[\]\{\},/·•\-_:;]+", "", t).lower()
    return t


def _tokenize_item(name: str, spec: str) -> Set[str]:
    blob = f"{_clean_s(name)} {_clean_s(spec)}"
    blob = _LEADING_NUM_RE.sub("", blob)
    blob = blob.replace("×", "x").lower()
    toks = set(re.findall(r"[a-z0-9가-힣]+(?:\.[0-9]+)?", blob))
    stop = {"및", "등", "용", "형", "식", "포함", "제외", "별도", "기타", "설치", "시공", "공사"}
    return {t for t in toks if len(t) >= 2 or t.isdigit()} - stop


def _extract_hard_specs(name: str, spec: str) -> Dict[str, str]:
    """Extract hard engineering specs (concrete strength/slump, rebar dia, steel profile) that MUST NOT mismatch."""
    blob = f"{name} {spec}"
    out: Dict[str, str] = {}
    mc = CONC_SPEC_RE.search(blob)
    if mc:
        out["conc"] = f"{mc.group(1)}-{mc.group(2)}-{mc.group(3)}"
    mr = _REBAR_SPEC_RE.search(blob)
    if mr:
        out["rebar"] = f"D{mr.group(1)}"
    ms = _STEEL_SPEC_RE.search(blob)
    if ms:
        nums = [x for x in ms.groups()[1:] if x]
        out["steel"] = f"{ms.group(1).upper()}-{'x'.join(nums)}"
    return out


def _is_non_qto_overhead(item_name: str, unit_norm: str, trade: str = "") -> bool:
    if unit_norm == "ls":
        return True
    blob = f"{trade} {item_name}"
    return bool(OVERHEAD_ITEM_RE.search(blob))


def _cell_num(ws_v, ws_f, wb_v, wb_f, r: int, c: int) -> Optional[float]:
    cv = ws_v._cells.get((r, c))
    v = cv.value if cv is not None else None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        try:
            return float(s)
        except ValueError:
            pass
    if v is None and ws_f is not None:
        cf = ws_f._cells.get((r, c))
        fv = cf.value if cf is not None else None
        if isinstance(fv, str) and fv.startswith("="):
            return eval_simple_excel_formula(fv, ws_v, ws_f=ws_f, wb_v=wb_v, wb_f=wb_f)
    return None


@dataclass
class BoqLineItem:
    file_name: str
    file_path: str
    sheet: str
    row: int
    trade: str
    item_name: str
    spec: str
    unit_raw: str
    unit_norm: str
    qty: Optional[float]
    unit_price: Optional[float]
    amount: Optional[float]
    qty_loc: str
    price_loc: str
    amount_loc: str
    mat_amount: Optional[float] = None
    lab_amount: Optional[float] = None
    exp_amount: Optional[float] = None

    @property
    def display_name(self) -> str:
        return f"{self.item_name} ({self.spec})" if self.spec and self.spec not in self.item_name else self.item_name


@dataclass
class QtoLineItem:
    file_name: str
    file_path: str
    sheet: str
    row: int
    trade: str
    item_name: str
    spec: str
    unit_raw: str
    unit_norm: str
    qty: float
    qty_loc: str

    @property
    def display_name(self) -> str:
        return f"{self.item_name} ({self.spec})" if self.spec and self.spec not in self.item_name else self.item_name


def _expand_excel_paths(paths: List[str], cfg: ScopeConfig) -> Tuple[List[str], List[Tuple[str, str]]]:
    """Expand a mix of Excel file paths and directories into deduplicated latest-revision Excel files."""
    found: List[str] = []
    skipped: List[Tuple[str, str]] = []
    seen: Set[str] = set()
    # In BOQ/QTO mode, NEVER auto-skip '표준화내역서' / '표준화수량내역서'
    boq_cfg = ScopeConfig(
        exclude_hidden_sheets=cfg.exclude_hidden_sheets,
        exclude_hidden_rows=cfg.exclude_hidden_rows,
        exclude_hidden_cols=cfg.exclude_hidden_cols,
        restrict_to_print_area=cfg.restrict_to_print_area,
        exclude_non_print_sheets=cfg.exclude_non_print_sheets,
        non_print_sheet_keywords=list(cfg.non_print_sheet_keywords),
        exclude_folder_keywords=list(cfg.exclude_folder_keywords),
        exclude_file_keywords=["도면목차", "도곽번호", "목차", "~$"],
    )

    for raw in paths:
        p = str(raw or "").strip()
        if not p:
            continue
        ap = os.path.abspath(p)
        if os.path.isfile(ap):
            if ap.lower().endswith((".xlsx", ".xlsm", ".xls")) and not os.path.basename(ap).startswith("~$"):
                if ap.lower() not in seen:
                    seen.add(ap.lower())
                    found.append(ap)
        elif os.path.isdir(ap):
            for root, dirs, files in os.walk(ap):
                dirs[:] = sorted(d for d in dirs if not d.startswith("."))
                for fn in sorted(files):
                    if not fn.lower().endswith((".xlsx", ".xlsm", ".xls")):
                        continue
                    fp = os.path.abspath(os.path.join(root, fn))
                    rel = os.path.relpath(fp, ap)
                    reason = _should_skip_path(rel, fn, boq_cfg)
                    if reason:
                        skipped.append((fp, reason))
                        continue
                    if fp.lower() not in seen:
                        seen.add(fp.lower())
                        found.append(fp)

    kept, rev_skipped = _select_latest_revisions(found)
    skipped.extend(rev_skipped)
    return kept, skipped


def _sheet_looks_like_boq(ws_v) -> bool:
    """Inspect top 25 rows of a sheet to check if it has BOQ price/amount headers."""
    max_r = min(ws_v.max_row or 0, 25)
    max_c = min(ws_v.max_column or 0, 24)
    for r in range(1, max_r + 1):
        row_txts = []
        for c in range(1, max_c + 1):
            cell = ws_v._cells.get((r, c))
            if cell is not None and cell.value is not None:
                row_txts.append(_clean_s(cell.value).replace(" ", ""))
        joined = " ".join(row_txts)
        has_price = ("단가" in joined) or ("재료비" in joined and "노무비" in joined)
        has_amt = "금액" in joined
        if has_price and has_amt:
            return True
    return False


def classify_boq_and_qto_files(
    folder_path: str,
    cfg: Optional[ScopeConfig] = None,
) -> Dict[str, Any]:
    """
    Auto-classify all Excel files inside a single folder into:
      - boq_files (내역서·일위대가·단가표)
      - qto_files (수량산출서·집계표)
    Uses filename patterns first, then sheet header inspection for ambiguous files.
    """
    cfg = cfg or ScopeConfig()
    all_excels, skipped = _expand_excel_paths([folder_path], cfg)
    boq_files: List[str] = []
    qto_files: List[str] = []

    for fp in all_excels:
        bn = os.path.basename(fp)
        rel = os.path.relpath(fp, os.path.abspath(folder_path))
        is_boq_name = bool(BOQ_FILE_KW_RE.search(bn) or BOQ_FILE_KW_RE.search(os.path.dirname(rel)))
        is_qto_name = bool(QTO_FILE_KW_RE.search(bn) or QTO_FILE_KW_RE.search(os.path.dirname(rel)))

        if is_boq_name and not is_qto_name:
            boq_files.append(fp)
            continue
        if is_qto_name and not is_boq_name:
            qto_files.append(fp)
            continue

        # Ambiguous filename (or contains both keywords like '표준화수량내역서'): inspect sheet headers
        detected_boq = False
        if fp.lower().endswith((".xlsx", ".xlsm")):
            try:
                wb_f, wb_v = load_workbooks_pair(fp)
                try:
                    for sn in wb_v.sheetnames[:8]:
                        ws = wb_v[sn]
                        if getattr(ws, "sheet_state", "visible") != "visible":
                            continue
                        if _sheet_looks_like_boq(ws):
                            detected_boq = True
                            break
                finally:
                    wb_f.close()
                    wb_v.close()
            except Exception:
                detected_boq = is_boq_name
        else:
            detected_boq = is_boq_name

        if detected_boq:
            boq_files.append(fp)
        else:
            qto_files.append(fp)

    return {
        "boq_files": boq_files,
        "qto_files": qto_files,
        "skipped": skipped,
    }


def _detect_boq_header(ws_v) -> Optional[Dict[str, Any]]:
    """
    Detect BOQ table header row (1-row or 2-row merged Korean BOQ format:
    품명 | 규격 | 단위 | 수량 | 재료비(단가/금액) | 노무비(단가/금액) | 경비(단가/금액) | 합계(단가/금액)).
    """
    max_r = min(ws_v.max_row or 0, 28)
    max_c = min(ws_v.max_column or 0, 26)
    best: Optional[Dict[str, Any]] = None
    best_score = 0

    for r in range(1, max_r + 1):
        row1: Dict[int, str] = {}
        row2: Dict[int, str] = {}
        for c in range(1, max_c + 1):
            c1 = ws_v._cells.get((r, c))
            if c1 is not None and c1.value is not None:
                row1[c] = _clean_s(c1.value).replace(" ", "")
            if r + 1 <= max_r:
                c2 = ws_v._cells.get((r + 1, c))
                if c2 is not None and c2.value is not None:
                    row2[c] = _clean_s(c2.value).replace(" ", "")

        if not row1:
            continue

        # Check if row2 is a sub-header row (단가 / 금액)
        has_sub = sum(1 for v in row2.values() if v in ("단가", "금액", "수량", "규격", "단위")) >= 2
        data_start = r + 2 if has_sub else r + 1

        # Build effective top-group labels (carry forward merged group headers across columns!)
        top_grp: Dict[int, str] = {}
        cur_g = ""
        for c in range(1, max_c + 1):
            t1 = row1.get(c, "")
            if t1:
                cur_g = t1
            top_grp[c] = cur_g

        cols: Dict[str, Any] = {
            "header_row": r,
            "data_start": data_start,
            "name_col": None,
            "spec_col": None,
            "unit_col": None,
            "qty_col": None,
            "unit_price_col": None,
            "amount_col": None,
            "mat_amount_col": None,
            "lab_amount_col": None,
            "exp_amount_col": None,
        }
        price_cols: List[Tuple[int, str]] = []
        amount_cols: List[Tuple[int, str]] = []

        for c in range(1, max_c + 1):
            t1 = row1.get(c, "")
            t2 = row2.get(c, "") if has_sub else ""
            comb = f"{t1}{t2}"
            cl = comb.lower()

            if cols["name_col"] is None and any(k in t1 for k in ("품명", "공종", "항목", "내역명", "명칭", "비목")):
                cols["name_col"] = c
            elif cols["spec_col"] is None and any(k in comb for k in ("규격", "치수", "형상", "spec")):
                cols["spec_col"] = c
            elif cols["unit_col"] is None and (t1 in ("단위", "unit") or t2 in ("단위", "unit") or "단위" == comb):
                cols["unit_col"] = c
            elif cols["qty_col"] is None and (any(k in comb for k in ("수량", "물량", "설계수량")) or cl == "qty"):
                if "할증" not in comb:
                    cols["qty_col"] = c

            # Price & Amount columns (either single-row or 2-row merged under 재료비/노무비/경비/합계)
            grp = top_grp.get(c, "")
            if t2 == "단가" or (not has_sub and "단가" in t1):
                price_cols.append((c, grp))
            elif t2 == "금액" or (not has_sub and ("금액" in t1 or t1 in ("합계금액", "도급액", "공사비"))):
                amount_cols.append((c, grp))
                if "재료비" in grp:
                    cols["mat_amount_col"] = c
                elif "노무비" in grp:
                    cols["lab_amount_col"] = c
                elif "경비" in grp:
                    cols["exp_amount_col"] = c

        # Pick primary unit_price & amount column: prefer '합계'/'계' group, else rightmost
        if price_cols:
            tot_p = [c for c, g in price_cols if any(k in g for k in ("합계", "총", "계"))]
            cols["unit_price_col"] = tot_p[-1] if tot_p else price_cols[-1][0]
        if amount_cols:
            tot_a = [c for c, g in amount_cols if any(k in g for k in ("합계", "총", "계"))]
            cols["amount_col"] = tot_a[-1] if tot_a else amount_cols[-1][0]

        score = sum(
            2 if cols[k] is not None else 0
            for k in ("name_col", "qty_col", "unit_price_col", "amount_col")
        ) + (1 if cols["spec_col"] else 0) + (1 if cols["unit_col"] else 0)

        if cols["name_col"] and cols["qty_col"] and (cols["unit_price_col"] or cols["amount_col"]) and score > best_score:
            best = cols
            best_score = score

    return best


def _detect_qto_header(ws_v) -> Optional[Dict[str, Any]]:
    """Detect QTO summary table header (품명/공종, 규격, 단위, 수량)."""
    max_r = min(ws_v.max_row or 0, 28)
    max_c = min(ws_v.max_column or 0, 22)
    best: Optional[Dict[str, Any]] = None
    best_score = 0

    for r in range(1, max_r + 1):
        row1: Dict[int, str] = {}
        row2: Dict[int, str] = {}
        for c in range(1, max_c + 1):
            c1 = ws_v._cells.get((r, c))
            if c1 is not None and c1.value is not None:
                row1[c] = _clean_s(c1.value).replace(" ", "")
            if r + 1 <= max_r:
                c2 = ws_v._cells.get((r + 1, c))
                if c2 is not None and c2.value is not None:
                    row2[c] = _clean_s(c2.value).replace(" ", "")
        if not row1:
            continue
        has_sub = sum(1 for v in row2.values() if any(k in v for k in ("수량", "설계", "금회", "합계", "정미", "할증"))) >= 1
        data_start = r + 2 if has_sub else r + 1

        cols: Dict[str, Any] = {
            "header_row": r,
            "data_start": data_start,
            "name_col": None,
            "spec_col": None,
            "unit_col": None,
            "qty_col": None,
        }
        qty_cands: List[Tuple[int, int]] = []  # (priority, col)

        for c in range(1, max_c + 1):
            t1 = row1.get(c, "")
            t2 = row2.get(c, "") if has_sub else ""
            comb = f"{t1}{t2}"
            if cols["name_col"] is None and any(k in t1 for k in ("품명", "공종", "항목", "명칭", "부재", "구분")):
                cols["name_col"] = c
            elif cols["spec_col"] is None and any(k in comb for k in ("규격", "치수", "형상", "재질")):
                cols["spec_col"] = c
            elif cols["unit_col"] is None and ("단위" in comb or comb.lower() == "unit"):
                cols["unit_col"] = c

            if any(k in comb for k in ("증감", "전회", "기성", "단가", "금액", "비고")):
                continue
            if any(k in comb for k in ("설계수량", "할증수량", "계상수량", "총수량", "합계수량")):
                qty_cands.append((3, c))
            elif any(k in comb for k in ("수량", "물량", "계", "합계")) and "단위" not in comb:
                qty_cands.append((2 if "수량" in comb else 1, c))

        if qty_cands:
            qty_cands.sort(key=lambda x: (x[0], x[1]))
            cols["qty_col"] = qty_cands[-1][1]

        score = (
            (3 if cols["name_col"] else 0)
            + (3 if cols["qty_col"] else 0)
            + (2 if cols["unit_col"] else 0)
            + (1 if cols["spec_col"] else 0)
        )
        if cols["name_col"] and cols["qty_col"] and score > best_score:
            best = cols
            best_score = score

    return best


class BoqQtoAuditor:
    """
    Completely isolated BOQ (내역서) <-> QTO (수량산출서) cross-audit engine.
    """

    def __init__(self, cfg: Optional[ScopeConfig] = None):
        self.cfg = cfg or ScopeConfig()
        self._seq = 0

    def _next_id(self) -> str:
        self._seq += 1
        return f"BOQ-{self._seq:04d}"

    def audit(
        self,
        boq_wbs_f: Dict[str, Any],
        boq_wbs_v: Dict[str, Any],
        boq_path_map: Dict[str, str],
        qto_wbs_f: Dict[str, Any],
        qto_wbs_v: Dict[str, Any],
        qto_path_map: Dict[str, str],
        progress_cb: Optional[Callable[[str, str, int], None]] = None,
    ) -> Tuple[List[AuditIssue], Dict[str, Any]]:
        issues: List[AuditIssue] = []
        boq_items: List[BoqLineItem] = []
        unit_price_ref: Dict[Tuple[str, str, str], Tuple[float, str, str, str]] = {}  # (norm_name, norm_spec, unit) -> (price, fname, sheet, loc)
        qto_items: List[QtoLineItem] = []

        # 1) Parse BOQ workbooks + internal arithmetic & formula checks
        for idx_b, (bkey, wb_f) in enumerate(boq_wbs_f.items(), 1):
            wb_v = boq_wbs_v[bkey]
            fpath = boq_path_map.get(bkey, bkey)
            fname = os.path.basename(fpath)
            if progress_cb:
                progress_cb(f"내역서 분석 중 ({idx_b}/{max(len(boq_wbs_f),1)})", fname, 25 + int(25 * idx_b / max(len(boq_wbs_f), 1)))
            self._parse_boq_workbook(fname, fpath, wb_f, wb_v, boq_items, unit_price_ref, issues)

        # 2) Parse QTO workbooks (summary sheets first to prevent double-counting)
        for idx_q, (qkey, wb_f) in enumerate(qto_wbs_f.items(), 1):
            wb_v = qto_wbs_v[qkey]
            fpath = qto_path_map.get(qkey, qkey)
            fname = os.path.basename(fpath)
            if progress_cb:
                progress_cb(f"수량산출서 집계 추출 중 ({idx_q}/{max(len(qto_wbs_f),1)})", fname, 52 + int(20 * idx_q / max(len(qto_wbs_f), 1)))
            self._parse_qto_workbook(fname, fpath, wb_f, wb_v, qto_items)

        # Aggregate duplicate exact QTO entries across sheets/files
        qto_agg = self._aggregate_qto_items(qto_items)

        # 3) Cross-match BOQ <-> QTO (2-stage matching)
        if progress_cb:
            progress_cb("내역서 ↔ 수량산출서 교차 대조 및 금액 영향 산출 중", f"내역 {len(boq_items)}행 · 산출 {len(qto_agg)}행", 76)
        comparisons, match_stats = self._cross_match_and_audit(boq_items, qto_agg, issues)

        # 4) Same-item unit-price divergence & 일위대가 unit-price check
        if progress_cb:
            progress_cb("동일 품목 단가 일관성 및 일위대가 대조 중", f"참조 단가표 {len(unit_price_ref)}건", 88)
        price_conflicts = self._audit_unit_price_consistency(boq_items, unit_price_ref, issues)

        # 5) Build trade-level cost summary & overall BOQ analysis dashboard payload
        trade_summary_map: Dict[str, Dict[str, Any]] = {}
        total_boq_amount = 0.0
        for bi in boq_items:
            amt = float(bi.amount or 0.0)
            total_boq_amount += amt
            tr = bi.trade or "일반공종"
            rec = trade_summary_map.setdefault(tr, {
                "trade": tr,
                "item_count": 0,
                "boq_amount": 0.0,
                "mismatch_count": 0,
                "cost_impact_krw": 0.0,
            })
            rec["item_count"] += 1
            rec["boq_amount"] += amt

        total_cost_impact = 0.0
        abs_cost_impact = 0.0
        for comp in comparisons:
            imp = float(comp.get("cost_impact_krw") or 0.0)
            if comp.get("status") in ("수량불일치", "단위불일치"):
                tr = comp.get("trade") or "일반공종"
                rec = trade_summary_map.setdefault(tr, {
                    "trade": tr, "item_count": 0, "boq_amount": 0.0, "mismatch_count": 0, "cost_impact_krw": 0.0
                })
                rec["mismatch_count"] += 1
                rec["cost_impact_krw"] += imp
                total_cost_impact += imp
                abs_cost_impact += abs(imp)

        trade_summary = sorted(
            [
                {
                    **v,
                    "boq_amount": round(v["boq_amount"]),
                    "cost_impact_krw": round(v["cost_impact_krw"]),
                }
                for v in trade_summary_map.values()
            ],
            key=lambda x: -x["boq_amount"],
        )

        # Sort issues by severity, then largest |cost_impact_krw| first!
        sev_rank = {"확정오류": 0, "검토필요": 1, "참고알림": 2}
        issues.sort(
            key=lambda x: (
                sev_rank.get(x.severity, 9),
                -abs(float((x.meta or {}).get("cost_impact_krw") or 0.0)),
                x.file_name,
                x.sheet_or_drawing,
                x.location,
            )
        )

        boq_analysis = {
            "files": {
                "boq_files": [os.path.basename(p) for p in boq_path_map.values()],
                "qto_files": [os.path.basename(p) for p in qto_path_map.values()],
            },
            "totals": {
                "boq_item_count": len(boq_items),
                "qto_item_count": len(qto_agg),
                "total_boq_amount": round(total_boq_amount),
                "net_cost_impact_krw": round(total_cost_impact),
                "abs_cost_impact_krw": round(abs_cost_impact),
                "matched_ok_count": match_stats["ok"],
                "mismatch_count": match_stats["mismatch"],
                "unit_mismatch_count": match_stats["unit_mismatch"],
                "boq_missing_count": match_stats["boq_missing"],
                "unverified_count": match_stats["unverified"],
                "overhead_count": match_stats["overhead"],
                "price_conflict_count": len(price_conflicts),
                "unit_price_ref_count": len(unit_price_ref),
            },
            "comparisons": comparisons,
            "trade_summary": trade_summary,
            "price_conflicts": price_conflicts,
        }
        return issues, boq_analysis

    def _parse_boq_workbook(
        self,
        fname: str,
        fpath: str,
        wb_f,
        wb_v,
        boq_items: List[BoqLineItem],
        unit_price_ref: Dict[Tuple[str, str, str], Tuple[float, str, str, str]],
        issues: List[AuditIssue],
    ) -> None:
        for sname in wb_f.sheetnames:
            ws_f = wb_f[sname]
            ws_v = wb_v[sname]
            if self.cfg.exclude_hidden_sheets and getattr(ws_f, "sheet_state", "visible") != "visible":
                continue
            if is_non_print_sheet(sname, self.cfg):
                continue
            if OVERHEAD_SHEET_RE.search(sname):
                continue

            hrows = get_hidden_rows(ws_f)
            hcols = get_hidden_cols(ws_f)
            bounds = parse_print_areas(ws_f) if self.cfg.restrict_to_print_area else []

            # Unit-price breakdown sheet (일위대가 / 단가산출서 / 자재단가표)
            if UNIT_PRICE_SHEET_RE.search(sname):
                self._extract_unit_price_sheet(fname, sname, ws_f, ws_v, wb_f, wb_v, hrows, unit_price_ref)
                continue

            hdr = _detect_boq_header(ws_v)
            if not hdr:
                continue

            name_c = hdr["name_col"]
            spec_c = hdr["spec_col"]
            unit_c = hdr["unit_col"]
            qty_c = hdr["qty_col"]
            price_c = hdr["unit_price_col"]
            amt_c = hdr["amount_col"]
            mat_c = hdr["mat_amount_col"]
            lab_c = hdr["lab_amount_col"]
            exp_c = hdr["exp_amount_col"]
            data_start = hdr["data_start"]
            max_r = ws_v.max_row or 0
            cur_trade = sname

            # Track visible Excel formula errors & hidden-row SUM on amount/qty columns
            check_cols = [c for c in (qty_c, price_c, amt_c) if c is not None]
            for r in range(data_start, max_r + 1):
                if self.cfg.exclude_hidden_rows and r in hrows:
                    continue
                if bounds and not in_bounds(r, name_c, bounds):
                    continue

                # Check Excel errors and hidden-row SUM in key numeric columns
                for cc in check_cols:
                    if self.cfg.exclude_hidden_cols and cc in hcols:
                        continue
                    cv = ws_v._cells.get((r, cc))
                    cf = ws_f._cells.get((r, cc))
                    vv = cv.value if cv is not None else None
                    vf = cf.value if cf is not None else None
                    coord = f"{get_column_letter(cc)}{r}"
                    row_lbl_preview = _clean_s(ws_v._cells.get((r, name_c)).value) if (r, name_c) in ws_v._cells else ""
                    if isinstance(vv, str) and any(e in vv for e in EXCEL_ERRORS):
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="확정오류", source="BOQ", category="내역수식에러",
                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                            item_name=row_lbl_preview[:45] or f"{sname} R{r}",
                            current_value=vv, expected_value="정상 수치", diff_value="", unit="",
                            formula_or_expr=str(vf or ""),
                            detail=f"내역서 셀({sname}!{coord})에 수식 오류({vv})가 발생했습니다.",
                            instruction=f"내역서 {sname}!{coord} 수식의 참조 오류를 수정하세요.",
                            rule_ref="내역서 수식 무결성",
                        ))
                    if isinstance(vf, str) and vf.startswith("=") and "SUM(" in vf.upper() and cc == amt_c:
                        for m in SUM_RANGE_RE.finditer(vf):
                            sc1, sr1 = column_index_from_string(m.group(1)), int(m.group(2))
                            sc2, sr2 = column_index_from_string(m.group(3)), int(m.group(4))
                            if sc1 == sc2 and sr2 > sr1:
                                h_sum = 0.0
                                h_hits = []
                                for rr in sorted(hrows):
                                    if sr1 <= rr <= min(sr2, max_r):
                                        hv = _cell_num(ws_v, ws_f, wb_v, wb_f, rr, sc1)
                                        if hv and abs(hv) > 1e-6:
                                            h_sum += hv
                                            h_hits.append(f"{get_column_letter(sc1)}{rr}={round(hv):,}원")
                                if h_hits and abs(h_sum) > 1.0:
                                    cur_v = _cell_num(ws_v, ws_f, wb_v, wb_f, r, cc) or 0.0
                                    issues.append(AuditIssue(
                                        issue_id=self._next_id(),
                                        severity="확정오류", source="BOQ", category="내역숨김행합산",
                                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                        item_name=row_lbl_preview[:45] or f"{sname} 합계",
                                        current_value=f"{round(cur_v):,}원",
                                        expected_value=f"{round(cur_v - h_sum):,}원",
                                        diff_value=f"{round(-h_sum):+,}원", unit="원",
                                        formula_or_expr=vf,
                                        detail=f"내역서 합계({coord})에 숨김행 금액({', '.join(h_hits[:3])})이 포함되어 공사비가 {round(h_sum):,}원 과다/불일치 집계됨.",
                                        instruction=f"반영 항목이면 숨김 해제, 제외 항목이면 {coord} SUM 범위에서 숨김행을 제외할 것.",
                                        rule_ref="내역서 표시합계 일치 원칙",
                                        meta={"cost_impact_krw": round(h_sum)},
                                    ))

                raw_name = _clean_s(ws_v._cells.get((r, name_c)).value) if (r, name_c) in ws_v._cells else ""
                if not raw_name:
                    continue
                if SUBTOTAL_ROW_RE.match(raw_name.replace(" ", "")):
                    continue

                raw_spec = _clean_s(ws_v._cells.get((r, spec_c)).value) if (spec_c and (r, spec_c) in ws_v._cells) else ""
                raw_unit = _clean_s(ws_v._cells.get((r, unit_c)).value) if (unit_c and (r, unit_c) in ws_v._cells) else ""
                qty = _cell_num(ws_v, ws_f, wb_v, wb_f, r, qty_c)
                u_price = _cell_num(ws_v, ws_f, wb_v, wb_f, r, price_c) if price_c else None
                amt = _cell_num(ws_v, ws_f, wb_v, wb_f, r, amt_c) if amt_c else None
                mat_a = _cell_num(ws_v, ws_f, wb_v, wb_f, r, mat_c) if mat_c else None
                lab_a = _cell_num(ws_v, ws_f, wb_v, wb_f, r, lab_c) if lab_c else None
                exp_a = _cell_num(ws_v, ws_f, wb_v, wb_f, r, exp_c) if exp_c else None

                # Section/trade header row (no unit, no qty, no unit_price)
                if not raw_unit and qty is None and u_price is None:
                    if len(raw_name) <= 40:
                        cur_trade = _LEADING_NUM_RE.sub("", raw_name).strip() or cur_trade
                    continue

                unit_norm = _norm_unit_boq(raw_unit)
                qty_loc = f"{get_column_letter(qty_c)}{r}"
                price_loc = f"{get_column_letter(price_c)}{r}" if price_c else qty_loc
                amt_loc = f"{get_column_letter(amt_c)}{r}" if amt_c else qty_loc

                # Check 1: Internal BOQ arithmetic (amount != qty * unit_price)
                if qty is not None and u_price is not None and amt is not None and qty > 0 and u_price > 0:
                    expected_amt = qty * u_price
                    diff_amt = amt - expected_amt
                    # Allow up to 10 KRW or 0.5% for integer truncation/flooring in Korean BOQs
                    if abs(diff_amt) > max(10.0, abs(expected_amt) * 0.005):
                        cf_amt = ws_f._cells.get((r, amt_c)) if amt_c else None
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="확정오류", source="BOQ", category="내역금액산술오류",
                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=amt_loc,
                            item_name=f"{raw_name} ({raw_spec})" if raw_spec else raw_name,
                            current_value=f"{round(amt):,}원",
                            expected_value=f"{round(expected_amt):,}원",
                            diff_value=f"{round(diff_amt):+,}원", unit="원",
                            formula_or_expr=str(cf_amt.value if cf_amt else f"{qty} × {round(u_price):,}"),
                            detail=f"내역서 금액({round(amt):,}원)이 수량({round(qty,3)}) × 단가({round(u_price):,}원) = {round(expected_amt):,}원과 {round(diff_amt):+,}원 불일치.",
                            instruction=f"{sname}!{amt_loc} 금액 수식(=수량×단가)을 검산하여 {round(expected_amt):,}원으로 정정할 것.",
                            rule_ref="내역서 금액 산술 검산",
                            meta={"cost_impact_krw": round(diff_amt), "boq_unit_price": u_price},
                        ))

                # Check 1B: mat_amount + lab_amount + exp_amount != total_amount
                if (
                    amt is not None and abs(amt) > 10.0
                    and (mat_a is not None or lab_a is not None or exp_a is not None)
                    and amt_c not in (mat_c, lab_c, exp_c)
                ):
                    parts_sum = float(mat_a or 0.0) + float(lab_a or 0.0) + float(exp_a or 0.0)
                    if parts_sum > 0 and abs(amt - parts_sum) > max(10.0, abs(amt) * 0.005):
                        diff_p = amt - parts_sum
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="확정오류", source="BOQ", category="내역금액산술오류",
                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=amt_loc,
                            item_name=f"{raw_name} ({raw_spec})" if raw_spec else raw_name,
                            current_value=f"{round(amt):,}원",
                            expected_value=f"{round(parts_sum):,}원",
                            diff_value=f"{round(diff_p):+,}원", unit="원",
                            formula_or_expr=f"재료비({round(mat_a or 0):,})+노무비({round(lab_a or 0):,})+경비({round(exp_a or 0):,})",
                            detail=f"합계금액({round(amt):,}원)이 재료비+노무비+경비 합({round(parts_sum):,}원)과 {round(diff_p):+,}원 불일치.",
                            instruction=f"{sname}!{amt_loc} 합계금액 수식을 재료비+노무비+경비 합계로 일치시킬 것.",
                            rule_ref="내역서 비목별 합계 검산",
                            meta={"cost_impact_krw": round(diff_p), "boq_unit_price": u_price or 0.0},
                        ))

                # Check 2: Missing unit price (qty > 0 and price == 0) or ghost line (price > 0 and qty == 0)
                if qty is not None and qty > 1e-6 and (u_price is None or u_price <= 0) and (amt is None or amt <= 0):
                    if not _is_non_qto_overhead(raw_name, unit_norm, cur_trade):
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="확정오류", source="BOQ", category="내역단가누락",
                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=price_loc,
                            item_name=f"{raw_name} ({raw_spec})" if raw_spec else raw_name,
                            current_value="단가 0원", expected_value="적정 단가 반영",
                            diff_value="", unit=raw_unit, formula_or_expr=f"수량={round(qty,3)} {raw_unit}",
                            detail=f"수량({round(qty,3)} {raw_unit})은 계상되어 있으나 단가·금액이 0원(누락)입니다.",
                            instruction=f"{sname}!{price_loc}에 일위대가/표준품셈 단가를 반영하거나 불필요 항목이면 삭제할 것.",
                            rule_ref="내역서 단가 누락 검증",
                            meta={"cost_impact_krw": 0},
                        ))
                elif u_price is not None and u_price > 0 and qty is not None and abs(qty) <= 1e-9:
                    issues.append(AuditIssue(
                        issue_id=self._next_id(),
                        severity="검토필요", source="BOQ", category="내역수량0항목",
                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=qty_loc,
                        item_name=f"{raw_name} ({raw_spec})" if raw_spec else raw_name,
                        current_value=f"수량 0 (단가 {round(u_price):,}원)", expected_value="수량 반영 또는 행 삭제",
                        diff_value="", unit=raw_unit, formula_or_expr="",
                        detail=f"단가({round(u_price):,}원)는 입력되어 있으나 수량이 0으로 남아 있는 미정리 항목입니다.",
                        instruction=f"수량산출서 누락 여부를 확인하고 미사용 항목이면 내역서에서 정리할 것.",
                        rule_ref="내역서 미정리 항목 검증",
                        meta={"cost_impact_krw": 0},
                    ))

                boq_items.append(BoqLineItem(
                    file_name=fname,
                    file_path=fpath,
                    sheet=sname,
                    row=r,
                    trade=cur_trade,
                    item_name=raw_name,
                    spec=raw_spec,
                    unit_raw=raw_unit,
                    unit_norm=unit_norm,
                    qty=qty,
                    unit_price=u_price,
                    amount=amt if amt is not None else ((qty * u_price) if (qty is not None and u_price is not None) else 0.0),
                    qty_loc=qty_loc,
                    price_loc=price_loc,
                    amount_loc=amt_loc,
                    mat_amount=mat_a,
                    lab_amount=lab_a,
                    exp_amount=exp_a,
                ))

    def _extract_unit_price_sheet(
        self,
        fname: str,
        sname: str,
        ws_f,
        ws_v,
        wb_f,
        wb_v,
        hrows: Set[int],
        unit_price_ref: Dict[Tuple[str, str, str], Tuple[float, str, str, str]],
    ) -> None:
        """Extract reference unit prices from 일위대가 / 단가산출서 / 자재단가표 sheets."""
        hdr = _detect_boq_header(ws_v)
        if not hdr:
            return
        name_c = hdr["name_col"]
        spec_c = hdr["spec_col"]
        unit_c = hdr["unit_col"]
        price_c = hdr["unit_price_col"] or hdr["amount_col"]
        if not price_c:
            return
        for r in range(hdr["data_start"], (ws_v.max_row or 0) + 1):
            if r in hrows:
                continue
            nm = _clean_s(ws_v._cells.get((r, name_c)).value) if (r, name_c) in ws_v._cells else ""
            if not nm or SUBTOTAL_ROW_RE.match(nm.replace(" ", "")):
                continue
            sp = _clean_s(ws_v._cells.get((r, spec_c)).value) if (spec_c and (r, spec_c) in ws_v._cells) else ""
            un = _norm_unit_boq(ws_v._cells.get((r, unit_c)).value if (unit_c and (r, unit_c) in ws_v._cells) else "")
            pr = _cell_num(ws_v, ws_f, wb_v, wb_f, r, price_c)
            if pr is not None and pr > 0:
                key = (_norm_text_for_match(nm), _norm_text_for_match(sp), un)
                if key[0] and key not in unit_price_ref:
                    unit_price_ref[key] = (pr, fname, sname, f"{get_column_letter(price_c)}{r}")

    def _parse_qto_workbook(
        self,
        fname: str,
        fpath: str,
        wb_f,
        wb_v,
        qto_items: List[QtoLineItem],
    ) -> None:
        sel = _select_primary_summary_sheets(wb_f, self.cfg)
        target_sheets = sel.get("summary") or sel.get("fallback") or wb_f.sheetnames
        for sname in target_sheets:
            if sname not in wb_f.sheetnames:
                continue
            ws_f = wb_f[sname]
            ws_v = wb_v[sname]
            if self.cfg.exclude_hidden_sheets and getattr(ws_f, "sheet_state", "visible") != "visible":
                continue
            if is_non_print_sheet(sname, self.cfg):
                continue
            hdr = _detect_qto_header(ws_v)
            if not hdr:
                continue

            hrows = get_hidden_rows(ws_f)
            bounds = parse_print_areas(ws_f) if self.cfg.restrict_to_print_area else []
            name_c = hdr["name_col"]
            spec_c = hdr["spec_col"]
            unit_c = hdr["unit_col"]
            qty_c = hdr["qty_col"]
            cur_trade = sname
            last_name = ""

            for r in range(hdr["data_start"], (ws_v.max_row or 0) + 1):
                if self.cfg.exclude_hidden_rows and r in hrows:
                    continue
                if bounds and not in_bounds(r, name_c, bounds):
                    continue
                raw_name = _clean_s(ws_v._cells.get((r, name_c)).value) if (r, name_c) in ws_v._cells else ""
                raw_spec = _clean_s(ws_v._cells.get((r, spec_c)).value) if (spec_c and (r, spec_c) in ws_v._cells) else ""
                raw_unit = _clean_s(ws_v._cells.get((r, unit_c)).value) if (unit_c and (r, unit_c) in ws_v._cells) else ""
                qty = _cell_num(ws_v, ws_f, wb_v, wb_f, r, qty_c)

                if raw_name and SUBTOTAL_ROW_RE.match(raw_name.replace(" ", "")):
                    continue
                if raw_name and not raw_unit and qty is None and not raw_spec:
                    if len(raw_name) <= 40:
                        cur_trade = _LEADING_NUM_RE.sub("", raw_name).strip() or cur_trade
                        last_name = ""
                    continue

                eff_name = raw_name or (last_name if raw_spec else "")
                if raw_name:
                    last_name = raw_name
                if not eff_name or qty is None or qty <= 1e-9:
                    continue

                qto_items.append(QtoLineItem(
                    file_name=fname,
                    file_path=fpath,
                    sheet=sname,
                    row=r,
                    trade=cur_trade,
                    item_name=eff_name,
                    spec=raw_spec,
                    unit_raw=raw_unit,
                    unit_norm=_norm_unit_boq(raw_unit),
                    qty=float(qty),
                    qty_loc=f"{get_column_letter(qty_c)}{r}",
                ))

    def _aggregate_qto_items(self, raw_items: List[QtoLineItem]) -> List[QtoLineItem]:
        """Sum duplicate (norm_name, norm_spec, unit_norm) QTO rows across files while preserving first cell ref."""
        grouped: Dict[Tuple[str, str, str], QtoLineItem] = {}
        order: List[Tuple[str, str, str]] = []
        for qi in raw_items:
            key = (_norm_text_for_match(qi.item_name), _norm_text_for_match(qi.spec), qi.unit_norm)
            if not key[0]:
                continue
            if key not in grouped:
                grouped[key] = QtoLineItem(**qi.__dict__)
                order.append(key)
            else:
                grouped[key].qty = round(grouped[key].qty + qi.qty, 4)
        return [grouped[k] for k in order]

    def _cross_match_and_audit(
        self,
        boq_items: List[BoqLineItem],
        qto_items: List[QtoLineItem],
        issues: List[AuditIssue],
    ) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
        comparisons: List[Dict[str, Any]] = []
        stats = {"ok": 0, "mismatch": 0, "unit_mismatch": 0, "boq_missing": 0, "unverified": 0, "overhead": 0}
        if not qto_items:
            for bi in boq_items:
                comparisons.append({
                    "trade": bi.trade,
                    "item_name": bi.display_name,
                    "boq_unit": bi.unit_raw,
                    "qto_unit": "-",
                    "qto_qty": None,
                    "boq_qty": round(bi.qty, 3) if bi.qty is not None else None,
                    "diff_qty": None,
                    "unit_price": round(bi.unit_price) if bi.unit_price else 0,
                    "boq_amount": round(bi.amount or 0),
                    "cost_impact_krw": 0,
                    "status": "산출서없음",
                    "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                    "qto_ref": "-",
                })
            return comparisons, stats

        # Build QTO lookup structures
        qto_used: Set[int] = set()
        qto_exact: Dict[Tuple[str, str], List[int]] = defaultdict(list)
        qto_comb: Dict[str, List[int]] = defaultdict(list)
        qto_meta: List[Tuple[Set[str], Dict[str, str]]] = []
        for idx, qi in enumerate(qto_items):
            nn = _norm_text_for_match(qi.item_name)
            ns = _norm_text_for_match(qi.spec)
            qto_exact[(nn, ns)].append(idx)
            qto_comb[nn + ns].append(idx)
            qto_meta.append((_tokenize_item(qi.item_name, qi.spec), _extract_hard_specs(qi.item_name, qi.spec)))

        for bi in boq_items:
            if bi.qty is None or bi.qty <= 1e-9:
                continue
            if _is_non_qto_overhead(bi.item_name, bi.unit_norm, bi.trade):
                stats["overhead"] += 1
                comparisons.append({
                    "trade": bi.trade,
                    "item_name": bi.display_name,
                    "boq_unit": bi.unit_raw,
                    "qto_unit": "-",
                    "qto_qty": None,
                    "boq_qty": round(bi.qty, 3),
                    "diff_qty": 0,
                    "unit_price": round(bi.unit_price or 0),
                    "boq_amount": round(bi.amount or 0),
                    "cost_impact_krw": 0,
                    "status": "비산출성(제외)",
                    "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                    "qto_ref": "일식·제경비",
                })
                continue

            b_nn = _norm_text_for_match(bi.item_name)
            b_ns = _norm_text_for_match(bi.spec)
            b_specs = _extract_hard_specs(bi.item_name, bi.spec)
            b_toks = _tokenize_item(bi.item_name, bi.spec)

            # Stage 1: Exact normalized (name, spec) or combined (name+spec)
            matched_idx: Optional[int] = None
            cands = qto_exact.get((b_nn, b_ns)) or qto_comb.get(b_nn + b_ns) or []
            if cands:
                # Prefer same unit & unused
                cands_sorted = sorted(
                    cands,
                    key=lambda ix: (ix in qto_used, qto_items[ix].unit_norm != bi.unit_norm),
                )
                matched_idx = cands_sorted[0]

            # Stage 2: Fuzzy token overlap with strict hard-spec guard
            if matched_idx is None and b_toks:
                best_sc = 0.0
                best_ix: Optional[int] = None
                for ix, qi in enumerate(qto_items):
                    if ix in qto_used:
                        continue
                    q_toks, q_specs = qto_meta[ix]
                    if not q_toks:
                        continue
                    # Never cross-match incompatible concrete/rebar/steel specs!
                    spec_conflict = False
                    for sk in ("conc", "rebar", "steel"):
                        if sk in b_specs and sk in q_specs and b_specs[sk] != q_specs[sk]:
                            spec_conflict = True
                            break
                    if spec_conflict:
                        continue
                    inter = len(b_toks & q_toks)
                    if inter == 0:
                        continue
                    jacc = inter / max(len(b_toks | q_toks), 1)
                    # Boost slightly when unit matches
                    sc = jacc + (0.08 if bi.unit_norm and bi.unit_norm == qi.unit_norm else 0.0)
                    if sc >= 0.62 and sc > best_sc:
                        best_sc = sc
                        best_ix = ix
                matched_idx = best_ix

            if matched_idx is None:
                stats["unverified"] += 1
                est_amt = round(bi.amount or 0.0)
                issues.append(AuditIssue(
                    issue_id=self._next_id(),
                    severity="검토필요", source="BOQ-QTO", category="내역근거미확인",
                    file_name=bi.file_name, file_path=bi.file_path,
                    sheet_or_drawing=bi.sheet, location=bi.qty_loc,
                    item_name=bi.display_name[:50],
                    current_value=f"{round(bi.qty,3)} {bi.unit_raw}",
                    expected_value="산출서 근거 확인",
                    diff_value=f"{est_amt:,}원" if est_amt else "",
                    unit=bi.unit_raw,
                    formula_or_expr=f"내역단가 {round(bi.unit_price or 0):,}원 · 금액 {est_amt:,}원",
                    detail=f"내역서 항목('{bi.display_name}', 수량 {round(bi.qty,3)} {bi.unit_raw}, 금액 {est_amt:,}원)에 대응하는 수량산출서 항목을 찾지 못했습니다.",
                    instruction="수량산출서 품명 표기 차이인지 또는 산출 근거 없는 과다 계상인지 확인하세요.",
                    rule_ref="내역서↔수량산출서 근거 대조",
                    meta={"cost_impact_krw": est_amt, "boq_unit_price": bi.unit_price or 0.0},
                ))
                comparisons.append({
                    "trade": bi.trade,
                    "item_name": bi.display_name,
                    "boq_unit": bi.unit_raw,
                    "qto_unit": "-",
                    "qto_qty": None,
                    "boq_qty": round(bi.qty, 3),
                    "diff_qty": None,
                    "unit_price": round(bi.unit_price or 0),
                    "boq_amount": est_amt,
                    "cost_impact_krw": est_amt,
                    "status": "근거미확인",
                    "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                    "qto_ref": "-",
                })
                continue

            qto_used.add(matched_idx)
            qi = qto_items[matched_idx]
            u_price = float(bi.unit_price or 0.0)
            shared_meta = {
                "boq_unit_price": u_price,
                "qto_file_name": qi.file_name,
                "qto_file_path": qi.file_path,
                "qto_sheet": qi.sheet,
                "qto_location": qi.qty_loc,
            }

            # Check 3: Unit mismatch & 1,000x scale error
            if bi.unit_norm and qi.unit_norm and bi.unit_norm != qi.unit_norm:
                scale = _UNIT_SCALE_PAIRS.get((qi.unit_norm, bi.unit_norm))
                converted_qto = (qi.qty * scale) if scale else None
                if converted_qto is not None and abs(bi.qty - converted_qto) <= max(0.01, abs(converted_qto) * 0.01):
                    # Units differ, but value WAS properly converted -> clean match!
                    stats["ok"] += 1
                    comparisons.append({
                        "trade": bi.trade,
                        "item_name": bi.display_name,
                        "boq_unit": bi.unit_raw,
                        "qto_unit": qi.unit_raw,
                        "qto_qty": round(qi.qty, 3),
                        "boq_qty": round(bi.qty, 3),
                        "diff_qty": 0.0,
                        "unit_price": round(u_price),
                        "boq_amount": round(bi.amount or 0),
                        "cost_impact_krw": 0,
                        "status": "일치(단위환산)",
                        "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                        "qto_ref": f"{qi.file_name} | {qi.sheet}!{qi.qty_loc}",
                    })
                    continue

                stats["unit_mismatch"] += 1
                est_imp = round((bi.qty - converted_qto) * u_price) if (converted_qto is not None and u_price > 0) else round(bi.amount or 0)
                hint = (
                    f"단위 환산({qi.unit_raw}→{bi.unit_raw}) 시 적정 수량은 {round(converted_qto,3)} {bi.unit_raw}이나 내역서에 {round(bi.qty,3)} {bi.unit_raw}로 기입됨"
                    if converted_qto is not None
                    else f"수량산출서 단위({qi.unit_raw})와 내역서 단위({bi.unit_raw})가 상이함"
                )
                issues.append(AuditIssue(
                    issue_id=self._next_id(),
                    severity="확정오류", source="BOQ-QTO", category="내역↔수량단위불일치",
                    file_name=bi.file_name, file_path=bi.file_path,
                    sheet_or_drawing=bi.sheet, location=bi.qty_loc,
                    item_name=bi.display_name[:50],
                    current_value=f"{round(bi.qty,3)} {bi.unit_raw}",
                    expected_value=f"{round(converted_qto,3)} {bi.unit_raw}" if converted_qto is not None else f"{round(qi.qty,3)} {qi.unit_raw}",
                    diff_value=f"{est_imp:+,}원" if est_imp else "",
                    unit=bi.unit_raw,
                    formula_or_expr=f"산출서({qi.sheet}!{qi.qty_loc}): {round(qi.qty,3)} {qi.unit_raw} vs 내역서: {round(bi.qty,3)} {bi.unit_raw}",
                    detail=f"{hint}. (예상 금액 영향: {est_imp:+,}원)",
                    instruction=f"내역서({bi.sheet}!{bi.qty_loc})의 단위 및 환산 수량을 수량산출서({qi.file_name} {qi.sheet}!{qi.qty_loc}) 기준으로 정정할 것.",
                    rule_ref="내역서↔수량산출서 단위 정합성",
                    meta={**shared_meta, "cost_impact_krw": est_imp},
                ))
                comparisons.append({
                    "trade": bi.trade,
                    "item_name": bi.display_name,
                    "boq_unit": bi.unit_raw,
                    "qto_unit": qi.unit_raw,
                    "qto_qty": round(qi.qty, 3),
                    "boq_qty": round(bi.qty, 3),
                    "diff_qty": round(bi.qty - (converted_qto if converted_qto is not None else qi.qty), 3),
                    "unit_price": round(u_price),
                    "boq_amount": round(bi.amount or 0),
                    "cost_impact_krw": est_imp,
                    "status": "단위불일치",
                    "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                    "qto_ref": f"{qi.file_name} | {qi.sheet}!{qi.qty_loc}",
                })
                continue

            # Check 4: Quantity mismatch & KRW cost impact
            diff_q = round(bi.qty - qi.qty, 3)
            tol = max(0.01, abs(qi.qty) * 0.005)
            if abs(diff_q) > tol:
                stats["mismatch"] += 1
                cost_imp = round(diff_q * u_price)
                issues.append(AuditIssue(
                    issue_id=self._next_id(),
                    severity="확정오류", source="BOQ-QTO", category="내역↔수량불일치",
                    file_name=bi.file_name, file_path=bi.file_path,
                    sheet_or_drawing=bi.sheet, location=bi.qty_loc,
                    item_name=bi.display_name[:50],
                    current_value=round(bi.qty, 3),
                    expected_value=round(qi.qty, 3),
                    diff_value=diff_q,
                    unit=bi.unit_raw or qi.unit_raw,
                    formula_or_expr=f"차이 {diff_q:+.3f} {bi.unit_raw} × 단가 {round(u_price):,}원 = {cost_imp:+,}원",
                    detail=(
                        f"내역서 수량({round(bi.qty,3)} {bi.unit_raw}) ≠ 수량산출서({qi.file_name} {qi.sheet}!{qi.qty_loc}, {round(qi.qty,3)} {qi.unit_raw}). "
                        f"수량 차이 {diff_q:+.3f} {bi.unit_raw}, 예상 공사비 영향 {cost_imp:+,}원."
                    ),
                    instruction=f"내역서 {bi.sheet}!{bi.qty_loc} 수량을 수량산출서 기준({round(qi.qty,3)} {bi.unit_raw})으로 정정할 것. (공사비 영향 {cost_imp:+,}원)",
                    rule_ref="내역서↔수량산출서 물량 일치",
                    meta={**shared_meta, "cost_impact_krw": cost_imp},
                ))
                comparisons.append({
                    "trade": bi.trade,
                    "item_name": bi.display_name,
                    "boq_unit": bi.unit_raw,
                    "qto_unit": qi.unit_raw,
                    "qto_qty": round(qi.qty, 3),
                    "boq_qty": round(bi.qty, 3),
                    "diff_qty": diff_q,
                    "unit_price": round(u_price),
                    "boq_amount": round(bi.amount or 0),
                    "cost_impact_krw": cost_imp,
                    "status": "수량불일치",
                    "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                    "qto_ref": f"{qi.file_name} | {qi.sheet}!{qi.qty_loc}",
                })
            else:
                stats["ok"] += 1
                comparisons.append({
                    "trade": bi.trade,
                    "item_name": bi.display_name,
                    "boq_unit": bi.unit_raw,
                    "qto_unit": qi.unit_raw,
                    "qto_qty": round(qi.qty, 3),
                    "boq_qty": round(bi.qty, 3),
                    "diff_qty": 0.0,
                    "unit_price": round(u_price),
                    "boq_amount": round(bi.amount or 0),
                    "cost_impact_krw": 0,
                    "status": "일치",
                    "boq_ref": f"{bi.file_name} | {bi.sheet}!{bi.qty_loc}",
                    "qto_ref": f"{qi.file_name} | {qi.sheet}!{qi.qty_loc}",
                })

        # Check 5A: QTO items completely omitted from BOQ
        for ix, qi in enumerate(qto_items):
            if ix in qto_used:
                continue
            stats["boq_missing"] += 1
            is_major = bool(MAJOR_MAT_RE.search(qi.display_name))
            issues.append(AuditIssue(
                issue_id=self._next_id(),
                severity="확정오류" if is_major else "검토필요",
                source="BOQ-QTO", category="수량→내역누락",
                file_name=qi.file_name, file_path=qi.file_path,
                sheet_or_drawing=qi.sheet, location=qi.qty_loc,
                item_name=qi.display_name[:50],
                current_value="내역서 누락",
                expected_value=f"{round(qi.qty,3)} {qi.unit_raw}",
                diff_value=round(-qi.qty, 3),
                unit=qi.unit_raw,
                formula_or_expr=f"산출서({qi.sheet}!{qi.qty_loc}): {round(qi.qty,3)} {qi.unit_raw}",
                detail=f"수량산출서({qi.file_name} {qi.sheet}!{qi.qty_loc})에 '{qi.display_name}' 수량 {round(qi.qty,3)} {qi.unit_raw}이 산출되어 있으나 내역서에서 대응 항목을 찾지 못했습니다.",
                instruction=f"내역서에 '{qi.display_name}' ({round(qi.qty,3)} {qi.unit_raw}) 항목이 누락되었는지 확인하고 반영할 것.",
                rule_ref="수량산출서→내역서 이기 누락 검증",
                meta={"cost_impact_krw": 0, "qto_file_name": qi.file_name, "qto_file_path": qi.file_path, "qto_sheet": qi.sheet, "qto_location": qi.qty_loc},
            ))
            comparisons.append({
                "trade": qi.trade,
                "item_name": qi.display_name,
                "boq_unit": "-",
                "qto_unit": qi.unit_raw,
                "qto_qty": round(qi.qty, 3),
                "boq_qty": None,
                "diff_qty": round(-qi.qty, 3),
                "unit_price": 0,
                "boq_amount": 0,
                "cost_impact_krw": 0,
                "status": "내역누락",
                "boq_ref": "-",
                "qto_ref": f"{qi.file_name} | {qi.sheet}!{qi.qty_loc}",
            })

        return comparisons, stats

    def _audit_unit_price_consistency(
        self,
        boq_items: List[BoqLineItem],
        unit_price_ref: Dict[Tuple[str, str, str], Tuple[float, str, str, str]],
        issues: List[AuditIssue],
    ) -> List[Dict[str, Any]]:
        price_conflicts: List[Dict[str, Any]] = []
        by_key: Dict[Tuple[str, str, str], List[BoqLineItem]] = defaultdict(list)

        for bi in boq_items:
            if not bi.unit_price or bi.unit_price <= 0:
                continue
            if _is_non_qto_overhead(bi.item_name, bi.unit_norm, bi.trade):
                continue
            key = (_norm_text_for_match(bi.item_name), _norm_text_for_match(bi.spec), bi.unit_norm)
            if key[0]:
                by_key[key].append(bi)

            # Check 6B: Compare against 일위대가/단가산출서 reference sheet
            ref = unit_price_ref.get(key)
            if ref is not None:
                ref_p, ref_fn, ref_sh, ref_loc = ref
                if abs(bi.unit_price - ref_p) > max(10.0, ref_p * 0.005):
                    diff_u = bi.unit_price - ref_p
                    imp = round(diff_u * float(bi.qty or 0.0))
                    issues.append(AuditIssue(
                        issue_id=self._next_id(),
                        severity="확정오류", source="BOQ", category="일위대가단가불일치",
                        file_name=bi.file_name, file_path=bi.file_path,
                        sheet_or_drawing=bi.sheet, location=bi.price_loc,
                        item_name=bi.display_name[:50],
                        current_value=f"{round(bi.unit_price):,}원",
                        expected_value=f"{round(ref_p):,}원",
                        diff_value=f"{imp:+,}원" if imp else f"{round(diff_u):+,}원",
                        unit="원",
                        formula_or_expr=f"일위대가({ref_sh}!{ref_loc}): {round(ref_p):,}원 vs 내역서: {round(bi.unit_price):,}원",
                        detail=f"내역서 적용 단가({round(bi.unit_price):,}원)가 일위대가/단가표({ref_fn} {ref_sh}!{ref_loc}, {round(ref_p):,}원)와 불일치. (공사비 영향 {imp:+,}원)",
                        instruction=f"{bi.sheet}!{bi.price_loc} 단가를 일위대가 산출 단가({round(ref_p):,}원)로 일치시킬 것.",
                        rule_ref="내역서↔일위대가 단가 정합성",
                        meta={"cost_impact_krw": imp, "boq_unit_price": bi.unit_price},
                    ))

        # Check 6A: Same item + spec + unit priced differently across BOQ rows
        for key, items in by_key.items():
            if len(items) < 2:
                continue
            prices = [float(x.unit_price or 0.0) for x in items]
            min_p, max_p = min(prices), max(prices)
            if max_p - min_p <= max(10.0, min_p * 0.01):
                continue
            hi_item = max(items, key=lambda x: float(x.unit_price or 0.0))
            lo_item = min(items, key=lambda x: float(x.unit_price or 0.0))
            pot_imp = round((max_p - min_p) * float(hi_item.qty or 0.0))
            price_conflicts.append({
                "item_name": hi_item.display_name,
                "unit": hi_item.unit_raw,
                "min_price": round(min_p),
                "max_price": round(max_p),
                "diff_price": round(max_p - min_p),
                "min_ref": f"{lo_item.sheet}!{lo_item.price_loc}",
                "max_ref": f"{hi_item.sheet}!{hi_item.price_loc}",
                "count": len(items),
            })
            issues.append(AuditIssue(
                issue_id=self._next_id(),
                severity="검토필요", source="BOQ", category="동일품목단가불일치",
                file_name=hi_item.file_name, file_path=hi_item.file_path,
                sheet_or_drawing=hi_item.sheet, location=hi_item.price_loc,
                item_name=hi_item.display_name[:50],
                current_value=f"{round(max_p):,}원",
                expected_value=f"{round(min_p):,}원 ({lo_item.sheet}!{lo_item.price_loc})",
                diff_value=f"{pot_imp:+,}원" if pot_imp else f"{round(max_p - min_p):+,}원",
                unit="원",
                formula_or_expr=f"최저 {round(min_p):,}원 ({lo_item.sheet}!{lo_item.price_loc}) ~ 최고 {round(max_p):,}원 ({hi_item.sheet}!{hi_item.price_loc})",
                detail=f"동일 품목·규격('{hi_item.display_name}', {hi_item.unit_raw})에 서로 다른 단가({round(min_p):,}원 vs {round(max_p):,}원)가 {len(items)}곳에 이원 적용됨.",
                instruction="시공 조건 차이에 따른 별도 단가인지 확인하고 동일 조건이면 단가를 통일할 것.",
                rule_ref="내역서 동일 품목 단가 일관성",
                meta={"cost_impact_krw": pot_imp, "boq_unit_price": max_p},
            ))

        return price_conflicts
