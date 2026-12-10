import ast
import json
import math
import operator
import os
import re
import urllib.parse
from collections import defaultdict
from typing import Any, Dict, List, Optional, Set, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

from .models import AuditIssue, ScopeConfig

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

SUM_RANGE_RE = re.compile(r"\bSUM\(\s*\$?([A-Z]+)\$?(\d+)\s*:\s*\$?([A-Z]+)\$?(\d+)\s*\)", re.IGNORECASE)
EXT_REF_RE = re.compile(r"'?(?:[^'\[]*)\[(\d+)\]([^'!]+)'?!\$?([A-Z]+)\$?(\d+)")
EXT_PATH_REF_RE = re.compile(r"'[^'\[]*\[([^\]]+\.xlsx?m?)\]([^'!]+)'!\$?([A-Z]+)\$?(\d+)", re.IGNORECASE)
SAME_WB_REF_RE = re.compile(r"(?:'([^']+)'|(?<![A-Za-z0-9가-힣_\]])([A-Za-z0-9가-힣_#\.]+))!\$?([A-Z]+)\$?(\d+)")
ROUND_CALL_RE = re.compile(r"\bROUND(?:UP|DOWN)?\s*\(", re.IGNORECASE)
MID_ROUND_RE = re.compile(r"ROUND\s*\(([^,]+),\s*(\d+)\s*\)\s*([\*\/])\s*(.+)", re.IGNORECASE)
CONC_SPEC_RE = re.compile(r"(?<!\d)(20|25|40)\s*-\s*(18|21|24|27|30|35|40|45|50)\s*-\s*(8|12|15|18|21)(?!\d)")
SINGLE_CELL_REF_RE = re.compile(r"^=\s*\$?([A-Z]{1,3})\$?(\d+)\s*$")
CELL_REF_ALL_RE = re.compile(r"(?<![A-Za-z0-9_!])\$?([A-Za-z]{1,3})\$?(\d+)\b")


def _has_round_zero(formula: str) -> bool:
    """Return True iff formula contains a ROUND/ROUNDUP/ROUNDDOWN call whose 2nd top-level argument is 0."""
    if not formula:
        return False
    for m in ROUND_CALL_RE.finditer(formula):
        start = m.end()
        depth = 1
        last_comma = -1
        end_pos = -1
        for i in range(start, len(formula)):
            ch = formula[i]
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    end_pos = i
                    break
            elif ch == "," and depth == 1:
                last_comma = i
        if end_pos != -1 and last_comma != -1:
            arg2 = formula[last_comma + 1 : end_pos].strip()
            if arg2 == "0":
                return True
    return False
SECTION_MARKER_RE = re.compile(r"^\s*[■□◆◎▶]")
STRATA_RE = re.compile(r"(토\s*사|풍\s*화\s*토|풍\s*화\s*암|연\s*암|경\s*암)")
STRUCT_TAG_RE = re.compile(r"(#\d+|수직구\s*#?\d+|환기구\s*#?\d+|출입구\s*#?\d+|분기구\s*#?\d+|교대\s*A\d+|교각\s*P\d+|\bA\d+\b|\bP\d+\b)")

_SAFE_BINOPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
    ast.Pow: operator.pow,
}
_SAFE_UNARYOPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}


def _safe_eval_math(expr: str) -> Optional[float]:
    """Safely evaluate a pure arithmetic expression using Python AST (no eval)."""
    try:
        node = ast.parse(expr, mode="eval").body
    except Exception:
        return None

    def _eval(n) -> float:
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return float(n.value)
        if isinstance(n, ast.BinOp) and type(n.op) in _SAFE_BINOPS:
            lv = _eval(n.left)
            rv = _eval(n.right)
            if isinstance(n.op, ast.Pow) and abs(rv) > 10:
                raise ValueError("exponent too large")
            if isinstance(n.op, ast.Div) and abs(rv) < 1e-12:
                raise ZeroDivisionError()
            return _SAFE_BINOPS[type(n.op)](lv, rv)
        if isinstance(n, ast.UnaryOp) and type(n.op) in _SAFE_UNARYOPS:
            return _SAFE_UNARYOPS[type(n.op)](_eval(n.operand))
        raise ValueError("unsupported node")

    try:
        res = _eval(node)
        if math.isfinite(res):
            return res
    except Exception:
        return None
    return None


def _tokenize_visual_expr(cell_vals: List[Tuple[int, Any]]) -> Tuple[Optional[str], int]:
    """
    Reconstruct a pure arithmetic expression from tokenized cells to the left of '='.
    Supports π/PI, ×/÷, brackets, and superscripts ²/³.
    Returns (python_expr, operand_count) or (None, 0) if ambiguous/non-arithmetic.
    """
    if not cell_vals:
        return None, 0

    # Walk from right to left collecting contiguous math tokens; stop at label text or prior '='
    tokens: List[str] = []
    num_count = 0
    for _, v in reversed(cell_vals):
        if v is None:
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            tokens.append(f"{float(v):.10g}")
            num_count += 1
            continue
        if not isinstance(v, str):
            break
        s = v.strip()
        if not s:
            continue
        if s in ("=", "=="):
            break
        # Normalize superscripts and symbols
        s_norm = (
            s.replace("×", "*")
            .replace("÷", "/")
            .replace("−", "-")
            .replace("–", "-")
            .replace("＋", "+")
            .replace("［", "(")
            .replace("］", ")")
            .replace("[", "(")
            .replace("]", ")")
            .replace("{", "(")
            .replace("}", ")")
            .replace("²", "**2")
            .replace("³", "**3")
            .replace("^", "**")
            .replace(" ", "")
        )
        # Insert explicit multiplication for '2π', 'π2', '0.5x1.2' and strip thousands commas
        s_norm = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", s_norm)
        s_norm = re.sub(r"(?<=\d|\))([πΠ])", r"*\1", s_norm)
        s_norm = re.sub(r"([πΠ])(?=\d|\()", r"\1*", s_norm)
        s_norm = s_norm.replace("π", str(math.pi)).replace("Π", str(math.pi))
        s_norm = re.sub(r"(?<=\d|\))[xX](?=\d|\()", "*", s_norm)
        # Handle standalone superscripts or combined superscript+operator like '²/' or '²×'
        if s_norm in ("**2", "**3"):
            tokens.append(s_norm)
            continue
        if re.fullmatch(r"\*\*[23][\+\-\*/\(\)]+", s_norm):
            tokens.append(s_norm)
            continue
        # Single 'x' or 'X' as multiplication operator
        if s_norm in ("x", "X"):
            s_norm = "*"
        elif s_norm.upper() == "PI":
            s_norm = str(math.pi)
            num_count += 1
        elif re.fullmatch(r"[0-9\.,]+(?:\*\*[23])?", s_norm):
            s_norm = s_norm.replace(",", "")
            num_count += 1
        elif re.fullmatch(r"[\+\-\*/\(\)]+", s_norm):
            pass
        elif re.fullmatch(r"[0-9\.\+\-\*/\(\)\*]+", s_norm):
            # Inline sub-expression like '(11+2+1.3)' or '0.5*1.2'
            num_count += len(re.findall(r"\d+(?:\.\d+)?", s_norm))
        elif s_norm == str(math.pi):
            num_count += 1
        else:
            # Hit Korean label or unit text -> stop collecting leftward
            break
        tokens.append(s_norm)

    if num_count < 2 or not tokens:
        return None, 0

    tokens.reverse()
    # Join tokens, inserting '*' between adjacent number/closing-paren and opening-paren/pi if needed
    out: List[str] = []
    for tok in tokens:
        if out:
            prev = out[-1]
            prev_is_val = prev.endswith(")") or bool(re.search(r"\d$", prev))
            cur_is_val = tok.startswith("(") or bool(re.match(r"^\d", tok))
            if prev_is_val and cur_is_val:
                # Ambiguous adjacent numbers without operator -> abort to avoid false positives
                if not (prev.endswith(")") or tok.startswith("(")):
                    return None, 0
                out.append("*")
        out.append(tok)

    expr = "".join(out)
    # Strip leading stray ':' or operators that don't make sense
    if expr.startswith(("*", "/")):
        return None, 0
    return expr, num_count


def _group_cell_coords(coords: List[Tuple[int, int]]) -> str:
    """Compact list of (row, col) coordinates into readable Excel range summary like 'Q4:R12 (18셀)'."""
    if not coords:
        return ""
    if len(coords) == 1:
        r, c = coords[0]
        return f"{get_column_letter(c)}{r}"
    rows = [r for r, _ in coords]
    cols = [c for _, c in coords]
    r_min, r_max = min(rows), max(rows)
    c_min, c_max = min(cols), max(cols)
    bbox_area = (r_max - r_min + 1) * (c_max - c_min + 1)
    if bbox_area <= len(coords) * 2 + 2:
        return f"{get_column_letter(c_min)}{r_min}:{get_column_letter(c_max)}{r_max} ({len(coords)}셀)"
    sample = ", ".join(f"{get_column_letter(c)}{r}" for r, c in sorted(coords)[:4])
    return f"{sample} 외 {len(coords) - 4}셀" if len(coords) > 4 else sample
GRADE_PATTERNS = [
    ("매우복잡", re.compile(r"매우\s*복잡")),
    ("복잡", re.compile(r"(?<!매우)(?<!매우\s)복잡")),
    ("보통", re.compile(r"보\s*통")),
    ("간단", re.compile(r"간\s*단")),
]
DEPTH_PATTERNS = [
    ("0~5m", re.compile(r"(?<![\d\.])0\s*m?\s*[~∼\-]\s*5\s*m", re.I)),
    ("5~10m", re.compile(r"(?<![\d\.])5\s*m?\s*[~∼\-]\s*10\s*m", re.I)),
    ("8m~10m", re.compile(r"(?<![\d\.])8\s*m?\s*[~∼\-]\s*10\s*m", re.I)),
    ("10m이상", re.compile(r"(?<![\d\.])10\s*m?\s*이\s*상", re.I)),
    ("10~15m", re.compile(r"(?<![\d\.])10\s*m?\s*[~∼\-]\s*15\s*m", re.I)),
    ("15~20m", re.compile(r"(?<![\d\.])15\s*m?\s*[~∼\-]\s*20\s*m", re.I)),
    ("20~25m", re.compile(r"(?<![\d\.])20\s*m?\s*[~∼\-]\s*25\s*m", re.I)),
    ("20m이상", re.compile(r"(?<![\d\.])20\s*m?\s*이\s*상", re.I)),
]


def load_common_rules() -> Dict[str, Any]:
    rule_path = os.path.join(os.path.dirname(__file__), "rules", "common_ks.json")
    with open(rule_path, "r", encoding="utf-8") as fp:
        return json.load(fp)


def get_hidden_rows(ws) -> Set[int]:
    return {r for r, dim in ws.row_dimensions.items() if dim.hidden}


def get_hidden_cols(ws) -> Set[int]:
    hidden: Set[int] = set()
    for key, dim in ws.column_dimensions.items():
        if dim.hidden:
            if dim.min is not None and dim.max is not None:
                for c in range(dim.min, dim.max + 1):
                    hidden.add(c)
            else:
                try:
                    hidden.add(column_index_from_string(key))
                except Exception:
                    pass
    return hidden


def _split_print_area_parts(raw: str) -> List[str]:
    """Split comma-separated Print_Area ranges without breaking single-quoted sheet names containing commas."""
    parts: List[str] = []
    cur: List[str] = []
    in_quote = False
    i = 0
    while i < len(raw):
        ch = raw[i]
        if ch == "'":
            if in_quote and i + 1 < len(raw) and raw[i + 1] == "'":
                cur.append("''")
                i += 2
                continue
            in_quote = not in_quote
            cur.append(ch)
        elif ch == "," and not in_quote:
            tok = "".join(cur).strip()
            if tok:
                parts.append(tok)
            cur = []
        else:
            cur.append(ch)
        i += 1
    tok = "".join(cur).strip()
    if tok:
        parts.append(tok)
    return parts


def parse_print_areas(ws) -> List[Tuple[int, int, int, int]]:
    pa = ws.print_area
    if not pa:
        return []
    raw_list = pa if isinstance(pa, list) else [pa]
    bounds: List[Tuple[int, int, int, int]] = []
    for item in raw_list:
        for part in _split_print_area_parts(str(item)):
            if "!" in part:
                part = part.rsplit("!", 1)[-1]
            part = part.replace("$", "").strip()
            if not part:
                continue
            try:
                c1, r1, c2, r2 = range_boundaries(part)
                bounds.append((c1 or 1, r1 or 1, c2 or 16384, r2 or 1048576))
            except Exception:
                pass
    return bounds


_EVAL_CELL_REF_RE = re.compile(
    r"(?:'((?:[^']|'')+)'!|([A-Za-z0-9가-힣_\-\.\(\)]+)!)?\$?([A-Z]{1,3})\$?(\d{1,7})(?!\s*\()"
)
_EVAL_FUNC_RANGE_RE = re.compile(
    r"\b(SUM|AVERAGE)\s*\(\s*([^()]+?)\s*\)",
    re.IGNORECASE,
)
_EVAL_ROUND_RE = re.compile(
    r"\b(ROUND|ROUNDUP|ROUNDDOWN|INT)\s*\(\s*([^()]+?)\s*\)",
    re.IGNORECASE,
)


def _cell_num_val(ws_v, ws_f, wb_v, wb_f, r: int, c: int, depth: int) -> Optional[float]:
    cell_v = ws_v._cells.get((r, c)) if ws_v is not None else None
    v = cell_v.value if cell_v is not None else None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if v is None and ws_f is not None and depth < 4:
        cell_f = ws_f._cells.get((r, c))
        fv = cell_f.value if cell_f is not None else None
        if isinstance(fv, str) and fv.startswith("="):
            return eval_simple_excel_formula(fv, ws_v, ws_f=ws_f, wb_v=wb_v, wb_f=wb_f, depth=depth + 1)
    if v is None or v == "":
        return 0.0
    return None


def eval_simple_excel_formula(
    formula: str,
    ws_v,
    ws_f=None,
    wb_v=None,
    wb_f=None,
    depth: int = 0,
) -> Optional[float]:
    """
    Safe AST-based local evaluator for uncached Excel formulas (SUM, AVERAGE, ROUND/ROUNDUP/ROUNDDOWN/INT,
    cell references, and arithmetic + - * /). Never uses Python eval(); bounded depth prevents cycles.
    """
    if depth > 4 or not isinstance(formula, str):
        return None
    expr = formula.strip()
    if not expr.startswith("="):
        return None
    expr = expr[1:].strip()
    if not expr or "[" in expr or "]" in expr or '"' in expr:
        return None

    def _resolve_sheet(sname: Optional[str]):
        if not sname:
            return ws_v, ws_f
        clean = sname.replace("''", "'")
        tv = wb_v[clean] if (wb_v is not None and clean in wb_v.sheetnames) else None
        tf = wb_f[clean] if (wb_f is not None and clean in wb_f.sheetnames) else None
        return tv, tf

    def _eval_range_vals(arg_s: str) -> Optional[List[float]]:
        vals: List[float] = []
        for token in _split_print_area_parts(arg_s):
            token = token.strip()
            if not token:
                continue
            if ":" in token:
                sh_name = None
                rng_part = token
                if "!" in token:
                    sh_raw, rng_part = token.rsplit("!", 1)
                    sh_name = sh_raw.strip().strip("'")
                tv, tf = _resolve_sheet(sh_name)
                if tv is None:
                    return None
                try:
                    c1, r1, c2, r2 = range_boundaries(rng_part.replace("$", "").strip())
                except Exception:
                    return None
                if (r2 - r1 + 1) * (c2 - c1 + 1) > 5000:
                    return None
                for rr in range(r1, r2 + 1):
                    for cc in range(c1, c2 + 1):
                        nv = _cell_num_val(tv, tf, wb_v, wb_f, rr, cc, depth)
                        if nv is not None:
                            vals.append(nv)
            else:
                ev = eval_simple_excel_formula("=" + token, ws_v, ws_f=ws_f, wb_v=wb_v, wb_f=wb_f, depth=depth + 1)
                if ev is None:
                    return None
                vals.append(ev)
        return vals

    # 1) Reduce SUM(...) / AVERAGE(...)
    for _ in range(6):
        m = _EVAL_FUNC_RANGE_RE.search(expr)
        if not m:
            break
        fn = m.group(1).upper()
        nums = _eval_range_vals(m.group(2))
        if nums is None:
            return None
        val = sum(nums) if fn == "SUM" else (sum(nums) / len(nums) if nums else 0.0)
        expr = expr[:m.start()] + f"({val:.12g})" + expr[m.end():]

    # 2) Reduce ROUND / ROUNDUP / ROUNDDOWN / INT
    for _ in range(6):
        m = _EVAL_ROUND_RE.search(expr)
        if not m:
            break
        fn = m.group(1).upper()
        args = _split_print_area_parts(m.group(2))
        if fn == "INT":
            if len(args) != 1:
                return None
            v0 = eval_simple_excel_formula("=" + args[0], ws_v, ws_f=ws_f, wb_v=wb_v, wb_f=wb_f, depth=depth + 1)
            if v0 is None:
                return None
            res = float(math.floor(v0))
        else:
            if len(args) != 2:
                return None
            v0 = eval_simple_excel_formula("=" + args[0], ws_v, ws_f=ws_f, wb_v=wb_v, wb_f=wb_f, depth=depth + 1)
            v1 = eval_simple_excel_formula("=" + args[1], ws_v, ws_f=ws_f, wb_v=wb_v, wb_f=wb_f, depth=depth + 1)
            if v0 is None or v1 is None:
                return None
            nd = int(round(v1))
            factor = 10.0 ** nd
            if fn == "ROUND":
                res = math.floor(v0 * factor + 0.5) / factor if v0 >= 0 else -math.floor(-v0 * factor + 0.5) / factor
            elif fn == "ROUNDUP":
                res = math.ceil(v0 * factor - 1e-12) / factor if v0 >= 0 else -math.ceil(-v0 * factor - 1e-12) / factor
            else:
                res = math.floor(v0 * factor + 1e-12) / factor if v0 >= 0 else -math.floor(-v0 * factor + 1e-12) / factor
        expr = expr[:m.start()] + f"({res:.12g})" + expr[m.end():]

    # 3) Substitute remaining single cell references
    failed = False

    def _repl_cell(m: re.Match) -> str:
        nonlocal failed
        sh = m.group(1) or m.group(2)
        col_l = m.group(3)
        row_n = int(m.group(4))
        tv, tf = _resolve_sheet(sh)
        if tv is None:
            failed = True
            return "0"
        nv = _cell_num_val(tv, tf, wb_v, wb_f, row_n, column_index_from_string(col_l), depth)
        if nv is None:
            failed = True
            return "0"
        return f"({nv:.12g})"

    expr_sub = _EVAL_CELL_REF_RE.sub(_repl_cell, expr)
    if failed:
        return None
    expr_sub = expr_sub.replace("^", "**")
    if re.search(r"[A-Za-z가-힣_]", expr_sub):
        return None
    return _safe_eval_math(expr_sub)


def in_bounds(r: int, c: int, bounds: List[Tuple[int, int, int, int]]) -> bool:
    if not bounds:
        return True
    return any(min_r <= r <= max_r and min_c <= c <= max_c for min_c, min_r, max_c, max_r in bounds)


def is_non_print_sheet(sname: str, cfg: ScopeConfig) -> bool:
    if not cfg.exclude_non_print_sheets:
        return False
    low = sname.strip().lower()
    return any(kw.lower() in low for kw in cfg.non_print_sheet_keywords)


def _extract_concrete_spec(text: str) -> Optional[Tuple[str, str, str]]:
    m = CONC_SPEC_RE.search(text or "")
    if m:
        return (m.group(1), m.group(2), m.group(3))
    return None


def _extract_grade(text: str) -> Optional[str]:
    for label, pat in GRADE_PATTERNS:
        if pat.search(text or ""):
            return label
    return None


def _extract_depth_band(text: str) -> Optional[str]:
    for label, pat in DEPTH_PATTERNS:
        if pat.search(text or ""):
            return label
    return None


def _get_row_label_text(ws_v, r: int, max_col: int = 8, hcols: Optional[Set[int]] = None) -> str:
    parts = []
    for c in range(1, min(max_col + 1, (ws_v.max_column or 1) + 1)):
        if hcols and c in hcols:
            continue
        v = ws_v._cells.get((r, c))
        val = v.value if v else None
        if isinstance(val, str) and val.strip():
            parts.append(val.strip().replace("\n", " "))
    return " | ".join(parts)


def _get_row_unit(ws_v, r: int, col_c: int, max_col: int = 12, hcols: Optional[Set[int]] = None) -> str:
    """Look for a unit string in nearby columns of the same row (e.g., EA, ton, tonf, m3, m2)."""
    unit_candidates = (
        "tonf", "ton", "톤", "ea", "개소", "본", "조", "공", "회", "식", "포대", "대", "매",
        "㎥", "㎡", "m³", "m²", "m3", "m2", "m", "kgf", "kg", "t",
    )
    # Search columns 1..col_c+2, prioritizing col_c-1, col_c+1, and col 3..5
    check_cols = [col_c + 1, col_c - 1, 3, 4, 2, 5] + list(range(1, min(max_col + 1, 15)))
    seen = set()
    for c in check_cols:
        if c < 1 or c in seen or (hcols and c in hcols):
            continue
        seen.add(c)
        cell = ws_v._cells.get((r, c))
        val = cell.value if cell else None
        if isinstance(val, str):
            s = val.strip().replace(" ", "")
            if s.lower() in unit_candidates:
                # Avoid mistaking thickness variable 't' (e.g. '| t | = | 0.4 |') for weight unit 'ton'
                if s.lower() == "t":
                    nxt = ws_v._cells.get((r, c + 1))
                    if nxt and isinstance(nxt.value, str) and nxt.value.strip() in ("=", ":"):
                        continue
                return s
    return ""


def _find_nearest_upward(ws_v, r: int, extractor, lookback: int = 6, max_col: int = 8):
    """Search row r upward one row at a time; return the first non-None match from the closest row."""
    for rr in range(r, max(0, r - lookback - 1), -1):
        txt = _get_row_label_text(ws_v, rr, max_col=max_col)
        if not txt:
            continue
        res = extractor(txt)
        if res is not None:
            return res
    return None


class ExcelAuditor:
    """Universal, zero-hardcoding Excel QTO auditor supporting multi-tier workbook graphs."""

    def __init__(self, cfg: ScopeConfig):
        self.cfg = cfg
        self.common_rules = load_common_rules()
        self._issue_seq = 0

    def _next_id(self) -> str:
        self._issue_seq += 1
        return f"EX-{self._issue_seq:04d}"

    def audit_workbooks(
        self,
        workbooks_f: Dict[str, Any],
        workbooks_v: Dict[str, Any],
        path_map: Dict[str, str],
        progress_cb: Optional[Any] = None,
    ) -> Tuple[List[AuditIssue], Dict[str, Any], Dict[str, Any]]:
        """
        Audit all loaded workbooks together (preserving cross-file & multi-tier links).
        Returns (issues, stats, extracted_summary_data_for_cad_and_cross_checks).
        """
        issues: List[AuditIssue] = []
        stats = defaultdict(int)
        extracted_meta: Dict[str, Any] = {
            "rebar_totals": [],      # list of {file, sheet, cell, dia, value, row_label}
            "concrete_totals": [],   # list of {file, sheet, cell, spec, value, row_label}
            "sheet_texts": [],       # list of (file, sheet, text_blob) for companion rule checks
            "summary_ratios": [],    # extracted RC concrete / rebar / formwork totals per structure
            "strata_depths": [],     # list of {file, sheet, row, struct_tag, stratum, depth_m}
        }

        # Precompute external link maps and sheet metadata per workbook
        ext_link_maps: Dict[str, Dict[int, str]] = {}
        hidden_rows_cache: Dict[Tuple[str, str], Set[int]] = {}
        hidden_cols_cache: Dict[Tuple[str, str], Set[int]] = {}
        print_areas_cache: Dict[Tuple[str, str], List[Tuple[int, int, int, int]]] = {}

        # Map lowercase basename -> canonical key in workbooks_v (including original .xls basenames from path_map)
        basename_to_key: Dict[str, str] = {}
        for key in workbooks_f.keys():
            basename_to_key[os.path.basename(key).lower()] = key
            orig_p = path_map.get(key)
            if orig_p:
                basename_to_key[os.path.basename(orig_p).lower()] = key

        for wkey, wb_f in workbooks_f.items():
            lmap: Dict[int, str] = {}
            for idx, link in enumerate(getattr(wb_f, "_external_links", []), 1):
                t = getattr(getattr(link, "file_link", None), "Target", "")
                bn = os.path.basename(urllib.parse.unquote(t))
                lmap[idx] = bn
            ext_link_maps[wkey] = lmap

            for sname in wb_f.sheetnames:
                ws_f = wb_f[sname]
                hidden_rows_cache[(wkey, sname)] = get_hidden_rows(ws_f) if self.cfg.exclude_hidden_rows else set()
                hidden_cols_cache[(wkey, sname)] = get_hidden_cols(ws_f) if self.cfg.exclude_hidden_cols else set()
                print_areas_cache[(wkey, sname)] = parse_print_areas(ws_f) if self.cfg.restrict_to_print_area else []

        integer_units = {u.upper() for u in self.common_rules.get("integer_units", [])}
        decimal_3_units = {u.upper() for u in self.common_rules.get("decimal_3_units", [])}

        # Track hidden-sheet references aggregated per (file, sheet, ref_sheet) to avoid 60k-cell spam on bridge segment sheets
        hidden_sheet_ref_groups: Dict[Tuple[str, str, str, str], List[Tuple[str, float]]] = defaultdict(list)
        # Track cross-sheet references for orphan detail-sheet detection (Deep Audit)
        referenced_sheets: Set[Tuple[str, str]] = set()
        wb_summary_ref_counts: Dict[str, int] = defaultdict(int)
        detail_sheet_candidates: List[Tuple[str, str, str, str, int]] = []  # (wkey, fname, fpath, sname, qty_row_cnt)

        sorted_wkeys = sorted(workbooks_f.keys())
        total_wbs = len(sorted_wkeys)
        for wb_idx, wkey in enumerate(sorted_wkeys, 1):
            wb_f = workbooks_f[wkey]
            wb_v = workbooks_v[wkey]
            fpath = path_map.get(wkey, wkey)
            fname = os.path.basename(fpath)
            lmap = ext_link_maps[wkey]
            if progress_cb:
                try:
                    progress_cb(wb_idx, total_wbs, fpath, "")
                except Exception:
                    pass

            for sname in wb_f.sheetnames:
                ws_f = wb_f[sname]
                ws_v = wb_v[sname]

                if self.cfg.exclude_hidden_sheets and ws_f.sheet_state != "visible":
                    stats["skipped_hidden_sheets"] += 1
                    continue
                if is_non_print_sheet(sname, self.cfg):
                    stats["skipped_nonprint_sheets"] += 1
                    continue
                if progress_cb:
                    try:
                        progress_cb(wb_idx, total_wbs, fpath, sname)
                    except Exception:
                        pass

                hrows = hidden_rows_cache[(wkey, sname)]
                hcols = hidden_cols_cache[(wkey, sname)]
                bounds = print_areas_cache[(wkey, sname)]
                stats["audited_sheets"] += 1

                # Fast map of populated cells
                val_map = {(r, c): cell.value for (r, c), cell in ws_v._cells.items()}
                frm_map = {(r, c): cell.value for (r, c), cell in ws_f._cells.items()}

                # Group visible in-print-area cells by row and by col
                rows_vis: Dict[int, List[Tuple[int, Any, Any]]] = defaultdict(list)
                cols_formula_round_info: Dict[int, List[Tuple[int, str, bool]]] = defaultdict(list)
                sheet_text_tokens: List[str] = []
                conc_spec_rows: Dict[Tuple[str, str, str, str], List[Tuple[int, str]]] = defaultdict(list)
                # Group consecutive formula errors per sheet (de-noise cascading #VALUE! blocks!)
                sheet_error_groups: Dict[str, List[Tuple[int, int, str, str]]] = defaultdict(list)
                # Track major section headers (■ ...) for cross-section copy-paste ref check
                section_headers: List[Tuple[int, str]] = []
                # Track per-column numeric entries for hardcoded-in-formula-column & SUM-adjacent checks
                col_num_entries: Dict[int, List[Tuple[int, bool, float, str, str]]] = defaultdict(list)
                col_sum_ranges: Dict[int, List[Tuple[int, int, int, str, float, str, str]]] = defaultdict(list)
                detail_qty_row_cnt = 0

                for (r, c), vf in frm_map.items():
                    vv = val_map.get((r, c))
                    if vf is None and vv is None:
                        continue
                    if (r in hrows) or (c in hcols) or (not in_bounds(r, c, bounds)):
                        continue
                    rows_vis[r].append((c, vf, vv))
                    if isinstance(vv, str) and len(vv.strip()) >= 2:
                        sheet_text_tokens.append(vv.strip())
                        if c <= 8 and SECTION_MARKER_RE.match(vv):
                            section_headers.append((r, vv.strip()[:35]))

                section_headers.sort(key=lambda x: x[0])
                extracted_meta["sheet_texts"].append((fname, sname, " ".join(sheet_text_tokens[:400])))

                is_summary_sheet = any(k in sname for k in ("집계", "총집", "총괄", "내역", "요약", "명세"))
                # Sheet-level structure tag (e.g. '#1', '#2', 'A1', 'P1') for strata cross-check
                m_sheet_tag = re.search(r"(#\d+|\bA\d+\b|\bP\d+\b)", sname)
                sheet_struct_tag = m_sheet_tag.group(1) if m_sheet_tag else None

                # Detect column header semantics (rows 1..15) so unit-weight / unit-price cols are not misread as quantities
                unit_weight_cols: Set[int] = set()
                non_qty_cols: Set[int] = set()
                for hr in range(1, min(16, (ws_v.max_row or 1) + 1)):
                    if hr in hrows:
                        continue
                    for hc in range(1, min(26, (ws_v.max_column or 1) + 1)):
                        if hc in hcols:
                            continue
                        hv_cell = val_map.get((hr, hc))
                        if isinstance(hv_cell, str) and hv_cell.strip():
                            ht = re.sub(r"\s+", "", hv_cell).lower()
                            if any(k in ht for k in ("단위중량", "단중", "kg/m")):
                                unit_weight_cols.add(hc)
                                non_qty_cols.add(hc)
                            elif any(k in ht for k in ("단가", "금액", "할증", "%", "비율", "요율", "비고")):
                                non_qty_cols.add(hc)

                for r, cells in sorted(rows_vis.items()):
                    cells.sort(key=lambda x: x[0])
                    stats["audited_rows"] += 1
                    row_label = _get_row_label_text(ws_v, r, max_col=6, hcols=hcols)
                    row_unit = _get_row_unit(ws_v, r, cells[-1][0] if cells else 3, hcols=hcols)
                    if not is_summary_sheet and row_unit and any(isinstance(vv, (int, float)) and not isinstance(vv, bool) and abs(vv) > 0.01 for _, _, vv in cells):
                        detail_qty_row_cnt += 1

                    # Track duplicate concrete spec rows in summary sheets (e.g. '25- 27- 15' vs '25-27-15 ')
                    if is_summary_sheet:
                        c1_val = val_map.get((r, 1))
                        c2_val = val_map.get((r, 2))
                        c3_val = val_map.get((r, 3))
                        spec_txt = f"{c1_val or ''} {c2_val or ''}"
                        spec_t = _extract_concrete_spec(spec_txt)
                        if spec_t and isinstance(c1_val, str) and _extract_concrete_spec(c1_val):
                            sub_kind = str(c3_val or "").replace(" ", "")
                            c2_kind = str(c2_val or "").replace(" ", "")
                            # Include col 2 when col 3 is just a unit so distinct structures (A1 vs A2) don't collide
                            if sub_kind.lower() in ("m3", "㎥", "m³", ""):
                                kind_key = f"{c2_kind}|{sub_kind}"
                            else:
                                kind_key = sub_kind
                            conc_spec_rows[(spec_t[0], spec_t[1], spec_t[2], kind_key)].append((r, c1_val.strip()))

                    # Collect rebar summary totals for CAD cross-checking (exclude explicit unit-weight columns!)
                    if any(k in sname for k in ("철근", "자재집계", "수직구", "교대", "교각", "거더", "상부", "하부")):
                        m_dia = re.search(r"\b(?:HD|SHD|H|D)(10|13|16|19|22|25|29|32|35)\b", row_label, re.I)
                        if m_dia and row_unit.upper() in ("TON", "TONF", "T"):
                            num_vals = [
                                (c, vv) for c, _, vv in cells
                                if isinstance(vv, (int, float)) and not isinstance(vv, bool) and vv > 0 and c not in unit_weight_cols
                            ]
                            if num_vals:
                                extracted_meta["rebar_totals"].append({
                                    "file": fname, "file_path": fpath, "sheet": sname, "row": r,
                                    "dia": f"H{m_dia.group(1)}",
                                    "values": [(get_column_letter(c), round(v, 3)) for c, v in num_vals],
                                    "label": row_label[:60],
                                })

                    # Collect strata depths (토사/풍화토/풍화암/연암/경암 + H=xx.xx m) for cross-file strata check
                    if sheet_struct_tag and not is_summary_sheet:
                        row_str_full = " ".join(str(vv) for _, _, vv in cells if vv is not None)
                        m_st = STRATA_RE.search(row_label or row_str_full[:40])
                        if m_st and any(k in row_str_full for k in ("심도", "두께", "H=", "H =", "굴착고", "층후")):
                            m_h = re.search(r"H\s*=\s*(\d+(?:\.\d+)?)\s*m?", row_str_full, re.I)
                            if m_h:
                                dval = float(m_h.group(1))
                                if 0.2 <= dval <= 80.0:
                                    extracted_meta["strata_depths"].append({
                                        "file": fname, "sheet": sname, "row": r,
                                        "struct_tag": sheet_struct_tag,
                                        "stratum": re.sub(r"\s+", "", m_st.group(1)),
                                        "depth_m": round(dval, 3),
                                    })

                    # CHECK 1A: Tokenized visual calculation expression (left of '=' vs Excel formula value)
                    # Supports 1-line and 2-line expressions + superscript ²/³!
                    if not is_summary_sheet:
                        eq_cols = [cc for cc, _, vv in cells if isinstance(vv, str) and vv.strip() == "="]
                        if eq_cols:
                            eq_c = eq_cols[-1]
                            # Result cell is usually eq_c + 1 (or eq_c + 2 if merged)
                            res_entry = None
                            for cand_c in (eq_c + 1, eq_c + 2):
                                if (r, cand_c) in frm_map and isinstance(val_map.get((r, cand_c)), (int, float)):
                                    vf_res = frm_map.get((r, cand_c))
                                    if isinstance(vf_res, str) and vf_res.startswith("="):
                                        res_entry = (cand_c, vf_res, float(val_map[(r, cand_c)]))
                                        break
                            if res_entry is not None:
                                res_c, res_vf, res_vv = res_entry
                                # Skip SUM / IF / VLOOKUP / multi-row subtotal formulas & station-chainage (*20/*100) formulas
                                vf_up = res_vf.upper()
                                is_station_formula = bool(re.search(r"\*\s*(?:20|40|100)\b", vf_up)) or any(
                                    k in (row_label or "").upper() for k in ("STA", "NO.", "측점")
                                )
                                if not is_station_formula and "!" not in res_vf and not any(fn in vf_up for fn in ("SUM(", "IF(", "VLOOKUP", "INDEX(", "AVERAGE", "MAX(", "MIN(")):
                                    # Check strictly single-row arithmetic expressions (avoids multi-row column wrap ambiguity)
                                    ref_rows = {int(m_r.group(2)) for m_r in CELL_REF_ALL_RE.finditer(res_vf)}
                                    if ref_rows and ref_rows != {r}:
                                        left_vals = []
                                    else:
                                        left_vals = [(cc, vv) for cc, _, vv in cells if cc < eq_c]
                                    expr, n_ops = _tokenize_visual_expr(left_vals)
                                    if expr and n_ops >= 2 and abs(res_vv) > 1e-4:
                                        if ("^2" in vf_up and "**2" not in expr) or ("^3" in vf_up and "**3" not in expr):
                                            calc = None
                                        elif "PI()" in vf_up and "3.14159" not in expr and "3.14" not in expr:
                                            calc = None
                                        else:
                                            calc = _safe_eval_math(expr)
                                        if calc is not None:
                                            # Skip intentional deduction rows (=-ROUND(...)) where |calc| == |res_vv|
                                            if vf_up.startswith("=-") and abs(abs(calc) - abs(res_vv)) / max(abs(res_vv), 1e-6) < 0.025:
                                                calc = None
                                        if calc is not None:
                                            # Skip intentional ROUNDUP / ROUNDDOWN / INT rounding within +/- 1.0
                                            if any(fn in vf_up for fn in ("ROUNDUP(", "ROUNDDOWN(", "INT(", "CEILING(")) and abs(calc - res_vv) <= 1.0:
                                                calc = None
                                        if calc is not None:
                                            rel_diff = abs(calc - res_vv) / max(abs(res_vv), 1e-6)
                                            is_unit_scale = any(
                                                abs(calc * sc - res_vv) / max(abs(res_vv), 1e-6) < 0.02
                                                for sc in (0.001, 1000.0, 0.01, 100.0)
                                            )
                                            if rel_diff > 0.025 and abs(calc - res_vv) > 0.05 and not is_unit_scale:
                                                res_coord = f"{get_column_letter(res_c)}{r}"
                                                issues.append(AuditIssue(
                                                    issue_id=self._next_id(),
                                                    severity="검토필요", source="EXCEL", category="산출식불일치",
                                                    file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=res_coord,
                                                    item_name=row_label[:45] or f"{sname} R{r}",
                                                    current_value=round(res_vv, 3), expected_value=round(calc, 3),
                                                    diff_value=round(calc - res_vv, 3), unit=row_unit,
                                                    formula_or_expr=f"표기식: {expr[:48]} = {round(calc,3)} | 엑셀수식: {res_vf}",
                                                    detail=f"산출서 좌측 표기식({expr[:48]}) 검산값({round(calc,3)})과 우측 엑셀 수식 결과({round(res_vv,3)})가 불일치함.",
                                                    instruction=f"{sname}!{res_coord}의 표기식과 실제 엑셀 수식({res_vf}) 중 어느 쪽이 정확한지 대조 수정할 것.",
                                                    rule_ref="산출식 표기 ↔ 엑셀 수식 일치 검증",
                                                ))

                    for c, vf, vv in cells:
                        coord = f"{get_column_letter(c)}{r}"

                        # ----------------------------------------------------------
                        # CHECK 1: Excel formula errors inside print area & visible (grouped per sheet!)
                        # ----------------------------------------------------------
                        if (isinstance(vv, str) and any(e in vv for e in EXCEL_ERRORS)) or \
                           (isinstance(vf, str) and any(e in vf for e in EXCEL_ERRORS)):
                            err_tok = next((e for e in EXCEL_ERRORS if (isinstance(vv, str) and e in vv) or (isinstance(vf, str) and e in vf)), "#ERR!")
                            sheet_error_groups[err_tok].append((r, c, str(vf), row_label[:40]))
                            continue

                        # ----------------------------------------------------------
                        # CHECK 1B: Cross-Section Wrong Parameter Reference (e.g. 안전벽 referencing CAPBEAM $AC$48!)
                        # ----------------------------------------------------------
                        if section_headers and isinstance(vf, str) and vf.startswith("=") and "$" in vf and "!" not in vf:
                            m_sref = SINGLE_CELL_REF_RE.match(vf)
                            if m_sref and isinstance(vv, (int, float)) and abs(vv) > 1e-6:
                                ref_col_idx = column_index_from_string(m_sref.group(1))
                                ref_r = int(m_sref.group(2))
                                # Only check references to IN-PRINT-AREA printed section results (skip off-sheet global parameter tables like AH3!)
                                if not in_bounds(ref_r, ref_col_idx, bounds):
                                    pass
                                else:
                                    cur_sec = None
                                    prev_sec = None
                                    for sr, stitle in section_headers:
                                        if sr <= r:
                                            cur_sec = (sr, stitle)
                                        if sr <= ref_r:
                                            prev_sec = (sr, stitle)
                                    if cur_sec and prev_sec and cur_sec[0] > prev_sec[0] and ref_r > prev_sec[0]:
                                        # Skip legitimate references to top-of-sheet global design parameter sections
                                        prev_title_clean = re.sub(r"\s+", "", prev_sec[1] or "")
                                        if any(k in prev_title_clean for k in ("제원", "설계조건", "기본조건", "설계개요", "일반사항", "공통")):
                                            pass
                                        else:
                                            rel_off = ref_r - prev_sec[0]
                                            cand_r = cur_sec[0] + rel_off
                                            if cur_sec[0] <= cand_r < r:
                                                cand_v = val_map.get((cand_r, ref_col_idx))
                                                ref_unit_c = val_map.get((ref_r, ref_col_idx + 1))
                                                cand_unit_c = val_map.get((cand_r, ref_col_idx + 1))
                                                ref_row_lbl = _get_row_label_text(ws_v, ref_r, max_col=4, hcols=hcols)
                                                cand_row_lbl = _get_row_label_text(ws_v, cand_r, max_col=4, hcols=hcols)
                                                units_match = (ref_unit_c is not None and str(ref_unit_c).strip() != "" and ref_unit_c == cand_unit_c)
                                                labels_match = bool(ref_row_lbl and cand_row_lbl and ref_row_lbl[:8] == cand_row_lbl[:8])
                                                if (
                                                    isinstance(cand_v, (int, float))
                                                    and not isinstance(cand_v, bool)
                                                    and abs(cand_v) > 1e-6
                                                    and abs(cand_v - vv) > max(0.05, abs(vv) * 0.01)
                                                    and (units_match or labels_match)
                                                ):
                                                    issues.append(AuditIssue(
                                                        issue_id=self._next_id(),
                                                        severity="확정오류", source="EXCEL", category="타공종셀오참조",
                                                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                                        item_name=f"{cur_sec[1][:24]} ({row_label[:22]})",
                                                        current_value=round(vv, 3), expected_value=round(cand_v, 3),
                                                        diff_value=round(cand_v - vv, 3),
                                                        unit=str(cand_unit_c or row_unit),
                                                        formula_or_expr=f"현재: {vf} ({prev_sec[1][:18]}) → 적정: ={m_sref.group(1)}{cand_r} ({cur_sec[1][:18]})",
                                                        detail=f"현재 공종('{cur_sec[1]}') 내 산출셀({coord})이 동일 열의 현 공종 기준값({m_sref.group(1)}{cand_r}={round(cand_v,3)}) 대신 이전 공종('{prev_sec[1]}')의 셀({m_sref.group(1)}{ref_r}={round(vv,3)})을 복사·오참조함.",
                                                        instruction=f"{sname}!{coord} 수식을 ={m_sref.group(1)}{cand_r} ({round(cand_v,3)})로 수정하여 현재 공종 기준값을 반영할 것.",
                                                        rule_ref="공종별 산출 기준값(연장·단면) 참조 정합성",
                                                    ))

                        # ----------------------------------------------------------
                        # CHECK 2: Visible SUM() including hidden/collapsed rows OR cols!
                        # ----------------------------------------------------------
                        if isinstance(vf, str) and vf.startswith("=") and "SUM(" in vf.upper():
                            for m in SUM_RANGE_RE.finditer(vf):
                                sc1, sr1 = column_index_from_string(m.group(1)), int(m.group(2))
                                sc2, sr2 = column_index_from_string(m.group(3)), int(m.group(4))
                                if sc1 > sc2:
                                    sc1, sc2 = sc2, sc1
                                if sr1 > sr2:
                                    sr1, sr2 = sr2, sr1
                                max_r_eff = ws_f.max_row or sr2
                                max_c_eff = ws_f.max_column or sc2
                                sr2_clamped = min(sr2, max_r_eff)
                                sc2_clamped = min(sc2, max_c_eff)

                                hidden_sum = 0.0
                                hidden_hits: List[str] = []
                                # Vertical sum (same col, multiple rows) -> iterate ONLY hidden rows in range
                                if sc1 == sc2 and sr2 > sr1:
                                    if sr2_clamped - sr1 >= 2 and sc1 == c and isinstance(vv, (int, float)) and not isinstance(vv, bool) and abs(vv) > 1e-6:
                                        col_sum_ranges[sc1].append((r, sr1, sr2_clamped, vf, float(vv), row_label[:45], row_unit))
                                    for rr in sorted(hrows):
                                        if sr1 <= rr <= sr2_clamped:
                                            hv = val_map.get((rr, sc1))
                                            if isinstance(hv, (int, float)) and not isinstance(hv, bool) and abs(hv) > 1e-6:
                                                hidden_sum += hv
                                                hidden_hits.append(f"{get_column_letter(sc1)}{rr}(숨김행)={round(hv,3)}")
                                # Horizontal sum (same row, multiple cols) -> iterate ONLY hidden cols in range
                                elif sr1 == sr2 and sc2 > sc1:
                                    for cc in sorted(hcols):
                                        if sc1 <= cc <= sc2_clamped:
                                            hv = val_map.get((sr1, cc))
                                            if isinstance(hv, (int, float)) and not isinstance(hv, bool) and abs(hv) > 1e-6:
                                                hidden_sum += hv
                                                hidden_hits.append(f"{get_column_letter(cc)}{sr1}(숨김열)={round(hv,3)}")
                                # 2D block sum -> iterate hidden rows and hidden cols intersecting the block
                                elif sr2 > sr1 and sc2 > sc1:
                                    seen_2d: Set[Tuple[int, int]] = set()
                                    for rr in sorted(hrows):
                                        if sr1 <= rr <= sr2_clamped:
                                            for cc in range(sc1, sc2_clamped + 1):
                                                hv = val_map.get((rr, cc))
                                                if isinstance(hv, (int, float)) and not isinstance(hv, bool) and abs(hv) > 1e-6:
                                                    seen_2d.add((rr, cc))
                                                    hidden_sum += hv
                                                    hidden_hits.append(f"{get_column_letter(cc)}{rr}(숨김행)={round(hv,3)}")
                                    for cc in sorted(hcols):
                                        if sc1 <= cc <= sc2_clamped:
                                            for rr in range(sr1, sr2_clamped + 1):
                                                if (rr, cc) in seen_2d:
                                                    continue
                                                hv = val_map.get((rr, cc))
                                                if isinstance(hv, (int, float)) and not isinstance(hv, bool) and abs(hv) > 1e-6:
                                                    hidden_sum += hv
                                                    hidden_hits.append(f"{get_column_letter(cc)}{rr}(숨김열)={round(hv,3)}")

                                if hidden_hits and isinstance(vv, (int, float)) and not isinstance(vv, bool):
                                    # Account for explicit /1000 or *0.001 unit conversion on SUM(...)
                                    after_sum = vf[m.end():].lstrip()
                                    scale = 1.0
                                    if re.match(r"^/\s*1000\b|^\*\s*0\.001\b", after_sum):
                                        scale = 0.001
                                    elif re.match(r"^\*\s*1000\b", after_sum):
                                        scale = 1000.0
                                    adj_hidden = hidden_sum * scale
                                    vis_expected = round(vv - adj_hidden, 3)
                                    issues.append(AuditIssue(
                                        issue_id=self._next_id(),
                                        severity="확정오류", source="EXCEL", category="숨김행·열합산",
                                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                        item_name=row_label[:45] or f"{sname} 합계",
                                        current_value=round(vv, 3), expected_value=vis_expected,
                                        diff_value=round(-adj_hidden, 3), unit=row_unit,
                                        formula_or_expr=vf,
                                        detail=f"인쇄 표시 합계({round(vv,3)})에 숨김/접힘 셀 값({', '.join(hidden_hits[:3])}, 합={round(adj_hidden,3)})이 합산되어 인쇄물 합계 불일치.",
                                        instruction=f"반영 대상이면 숨김 해제, 제외 대상이면 숨김 셀 값 삭제 또는 {coord} 합계 범위에서 제외할 것.",
                                        rule_ref="인쇄영역 표시합계 일치 원칙",
                                    ))

                        # ----------------------------------------------------------
                        # CHECK 3: Same-workbook cross-sheet ref -> hidden sheet/row & spec/grade/depth mismatch!
                        # ----------------------------------------------------------
                        if isinstance(vf, str) and vf.startswith("=") and "!" in vf:
                            for m in SAME_WB_REF_RE.finditer(vf):
                                ref_sheet = (m.group(1) or m.group(2) or "").strip()
                                if not ref_sheet or "[" in ref_sheet or "]" in ref_sheet:
                                    continue
                                ref_col_l = m.group(3)
                                ref_row = int(m.group(4))
                                if ref_sheet not in wb_f.sheetnames:
                                    continue
                                referenced_sheets.add((wkey, ref_sheet))
                                if is_summary_sheet and ref_sheet != sname:
                                    wb_summary_ref_counts[wkey] += 1
                                ref_col = column_index_from_string(ref_col_l)
                                rws_f = wb_f[ref_sheet]
                                rws_v = wb_v[ref_sheet]
                                ref_val_cell = rws_v._cells.get((ref_row, ref_col))
                                ref_val = ref_val_cell.value if ref_val_cell else None

                                # 3A. Reference to hidden sheet or hidden row (with non-zero value)
                                # Skip intentional lookup/constant hidden sheets like '강재제원', '규격(삭제x)', '단위중량', 'DB'
                                ref_sheet_low = ref_sheet.lower().replace(" ", "")
                                is_ref_lookup_sheet = any(
                                    k in ref_sheet_low for k in ("제원", "규격", "단위중량", "기준", "삭제x", "삭제금지", "db", "data", "코드", "테이블")
                                )
                                if isinstance(ref_val, (int, float)) and abs(ref_val) > 1e-6:
                                    if rws_f.sheet_state != "visible" and not is_ref_lookup_sheet:
                                        hidden_sheet_ref_groups[(fname, fpath, sname, ref_sheet)].append((coord, round(ref_val, 3)))
                                    elif ref_row in hidden_rows_cache.get((wkey, ref_sheet), set()):
                                        issues.append(AuditIssue(
                                            issue_id=self._next_id(),
                                            severity="검토필요", source="EXCEL", category="숨김행참조",
                                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                            item_name=row_label[:45],
                                            current_value=round(vv, 3) if isinstance(vv, (int, float)) else vv,
                                            expected_value="확인 필요", diff_value="", unit=row_unit,
                                            formula_or_expr=vf,
                                            detail=f"상위 표시 집계셀({coord})이 하위 시트 '{ref_sheet}'의 숨김행 {ref_col_l}{ref_row}(값={round(ref_val,3)})을 참조 중.",
                                            instruction=f"중복 계상 여부 확인 후 반영 항목이면 '{ref_sheet}' {ref_row}행 숨김 해제, 제외 항목이면 상위 집계표에서 제거.",
                                            rule_ref="상·하위 집계표 가시성 일치",
                                        ))

                                # 3B. Multi-tier Spec / Grade / Depth contradiction (closest row first!)
                                if is_summary_sheet and isinstance(ref_val, (int, float)) and abs(ref_val) > 1e-6:
                                    # (i) Rebar work grade contradiction (매우복잡 vs 복잡 vs 보통 vs 간단)
                                    tgt_grade = _find_nearest_upward(ws_v, r, _extract_grade, lookback=3, max_col=5)
                                    src_grade = _find_nearest_upward(rws_v, ref_row, _extract_grade, lookback=12, max_col=6)
                                    if tgt_grade and src_grade and tgt_grade != src_grade:
                                        tgt_has_rebar = _find_nearest_upward(ws_v, r, lambda s: True if "철근" in s else None, lookback=4, max_col=5)
                                        src_has_rebar = _find_nearest_upward(rws_v, ref_row, lambda s: True if "철근" in s else None, lookback=12, max_col=6)
                                        if tgt_has_rebar or src_has_rebar:
                                            issues.append(AuditIssue(
                                                issue_id=self._next_id(),
                                                severity="확정오류", source="EXCEL", category="품셈등급불일치",
                                                file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                                item_name=row_label[:45],
                                                current_value=f"집계표:{tgt_grade} ({round(ref_val,3)})",
                                                expected_value=f"산출근거:{src_grade}", diff_value="", unit=row_unit,
                                                formula_or_expr=vf,
                                                detail=f"상위 집계표({sname}!{coord})는 '{tgt_grade}'으로 표기했으나, 참조 원본('{ref_sheet}'!{ref_col_l}{ref_row} 인근)은 '{src_grade}'으로 산출됨.",
                                                instruction=f"표준품셈 철근가공조립 등급('{tgt_grade}' vs '{src_grade}') 확인 후 집계표와 산출근거를 일치시킬 것.",
                                                rule_ref="건설공사 표준품셈 등급 정합성",
                                            ))

                                    # (ii) Depth/length band contradiction (e.g. 8m~10m vs 10m이상)
                                    tgt_depth = _extract_depth_band(row_label)
                                    src_depth = _find_nearest_upward(rws_v, ref_row, _extract_depth_band, lookback=4, max_col=6)
                                    if tgt_depth and src_depth and tgt_depth != src_depth:
                                        issues.append(AuditIssue(
                                            issue_id=self._next_id(),
                                            severity="확정오류", source="EXCEL", category="집계표규격불일치",
                                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                            item_name=row_label[:45],
                                            current_value=f"집계표:{tgt_depth} ({round(ref_val,3)})",
                                            expected_value=f"산출근거:{src_depth}", diff_value="", unit=row_unit,
                                            formula_or_expr=vf,
                                            detail=f"상위 집계표({sname}!{coord}) 규격은 '{tgt_depth}'이나, 참조 원본('{ref_sheet}'!{ref_col_l}{ref_row})은 '{src_depth}'으로 산출됨.",
                                            instruction=f"{sname}!{coord} 링크를 올바른 규격 행('{src_depth}')으로 이동하여 단가 규격 일치시킬 것.",
                                            rule_ref="표준품셈/표준시장단가 규격 구분",
                                        ))

                        # ----------------------------------------------------------
                        # CHECK 4: External workbook link check (value mismatch + concrete slump mismatch!)
                        # ----------------------------------------------------------
                        if isinstance(vf, str) and vf.startswith("=") and "[" in vf:
                            ext_matches: List[Tuple[str, str, str, int, bool]] = []
                            for m in EXT_REF_RE.finditer(vf):
                                lidx, tsheet, tcol_l, trow_s = int(m.group(1)), m.group(2), m.group(3), int(m.group(4))
                                tfile_bn = lmap.get(lidx, "")
                                is_direct = bool(EXT_REF_RE.fullmatch(vf[1:].strip()))
                                ext_matches.append((tfile_bn, tsheet, tcol_l, trow_s, is_direct))
                            for m in EXT_PATH_REF_RE.finditer(vf):
                                tfile_bn, tsheet, tcol_l, trow_s = m.group(1), m.group(2), m.group(3), int(m.group(4))
                                is_direct = bool(EXT_PATH_REF_RE.fullmatch(vf[1:].strip()))
                                ext_matches.append((tfile_bn, tsheet, tcol_l, trow_s, is_direct))

                            for tfile_bn, tsheet, tcol_l, trow_s, is_direct in ext_matches:
                                tkey = basename_to_key.get(tfile_bn.lower())
                                if not tkey or tsheet not in workbooks_v[tkey].sheetnames:
                                    continue
                                referenced_sheets.add((tkey, tsheet))
                                if is_summary_sheet:
                                    wb_summary_ref_counts[tkey] += 1
                                tws_v = workbooks_v[tkey][tsheet]
                                tws_f = workbooks_f[tkey][tsheet]
                                tcol = column_index_from_string(tcol_l)
                                tcell = tws_v._cells.get((trow_s, tcol))
                                tval = tcell.value if tcell else None

                                # 4A. Single direct ref value mismatch (stale external link!)
                                if is_direct:
                                    # Evaluate uncached target formula locally when <v> is absent (A-1)
                                    tf_cell = tws_f._cells.get((trow_s, tcol))
                                    if tval is None and tf_cell and isinstance(tf_cell.value, str) and tf_cell.value.startswith("="):
                                        eval_t = eval_simple_excel_formula(
                                            tf_cell.value, tws_v, ws_f=tws_f, wb_v=workbooks_v[tkey], wb_f=workbooks_f[tkey]
                                        )
                                        if eval_t is None:
                                            continue
                                        tval = eval_t
                                    a_num = float(tval) if isinstance(tval, (int, float)) and not isinstance(tval, bool) else 0.0
                                    c_num = float(vv) if isinstance(vv, (int, float)) and not isinstance(vv, bool) else 0.0
                                    if abs(a_num - c_num) > 1e-3:
                                        issues.append(AuditIssue(
                                            issue_id=self._next_id(),
                                            severity="확정오류", source="CROSS-FILE", category="외부링크불일치",
                                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                            item_name=row_label[:45],
                                            current_value=round(c_num, 3), expected_value=round(a_num, 3),
                                            diff_value=round(a_num - c_num, 3), unit=row_unit,
                                            formula_or_expr=vf,
                                            detail=f"외부 참조 대상({tfile_bn}/[{tsheet}]!{tcol_l}{trow_s}) 실제 최신값({round(a_num,3)}) ≠ 현재 파일 캐시값({round(c_num,3)}).",
                                            instruction=f"{fname}의 외부 링크를 갱신하여 최신 수량({round(a_num,3)})을 반영할 것.",
                                            rule_ref="다중 파일 외부링크 동기화",
                                        ))

                                # 4B. Concrete spec (strength / slump) contradiction across external link!
                                if isinstance(tval, (int, float)) and not isinstance(tval, bool) and abs(tval) > 1e-6:
                                    tgt_spec = _find_nearest_upward(ws_v, r, _extract_concrete_spec, lookback=2, max_col=5)
                                    src_spec = _find_nearest_upward(tws_v, trow_s, _extract_concrete_spec, lookback=2, max_col=5)
                                    if tgt_spec and src_spec and tgt_spec != src_spec:
                                        tgt_s = "-".join(tgt_spec)
                                        src_s = "-".join(src_spec)
                                        issues.append(AuditIssue(
                                            issue_id=self._next_id(),
                                            severity="확정오류", source="CROSS-FILE", category="레미콘규격불일치",
                                            file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                            item_name=row_label[:45] or f"레미콘 {tgt_s}",
                                            current_value=f"{tgt_s} ({round(tval,3)})",
                                            expected_value=f"{src_s} ({round(tval,3)})", diff_value=0, unit="㎥",
                                            formula_or_expr=vf,
                                            detail=f"원천 파일({tfile_bn}/[{tsheet}]!{tcol_l}{trow_s}, 수량={round(tval,3)}㎥)의 규격은 '{src_s}'이나, 자재집계표({sname}!{coord})에서 '{tgt_s}' 규격 행으로 오집계됨.",
                                            instruction=f"'{src_s}' 규격 행으로 분리 집계하여 정확한 레미콘 슬럼프/강도 단가를 적용할 것.",
                                            rule_ref="레미콘 규격(강도·슬럼프) 분류 기준",
                                        ))

                        # ----------------------------------------------------------
                        # CHECK 5: Rounding / Unit consistency
                        # ----------------------------------------------------------
                        # 5A. ton/tonf weight cell rounded to 0 decimals with >1% distortion
                        if is_summary_sheet and row_unit.upper() in decimal_3_units and isinstance(vf, str) and _has_round_zero(vf) and isinstance(vv, (int, float)) and not isinstance(vv, bool) and vv > 0:
                            # Skip scaled SUM formulas like ROUND(SUM(...)/1000, 0) or ROUND(SUM(...)*1.03, 0)
                            m_sum = SUM_RANGE_RE.search(vf)
                            if m_sum and not re.search(r"SUM\([^)]+\)\s*[\*\/]", vf, re.I):
                                sc1, sr1 = column_index_from_string(m_sum.group(1)), int(m_sum.group(2))
                                sc2, sr2 = column_index_from_string(m_sum.group(3)), int(m_sum.group(4))
                                r_lo, r_hi = min(sr1, sr2), min(max(sr1, sr2), ws_f.max_row or 1)
                                c_lo, c_hi = min(sc1, sc2), min(max(sc1, sc2), ws_f.max_column or 1)
                                raw_s = 0.0
                                for rr in range(r_lo, r_hi + 1):
                                    for cc in range(c_lo, c_hi + 1):
                                        v0 = val_map.get((rr, cc))
                                        if isinstance(v0, (int, float)) and not isinstance(v0, bool):
                                            raw_s += v0
                                # Require raw_s > 0 and reasonably close to vv (prevents ZeroDivisionError & extra-term mismatch)
                                if raw_s > 1e-6 and abs(raw_s - vv) <= 1.0 and abs(raw_s - vv) > 0.05 and abs(raw_s - vv) / raw_s > 0.015:
                                    issues.append(AuditIssue(
                                        issue_id=self._next_id(),
                                        severity="확정오류", source="EXCEL", category="중량정수반올림오기",
                                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                        item_name=row_label[:45],
                                        current_value=round(vv, 3), expected_value=round(raw_s, 3),
                                        diff_value=round(raw_s - vv, 3), unit=row_unit,
                                        formula_or_expr=vf,
                                        detail=f"중량 단위({row_unit}) 셀에 정수 반올림(ROUND(...,0))을 적용해 원수량 {round(raw_s,3)} → {round(vv,3)} (오차 {round((vv-raw_s)/raw_s*100,1)}%)로 왜곡됨.",
                                        instruction=f"{sname}!{coord} 수식을 소수 3자리 반올림(=ROUND(...,3))으로 수정할 것.",
                                        rule_ref="중량(ton/tonf) 소수 3자리 산출 기준",
                                    ))

                        # 5B. Integer unit (EA/개소/본) holding fractional decimal in summary sheet
                        if is_summary_sheet and row_unit.upper() in integer_units and isinstance(vv, float) and c not in non_qty_cols:
                            frac = abs(vv - round(vv))
                            qty_num_cols = [cc for cc, _, nv in cells if isinstance(nv, (int, float)) and not isinstance(nv, bool) and cc not in non_qty_cols]
                            # Only flag on final/total quantity columns (rightmost non-price/non-rate numeric cell)
                            if frac > 0.005 and vv > 1.0 and qty_num_cols and c == max(qty_num_cols):
                                issues.append(AuditIssue(
                                    issue_id=self._next_id(),
                                    severity="검토필요", source="EXCEL", category="정수단위소수표기",
                                    file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                    item_name=row_label[:45],
                                    current_value=round(vv, 3), expected_value=round(vv),
                                    diff_value=round(round(vv) - vv, 3), unit=row_unit,
                                    formula_or_expr=str(vf),
                                    detail=f"정수 단위({row_unit}) 항목이 소수점 값({round(vv,3)})으로 집계됨.",
                                    instruction=f"{sname}!{coord}에 정수 반올림(ROUND/ROUNDUP) 적용 여부 검토.",
                                    rule_ref="정수 단위(EA 등) 수량 표기 기준",
                                ))

                        # 5C. Track column surcharge formula ROUND consistency (e.g., *(1+3%) with/without ROUND)
                        if is_summary_sheet and isinstance(vf, str) and vf.startswith("=") and re.search(r"\*\s*\(\s*1\s*\+|\*\s*1\.0[1-9]", vf):
                            has_round = "ROUND" in vf.upper()
                            if isinstance(vv, (int, float)) and vv > 0:
                                cols_formula_round_info[c].append((r, vf, has_round))

                        # Deep Audit Tracker: record numeric cells per column for hardcoded-overwrite & unit-scale checks
                        if isinstance(vv, (int, float)) and not isinstance(vv, bool) and abs(vv) > 1e-6:
                            is_f = isinstance(vf, str) and vf.startswith("=")
                            col_num_entries[c].append((r, is_f, float(vv), row_label[:40], row_unit))
                            # CHECK 9: Extreme 1000x unit-scale suspect (kg typed into ton column without /1000)
                            if (
                                is_summary_sheet
                                and row_unit.upper() in ("TON", "TONF", "T")
                                and float(vv) >= 5000.0
                                and any(k in row_label for k in ("철근", "형강", "강재", "H-PILE", "H-BEAM", "스트러트", "띠장"))
                                and not any(k in row_label for k in ("합계", "총계", "계", "소계"))
                            ):
                                issues.append(AuditIssue(
                                    issue_id=self._next_id(),
                                    severity="검토필요", source="EXCEL", category="단위혼용의심",
                                    file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                    item_name=row_label[:45],
                                    current_value=f"{round(float(vv), 2):,} {row_unit}",
                                    expected_value=f"{round(float(vv) / 1000.0, 3):,} {row_unit} (kg→ton 확인)",
                                    diff_value="", unit=row_unit, formula_or_expr=str(vf),
                                    detail=f"단일 항목 중량({round(float(vv),2):,} {row_unit})이 비정상적으로 커서 kg 단위 수치가 ton 열에 그대로 기입(÷1000 누락)되었을 가능성이 높음.",
                                    instruction=f"{sname}!{coord} 수량이 kg 단위인지 ton 단위인지 확인하고 kg이면 ÷1000 환산할 것.",
                                    rule_ref="중량 단위(kg↔ton) 1000배 혼용 검증",
                                ))

                        # 5D. Intermediate ROUND(...) inside multiplication causing >0.5% drift
                        if isinstance(vf, str) and vf.startswith("="):
                            m_mid = MID_ROUND_RE.fullmatch(vf[1:].strip())
                            if m_mid and isinstance(vv, (int, float)) and abs(vv) > 0.01:
                                # Only flag when ROUND(...,3) multiplies a large count (e.g. *(Q232+T232))
                                if "PI()" in m_mid.group(1).upper() and m_mid.group(3) == "*":
                                    issues.append(AuditIssue(
                                        issue_id=self._next_id(),
                                        severity="검토필요", source="EXCEL", category="중간반올림오차",
                                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=coord,
                                        item_name=row_label[:45] or f"{sname} R{r}",
                                        current_value=round(vv, 3), expected_value="최종반올림 재계산 권장",
                                        diff_value="", unit=row_unit, formula_or_expr=vf,
                                        detail=f"수식 중간 단계에서 ROUND(...,{m_mid.group(2)})를 먼저 적용한 뒤 곱셈({m_mid.group(4)})하여 반올림 오차가 증폭될 수 있음.",
                                        instruction=f"최종 결과에서 반올림하도록 =ROUND(({m_mid.group(1)})*({m_mid.group(4)}),3) 형태로 수식 정리 검토.",
                                        rule_ref="수식 중간반올림 오차 방지",
                                    ))

                # End of sheet checks:
                # 5E. Emit grouped Excel formula errors per (sheet, error_type) to de-noise cascading #VALUE! blocks
                for err_tok, hits in sorted(sheet_error_groups.items()):
                    coords = [(rr, cc) for rr, cc, _, _ in hits]
                    loc_str = _group_cell_coords(coords)
                    sample_f = hits[0][2]
                    sample_item = hits[0][3] or sname
                    issues.append(AuditIssue(
                        issue_id=self._next_id(),
                        severity="확정오류", source="EXCEL", category="수식에러",
                        file_name=fname, file_path=fpath, sheet_or_drawing=sname, location=loc_str,
                        item_name=f"{sample_item} ({len(hits)}셀)" if len(hits) > 1 else sample_item,
                        current_value=err_tok, expected_value="정상 수치", diff_value="",
                        unit="", formula_or_expr=sample_f,
                        detail=f"인쇄영역 표시 셀({loc_str})에 엑셀 에러({err_tok})가 총 {len(hits)}개 셀에서 발생함.",
                        instruction=f"{sname}!{loc_str} 영역 수식({sample_f})의 참조 오류를 일괄 수정할 것.",
                        rule_ref="공통 엑셀 수식 무결성",
                    ))

                # 6. Duplicate concrete spec rows in summary sheet
                for (g, fck, sl, subk), rlist in conc_spec_rows.items():
                    if len(rlist) > 1:
                        spec_disp = f"{g}-{fck}-{sl}"
                        rows_str = ", ".join(f"R{rr}('{txt}')" for rr, txt in rlist)
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="확정오류", source="EXCEL", category="중복규격행",
                            file_name=fname, file_path=fpath, sheet_or_drawing=sname,
                            location=f"A{rlist[0][0]}, A{rlist[1][0]}",
                            item_name=f"레미콘 {spec_disp} ({subk})",
                            current_value=f"{len(rlist)}개 행 분리", expected_value="1개 행 통합", diff_value="",
                            unit="㎥", formula_or_expr=rows_str,
                            detail=f"동일 레미콘 규격({spec_disp}, {subk})이 공백 표기 차이로 {rows_str}에 중복 분리되어 있음.",
                            instruction=f"동일 규격({spec_disp}) 행을 하나로 통합하여 집계할 것.",
                            rule_ref="집계표 규격 중복 방지",
                        ))

                # 7. Column ROUND consistency in surcharge columns (some rows have ROUND, some omit it)
                for col_idx, items in cols_formula_round_info.items():
                    with_r = [x for x in items if x[2]]
                    without_r = [x for x in items if not x[2]]
                    if len(with_r) >= 2 and 1 <= len(without_r) <= len(with_r):
                        col_l = get_column_letter(col_idx)
                        miss_rows = [f"{col_l}{x[0]}" for x in without_r]
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="검토필요", source="EXCEL", category="반올림수식불일치",
                            file_name=fname, file_path=fpath, sheet_or_drawing=sname,
                            location=", ".join(miss_rows[:5]),
                            item_name=f"{sname} {col_l}열 할증수식",
                            current_value=f"ROUND 누락 {len(without_r)}행",
                            expected_value="ROUND(...,3) 통일", diff_value="", unit="",
                            formula_or_expr=without_r[0][1],
                            detail=f"같은 {col_l}열 할증 수식 중 {len(with_r)}개 행은 ROUND를 적용했으나, {', '.join(miss_rows[:5])}은 ROUND가 누락됨.",
                            instruction=f"{', '.join(miss_rows[:5])} 셀에도 동일하게 ROUND(...,3)를 적용하여 반올림 기준을 통일할 것.",
                            rule_ref="집계표 열 수식 일관성",
                        ))

                # 8. Deep Audit — CHECK 6: Vertical SUM() adjacent orphan cell omission (SUM범위누락)
                _sub_lbl_re = re.compile(r"(?:^|\|)\s*(?:소\s*계|합\s*계|총\s*계|총\s*합\s*계|계|total|sub\s*total|grand\s*total|구\s*분|규\s*격|단\s*위|공\s*종|비\s*고)\s*(?:$|\|)", re.I)
                for col_idx, s_ranges in col_sum_ranges.items():
                    col_l = get_column_letter(col_idx)
                    covered_rows: Set[int] = set()
                    sum_cell_rows: Set[int] = set()
                    for s_r, sr1, sr2, _, _, _, _ in s_ranges:
                        sum_cell_rows.add(s_r)
                        for rr in range(sr1, sr2 + 1):
                            covered_rows.add(rr)
                    for s_r, sr1, sr2, s_vf, s_vv, s_lbl, s_unit in s_ranges:
                        # Determine dominant non-empty unit inside the summed rows
                        in_units = [
                            _get_row_unit(ws_v, rr, col_idx)
                            for rr in range(sr1, min(sr2 + 1, sr1 + 40))
                            if isinstance(val_map.get((rr, col_idx)), (int, float))
                        ]
                        in_units = [u.lower() for u in in_units if u]
                        if not in_units:
                            continue
                        dom_unit = max(set(in_units), key=in_units.count)
                        for cand_r, pos_txt in ((sr1 - 1, "위쪽"), (sr2 + 1, "아래쪽")):
                            if cand_r < 2 or cand_r == s_r or cand_r in covered_rows or cand_r in sum_cell_rows:
                                continue
                            if cand_r in hrows or not in_bounds(cand_r, col_idx, bounds):
                                continue
                            # Skip if already referenced explicitly in the same formula (e.g. =SUM(I5:I10)+I11)
                            if re.search(rf"\$?{col_l}\$?{cand_r}\b", s_vf, re.I):
                                continue
                            cv = val_map.get((cand_r, col_idx))
                            if not isinstance(cv, (int, float)) or isinstance(cv, bool) or cv <= 0.01:
                                continue
                            # Must have matching unit & non-subtotal label to avoid headers/indexes
                            cand_u = _get_row_unit(ws_v, cand_r, col_idx).lower()
                            if cand_u != dom_unit:
                                continue
                            cand_lbl = _get_row_label_text(ws_v, cand_r, max_col=5)
                            if not cand_lbl or _sub_lbl_re.search(cand_lbl):
                                continue
                            # Skip if candidate cell itself is a SUM() subtotal
                            cand_vf = frm_map.get((cand_r, col_idx))
                            if isinstance(cand_vf, str) and "SUM(" in cand_vf.upper():
                                continue
                            issues.append(AuditIssue(
                                issue_id=self._next_id(),
                                severity="검토필요", source="EXCEL", category="SUM범위누락",
                                file_name=fname, file_path=fpath, sheet_or_drawing=sname,
                                location=f"{col_l}{s_r}",
                                item_name=s_lbl or f"{sname} 합계({col_l}{s_r})",
                                current_value=round(s_vv, 3),
                                expected_value=round(s_vv + float(cv), 3),
                                diff_value=round(float(cv), 3),
                                unit=cand_u or s_unit,
                                formula_or_expr=f"현재: {s_vf} | 인접 누락 의심: {col_l}{cand_r}={round(float(cv),3)} ({cand_lbl[:24]})",
                                detail=f"합계 수식({s_vf}) 바로 {pos_txt} 인접 셀({col_l}{cand_r}, '{cand_lbl[:26]}', 값={round(float(cv),3)} {cand_u})이 동일 단위 수량이나 SUM 범위에서 빠져 있음.",
                                instruction=f"{col_l}{cand_r} 항목이 합계 포함 대상이라면 {col_l}{s_r}의 SUM 범위를 확장하여 누락 수량({round(float(cv),3)})을 반영할 것.",
                                rule_ref="SUM 합계 경계 누락 심층 검증",
                            ))

                # 9. Deep Audit — CHECK 7: Hardcoded value overwriting a formula column (수식열하드코딩)
                for col_idx, entries in col_num_entries.items():
                    if len(entries) < 8:
                        continue
                    entries.sort(key=lambda x: x[0])
                    f_cnt = sum(1 for e in entries if e[1])
                    if f_cnt / len(entries) < 0.82:
                        continue
                    hardcoded_hits = []
                    for i_e in range(1, len(entries) - 1):
                        r_cur, is_f, val_cur, lbl_cur, unit_cur = entries[i_e]
                        if is_f:
                            continue
                        r_prev, prev_f, _, _, _ = entries[i_e - 1]
                        r_next, next_f, _, _, _ = entries[i_e + 1]
                        # Sandwiched directly between two formula cells within 2 rows
                        if prev_f and next_f and (r_cur - r_prev) <= 2 and (r_next - r_cur) <= 2:
                            if _sub_lbl_re.search(lbl_cur) or any(k in lbl_cur for k in ("할증", "%", "단가", "비율", "계수", "기준")):
                                continue
                            # Skip pure tiny index integers (1, 2, 3...) when no unit is present
                            if not unit_cur and float(val_cur).is_integer() and 1 <= val_cur <= 20:
                                continue
                            hardcoded_hits.append((r_cur, val_cur, lbl_cur, unit_cur, frm_map.get((r_prev, col_idx), "")))
                    if 1 <= len(hardcoded_hits) <= 3:
                        col_l = get_column_letter(col_idx)
                        for r_h, v_h, l_h, u_h, neighbor_f in hardcoded_hits:
                            issues.append(AuditIssue(
                                issue_id=self._next_id(),
                                severity="검토필요", source="EXCEL", category="수식열하드코딩",
                                file_name=fname, file_path=fpath, sheet_or_drawing=sname,
                                location=f"{col_l}{r_h}",
                                item_name=l_h or f"{sname} {col_l}{r_h}",
                                current_value=round(v_h, 3),
                                expected_value="수식 연동 확인",
                                diff_value="", unit=u_h,
                                formula_or_expr=f"현재: 수기 숫자({round(v_h,3)}) | 인접행 수식: {str(neighbor_f)[:40]}",
                                detail=f"같은 {col_l}열의 위·아래 행은 모두 수식({str(neighbor_f)[:32]})으로 연동되어 있으나 {col_l}{r_h}만 수식이 지워지고 숫자({round(v_h,3)})가 직접 입력됨.",
                                instruction=f"설계변경 시 자동 반영이 누락될 수 있으므로 {sname}!{col_l}{r_h}의 수기 입력 사유를 확인하고 가능하면 수식으로 복원할 것.",
                                rule_ref="수식 열 수기 덮어쓰기(하드코딩) 심층 검증",
                            ))

                # Record detail sheet candidate for orphan sheet check
                if not is_summary_sheet and detail_qty_row_cnt >= 8:
                    sn_low = sname.lower().replace(" ", "")
                    if not any(k in sn_low for k in ("제원", "규격", "단위중량", "기준", "참고", "단가", "db", "data", "토적표", "주상도")):
                        detail_sheet_candidates.append((wkey, fname, fpath, sname, detail_qty_row_cnt))

        # 10. Deep Audit — CHECK 8: Unreferenced detail sheets (집계표미반영의심)
        for d_wkey, d_fn, d_fp, d_sn, d_cnt in detail_sheet_candidates:
            # Only flag if this workbook actually uses cross-sheet formula links in its summary sheets
            if wb_summary_ref_counts.get(d_wkey, 0) < 3:
                continue
            if (d_wkey, d_sn) not in referenced_sheets:
                issues.append(AuditIssue(
                    issue_id=self._next_id(),
                    severity="검토필요", source="EXCEL", category="집계표미반영의심",
                    file_name=d_fn, file_path=d_fp, sheet_or_drawing=d_sn,
                    location="시트 전체",
                    item_name=f"'{d_sn}' 산출시트 집계 미참조 ({d_cnt}행)",
                    current_value="참조 0건", expected_value="상위 집계표 반영 확인",
                    diff_value="", unit="",
                    formula_or_expr=f"시트 내 수량행 {d_cnt}건 / 집계표 참조 0건",
                    detail=f"상세 산출 시트 '{d_sn}'에 인쇄영역 내 수량 항목이 {d_cnt}행 존재하나, 동일 파일 및 타 파일 집계표에서 수식으로 단 1건도 참조되지 않음.",
                    instruction=f"'{d_sn}' 시트의 수량이 상위 집계표에 누락되었는지(또는 수기 이기·제외 대상인지) 확인할 것.",
                    rule_ref="하위 산출근거 ↔ 상위 집계표 반영 누락 검증",
                ))

        # Emit grouped hidden-sheet reference notices (1 clean issue per (file, sheet -> hidden_sheet))
        for (h_fn, h_fp, h_sn, h_ref), hits in sorted(hidden_sheet_ref_groups.items()):
            sample_locs = ", ".join(c for c, _ in hits[:4])
            issues.append(AuditIssue(
                issue_id=self._next_id(),
                severity="검토필요", source="EXCEL", category="숨김시트참조",
                file_name=h_fn, file_path=h_fp, sheet_or_drawing=h_sn,
                location=f"{sample_locs}{' 외 ' + str(len(hits)-4) + '셀' if len(hits) > 4 else ''}",
                item_name=f"숨김시트 '{h_ref}' 참조 ({len(hits)}셀)",
                current_value=f"{len(hits)}셀 참조", expected_value="반영 여부 확인", diff_value="", unit="",
                formula_or_expr=f"'{h_ref}'!...",
                detail=f"표시 시트 '{h_sn}'가 숨김 시트 '{h_ref}'의 0이 아닌 값을 총 {len(hits)}개 셀에서 참조 중 (예: {sample_locs}).",
                instruction=f"'{h_ref}'가 중간계산용 숨김 시트인지, 삭제/미반영 대상 시트인지 확인 후 필요 시 링크 제거 또는 시트 표시.",
                rule_ref="시트 가시성 정합성",
            ))

        # Deduplicate nearly identical issues (keyed by full file_path when available to prevent subfolder collisions)
        deduped: List[AuditIssue] = []
        seen_keys = set()
        for it in issues:
            k = (it.file_path or it.file_name, it.sheet_or_drawing, it.location, it.category)
            if k not in seen_keys:
                seen_keys.add(k)
                deduped.append(it)

        return deduped, dict(stats), extracted_meta
