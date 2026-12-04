"""
Fast Read-Only Excel Cell Context Preview Extractor for QTO Reviewer UI.
Renders an authentic mini-spreadsheet around any audited Excel issue cell/range
with red target highlighting, hidden row/column badges, header row context, and
formula + cached-value inspection (like CAD SVG preview, but for Excel!).
"""
import os
import re
import threading
from collections import OrderedDict
from typing import Any, Dict, List, Optional, Set, Tuple

from openpyxl.utils import column_index_from_string, get_column_letter

from .excel_auditor import get_hidden_cols, get_hidden_rows
from .excel_loader import load_workbooks_pair

_WB_CACHE: "OrderedDict[Tuple[str, float], Tuple[Any, Any]]" = OrderedDict()
_CACHE_LOCK = threading.Lock()
_MAX_CACHE_WORKBOOKS = 6

_RANGE_RE = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+)")
_CELL_RE = re.compile(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\$?(\d+)(?![A-Za-z0-9_])")
_ROW_RE = re.compile(r"(\d+)\s*행")
_ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def _get_cached_workbooks(xlsx_path: str) -> Tuple[Any, Any]:
    ap = os.path.abspath(xlsx_path)
    mtime = os.path.getmtime(ap)
    key = (ap, mtime)
    with _CACHE_LOCK:
        hit = _WB_CACHE.get(key)
        if hit is not None:
            _WB_CACHE.move_to_end(key)
            return hit

    wb_f, wb_v = load_workbooks_pair(ap)
    with _CACHE_LOCK:
        _WB_CACHE[key] = (wb_f, wb_v)
        _WB_CACHE.move_to_end(key)
        while len(_WB_CACHE) > _MAX_CACHE_WORKBOOKS:
            _, (old_f, old_v) = _WB_CACHE.popitem(last=False)
            try:
                old_f.close()
                old_v.close()
            except Exception:
                pass
    return wb_f, wb_v


def parse_location_cells(location: str) -> List[Tuple[int, int]]:
    """Parse cell coordinates/ranges like 'I45', 'Q4:R12 (18셀)', 'H12 / H28', or '15행'."""
    if not location:
        return []
    coords: List[Tuple[int, int]] = []
    seen: Set[Tuple[int, int]] = set()
    used_spans: List[Tuple[int, int]] = []

    for m in _RANGE_RE.finditer(location):
        used_spans.append(m.span())
        try:
            c1 = column_index_from_string(m.group(1).upper())
            r1 = int(m.group(2))
            c2 = column_index_from_string(m.group(3).upper())
            r2 = int(m.group(4))
        except Exception:
            continue
        r_lo, r_hi = min(r1, r2), max(r1, r2)
        c_lo, c_hi = min(c1, c2), max(c1, c2)
        for r in range(r_lo, min(r_hi, r_lo + 40) + 1):
            for c in range(c_lo, min(c_hi, c_lo + 15) + 1):
                if (r, c) not in seen and len(coords) < 200:
                    seen.add((r, c))
                    coords.append((r, c))

    for m in _CELL_RE.finditer(location):
        if any(s <= m.start() < e for s, e in used_spans):
            continue
        col_s = m.group(1).upper()
        try:
            c = column_index_from_string(col_s)
            r = int(m.group(2))
        except Exception:
            continue
        if 1 <= r <= 1048576 and 1 <= c <= 16384 and (r, c) not in seen:
            seen.add((r, c))
            coords.append((r, c))

    if not coords:
        m_row = _ROW_RE.search(location)
        if m_row:
            r = int(m_row.group(1))
            if r >= 1:
                coords.append((r, 1))
    return coords


def _fmt_cell_value(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-9 and abs(v) < 1e12:
            return f"{int(round(v)):,}"
        s = f"{v:,.4f}".rstrip("0").rstrip(".")
        return s
    if isinstance(v, int):
        return f"{v:,}"
    return str(v).strip()


def _detect_header_row(ws_v: Any, before_row: int, cols: List[int]) -> Optional[int]:
    """Find the most likely table header row above the preview window so column labels stay visible."""
    if before_row <= 2:
        return None
    best_row = None
    best_score = 0
    scan_limit = min(before_row - 1, 14)
    col_set = set(cols)
    row_text_counts: Dict[int, int] = {}
    for (r, c), cell in ws_v._cells.items():
        if 1 <= r <= scan_limit and c in col_set:
            val = cell.value
            if isinstance(val, str) and 1 <= len(val.strip()) <= 24:
                row_text_counts[r] = row_text_counts.get(r, 0) + 1
    for r, cnt in sorted(row_text_counts.items()):
        if cnt >= 3 and cnt >= best_score:
            best_score = cnt
            best_row = r
    return best_row


def extract_excel_preview(
    xlsx_path: str,
    sheet_name: str,
    location: str,
    pad_rows: int = 6,
    pad_cols: int = 5,
) -> Dict[str, Any]:
    """
    Build a structured spreadsheet slice centered around `location` in `sheet_name`.
    Always preserves leading item-name columns and top table header row when helpful.
    """
    if not xlsx_path or not os.path.isfile(xlsx_path):
        raise FileNotFoundError(f"엑셀 파일을 찾을 수 없습니다: {xlsx_path}")

    wb_f, wb_v = _get_cached_workbooks(xlsx_path)

    # Resolve target sheet (exact match -> whitespace/case-insensitive fallback)
    resolved_sheet = None
    if sheet_name in wb_f.sheetnames:
        resolved_sheet = sheet_name
    else:
        norm_target = re.sub(r"\s+", "", (sheet_name or "")).lower()
        for sn in wb_f.sheetnames:
            if re.sub(r"\s+", "", sn).lower() == norm_target:
                resolved_sheet = sn
                break
        if resolved_sheet is None and wb_f.sheetnames:
            resolved_sheet = wb_f.sheetnames[0]

    if not resolved_sheet:
        raise ValueError("표시할 시트를 찾을 수 없습니다.")

    ws_f = wb_f[resolved_sheet]
    ws_v = wb_v[resolved_sheet]
    hidden_rows = get_hidden_rows(ws_f)
    hidden_cols = get_hidden_cols(ws_f)

    targets = parse_location_cells(location)
    target_set = set(targets)

    # Determine sheet populated bounds
    if ws_v._cells:
        sheet_max_r = max(r for r, _ in ws_v._cells.keys())
        sheet_max_c = max(c for _, c in ws_v._cells.keys())
    else:
        sheet_max_r, sheet_max_c = 20, 10

    if targets:
        min_r = min(r for r, _ in targets)
        max_r = max(r for r, _ in targets)
        min_c = min(c for _, c in targets)
        max_c = max(c for _, c in targets)
    else:
        min_r, max_r, min_c, max_c = 1, min(15, sheet_max_r), 1, min(10, sheet_max_c)

    r_lo = max(1, min_r - pad_rows)
    r_hi = min(max(sheet_max_r, max_r), max_r + pad_rows)
    max_rows_cap = 28 if pad_rows <= 6 else 52
    if r_hi - r_lo + 1 > max_rows_cap:
        r_hi = r_lo + max_rows_cap - 1

    c_lo = max(1, min_c - pad_cols)
    c_hi = min(max(sheet_max_c, max_c), max_c + pad_cols)
    max_cols_cap = 14 if pad_cols <= 5 else 22
    if c_hi - c_lo + 1 > max_cols_cap:
        c_hi = c_lo + max_cols_cap - 1

    # Always include leading item-label columns (A~C) if target is far to the right!
    cols: List[int] = []
    col_gap_after: Optional[int] = None
    if c_lo > 4:
        cols.extend([1, 2, 3])
        col_gap_after = 3
    cols.extend(range(c_lo, c_hi + 1))

    # Include detected table header row if window starts further down
    header_row = _detect_header_row(ws_v, r_lo, cols)
    row_nums: List[int] = []
    row_gap_after: Optional[int] = None
    if header_row is not None and header_row < r_lo - 1:
        row_nums.append(header_row)
        row_gap_after = header_row
    row_nums.extend(range(r_lo, r_hi + 1))

    def _build_cell(r: int, c: int) -> Dict[str, Any]:
        cf = ws_f._cells.get((r, c))
        cv = ws_v._cells.get((r, c))
        raw_f = cf.value if cf is not None else None
        raw_v = cv.value if cv is not None else None
        formula = raw_f if isinstance(raw_f, str) and raw_f.startswith("=") else ""
        # Fallback to raw_f if cached value is None and cell isn't a formula
        disp_v = raw_v if raw_v is not None else ("" if formula else raw_f)
        val_str = _fmt_cell_value(disp_v)
        is_err = any(tok in val_str for tok in _ERR_TOKENS) or (isinstance(raw_v, str) and any(tok in raw_v for tok in _ERR_TOKENS))
        is_num = isinstance(disp_v, (int, float)) and not isinstance(disp_v, bool)
        return {
            "col": c,
            "addr": f"{get_column_letter(c)}{r}",
            "val": val_str,
            "formula": formula,
            "is_target": (r, c) in target_set,
            "is_error": is_err,
            "is_num": is_num,
            "is_hidden_col": c in hidden_cols,
        }

    out_rows: List[Dict[str, Any]] = []
    for r in row_nums:
        out_rows.append({
            "row": r,
            "is_header": (r == header_row),
            "is_hidden_row": r in hidden_rows,
            "has_target": any((r, c) in target_set for c in cols),
            "cells": [_build_cell(r, c) for c in cols],
        })

    # Choose initial focused cell for the Excel fx formula bar
    focus_cell = None
    if targets:
        tr, tc = targets[0]
        focus_cell = _build_cell(tr, tc)

    return {
        "ok": True,
        "file_name": os.path.basename(xlsx_path),
        "sheet_name": resolved_sheet,
        "location": location,
        "columns": [
            {"col": c, "letter": get_column_letter(c), "is_hidden": c in hidden_cols}
            for c in cols
        ],
        "col_gap_after": col_gap_after,
        "row_gap_after": row_gap_after,
        "rows": out_rows,
        "target_addrs": [f"{get_column_letter(c)}{r}" for r, c in targets[:24]],
        "focus_cell": focus_cell,
    }
