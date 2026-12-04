import hashlib
import os
import re
from typing import Dict, List, Optional, Tuple
import openpyxl

from .models import ScopeConfig


def _should_skip_path(rel_path: str, filename: str, cfg: ScopeConfig) -> Optional[str]:
    low_rel = rel_path.lower()
    low_fn = filename.lower()
    if low_fn.startswith("~$") or low_fn.startswith("."):
        return "임시파일"
    parts = [p.lower() for p in rel_path.split(os.sep)[:-1]]
    for kw in cfg.exclude_folder_keywords:
        if any(kw.lower() in p for p in parts):
            return f"제외폴더({kw})"
    for kw in cfg.exclude_file_keywords:
        if kw.lower() in low_fn:
            return f"비수량파일({kw})"
    return None


def _select_latest_revisions(file_paths: List[str]) -> Tuple[List[str], List[Tuple[str, str]]]:
    """
    If a folder has multiple versions of the same file (e.g., _rev26, _rev27, _V1, _V2),
    keep only the highest revision by default while reporting older versions as skipped.
    """
    rev_re = re.compile(r"(?:[_\-\s]?(?:rev|v|ver)\.?\s*(\d+))(?=\.[^.]+$)", re.IGNORECASE)
    groups: Dict[Tuple[str, str], List[Tuple[int, str]]] = {}
    ungrouped: List[str] = []

    for fp in file_paths:
        d = os.path.dirname(fp)
        fn = os.path.basename(fp)
        m = rev_re.search(fn)
        if m:
            base = rev_re.sub("", fn).lower()
            rev_num = int(m.group(1))
            groups.setdefault((d.lower(), base), []).append((rev_num, fp))
        else:
            ungrouped.append(fp)

    selected = list(ungrouped)
    skipped_old: List[Tuple[str, str]] = []
    for key, items in groups.items():
        items.sort(key=lambda x: (x[0], os.path.getmtime(x[1])), reverse=True)
        selected.append(items[0][1])
        for rev_num, old_fp in items[1:]:
            skipped_old.append((old_fp, f"구버전(rev/v{rev_num})"))

    selected.sort()
    return selected, skipped_old


def discover_project_files(
    project_dir: str,
    cfg: ScopeConfig,
    dedupe_revisions: bool = True,
) -> Tuple[List[str], List[str], List[Tuple[str, str]]]:
    """Walk project_dir and return (excel_files, cad_files, skipped_files_with_reason)."""
    raw_excels: List[str] = []
    raw_cads: List[str] = []
    skipped: List[Tuple[str, str]] = []

    for dp, dns, fns in os.walk(project_dir):
        # Skip our own output/cache dirs if nested inside
        dns[:] = [d for d in dns if d not in (".qto_cache", "__pycache__", ".git", "output")]
        for fn in fns:
            ext = os.path.splitext(fn)[1].lower()
            if ext not in (".xlsx", ".xlsm", ".xls", ".dwg", ".dxf"):
                continue
            full = os.path.join(dp, fn)
            rel = os.path.relpath(full, project_dir)
            reason = _should_skip_path(rel, fn, cfg)
            if reason:
                skipped.append((full, reason))
                continue
            if ext in (".xlsx", ".xlsm", ".xls"):
                raw_excels.append(full)
            else:
                raw_cads.append(full)

    if dedupe_revisions:
        raw_excels, sk_e = _select_latest_revisions(raw_excels)
        raw_cads, sk_c = _select_latest_revisions(raw_cads)
        skipped.extend(sk_e)
        skipped.extend(sk_c)

    return raw_excels, raw_cads, skipped


def convert_xls_to_xlsx_cache(xls_files: List[str], cache_dir: str) -> Dict[str, str]:
    """
    Convert legacy .xls files into cached .xlsx via Windows Excel COM (win32com),
    so openpyxl can read formulas, Print_Area, hidden rows/cols, and styles identically.
    Returns mapping {original_xls_path: converted_xlsx_path}.
    """
    result: Dict[str, str] = {}
    to_convert: List[Tuple[str, str]] = []
    os.makedirs(cache_dir, exist_ok=True)

    for src in xls_files:
        stat = os.stat(src)
        sig = hashlib.md5(f"{src}|{stat.st_size}|{stat.st_mtime}".encode("utf-8")).hexdigest()[:12]
        dst = os.path.join(cache_dir, f"{os.path.splitext(os.path.basename(src))[0]}_{sig}.xlsx")
        if os.path.exists(dst):
            result[src] = dst
        else:
            to_convert.append((src, dst))

    if not to_convert:
        return result

    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        try:
            for src, dst in to_convert:
                try:
                    wb = excel.Workbooks.Open(os.path.abspath(src), UpdateLinks=0, ReadOnly=True)
                    # 51 = xlOpenXMLWorkbook (.xlsx)
                    wb.SaveAs(os.path.abspath(dst), FileFormat=51)
                    wb.Close(SaveChanges=False)
                    if os.path.exists(dst):
                        result[src] = dst
                except Exception:
                    continue
        finally:
            try:
                excel.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()
    except Exception:
        pass

    return result


def load_workbooks_pair(xlsx_path: str):
    """Load both formula workbook and cached-value workbook using fast single-pass lxml reader."""
    try:
        from .fast_xlsx import load_fast_workbook_pair
        return load_fast_workbook_pair(xlsx_path)
    except Exception:
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
            wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
        return wb_f, wb_v
