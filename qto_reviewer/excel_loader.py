import hashlib
import os
import re
from typing import Dict, List, Optional, Tuple
import openpyxl

from .models import ScopeConfig


def _folder_matches_exclude(part: str, kw_low: str) -> bool:
    if not kw_low:
        return False
    # ASCII keywords like 'old', 'backup': require non-letter boundary so 'Folder'/'Scaffold'/'Hold' are not skipped
    if kw_low.isascii():
        return bool(re.search(rf"(?<![a-z]){re.escape(kw_low)}(?![a-z])", part))
    # Korean '이전': skip archive folders ('이전', '이전버전', '00_이전') without skipping relocation trades ('지장물이전', '관로이전')
    if kw_low == "이전":
        return bool(re.search(r"(?:^|[_\-\s\d])이전(?:[_\-\s]|버전|자료|본|백업|파일|$)", part))
    return kw_low in part


def _should_skip_path(rel_path: str, filename: str, cfg: ScopeConfig) -> Optional[str]:
    low_fn = filename.lower()
    if low_fn.startswith("~$") or low_fn.startswith("."):
        return "임시파일"
    parts = [p.lower() for p in rel_path.split(os.sep)[:-1]]
    for kw in cfg.exclude_folder_keywords:
        kw_low = kw.lower()
        if any(_folder_matches_exclude(p, kw_low) for p in parts):
            return f"제외폴더({kw})"
    for kw in cfg.exclude_file_keywords:
        if kw.lower() in low_fn:
            return f"비수량파일({kw})"
    return None


def _select_latest_revisions(file_paths: List[str]) -> Tuple[List[str], List[Tuple[str, str]]]:
    """
    If a folder has multiple versions of the same file (e.g., _rev26, _rev27, _V1, _V2),
    keep only the highest revision by default while reporting older versions as skipped.
    Requires a separator before rev/v/ver so domain names like '154kV1.xlsx' or 'CCTV1.dwg' are never stripped.
    """
    rev_re = re.compile(r"(?:[_\-\s\.](?:rev|v|ver)\.?\s*(\d+))(?=\.[^.]+$)", re.IGNORECASE)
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

    # Fold unversioned base files into matching revision groups (as rev 0) so base + _rev1 aren't double-counted
    final_ungrouped: List[str] = []
    for fp in ungrouped:
        key = (os.path.dirname(fp).lower(), os.path.basename(fp).lower())
        if key in groups:
            groups[key].append((0, fp))
        else:
            final_ungrouped.append(fp)

    selected = list(final_ungrouped)
    skipped_old: List[Tuple[str, str]] = []
    for key, items in groups.items():
        items.sort(key=lambda x: (x[0], os.path.getmtime(x[1]) if os.path.exists(x[1]) else 0.0), reverse=True)
        selected.append(items[0][1])
        for rev_num, old_fp in items[1:]:
            label = "원본(구버전)" if rev_num == 0 else f"구버전(rev/v{rev_num})"
            skipped_old.append((old_fp, label))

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
        try:
            stat = os.stat(src)
        except OSError:
            continue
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
        excel = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.AskToUpdateLinks = False
            try:
                # 3 = msoAutomationSecurityForceDisable (prevent .xls macros from executing/blocking)
                excel.AutomationSecurity = 3
            except Exception:
                pass
            for src, dst in to_convert:
                wb = None
                try:
                    wb = excel.Workbooks.Open(os.path.abspath(src), UpdateLinks=0, ReadOnly=True)
                    # 51 = xlOpenXMLWorkbook (.xlsx)
                    wb.SaveAs(os.path.abspath(dst), FileFormat=51)
                    if os.path.exists(dst):
                        result[src] = dst
                        # Clean stale older cache conversions for the same .xls filename stem
                        stem = os.path.splitext(os.path.basename(src))[0]
                        stale_pat = re.compile(rf"^{re.escape(stem)}_[0-9a-f]{{12}}\.xlsx$", re.IGNORECASE)
                        dst_base = os.path.basename(dst).lower()
                        for old_fn in os.listdir(cache_dir):
                            if old_fn.lower() != dst_base and stale_pat.match(old_fn):
                                try:
                                    os.remove(os.path.join(cache_dir, old_fn))
                                except OSError:
                                    pass
                except Exception:
                    continue
                finally:
                    if wb is not None:
                        try:
                            wb.Close(SaveChanges=False)
                        except Exception:
                            pass
        finally:
            if excel is not None:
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
