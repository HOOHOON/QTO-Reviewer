import html
import io
import json
import os
import re
import shutil
import socket
import sqlite3
import subprocess
import threading
import time
import urllib.parse
import uuid
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict, List, Optional, Tuple

from .ai_client import AIClient, load_ai_settings, mask_ai_settings, resolve_model, save_ai_settings
from .boq_auditor import classify_boq_and_qto_files
from .cad_engine import find_oda_converter
from .cad_geometry import extract_dxf_geometry_summary, render_dxf_region_svg
from .cross_auditor import list_available_rule_packs
from .excel_preview import clear_preview_cache, extract_excel_preview
from .exporter import (
    export_annotated_excels_com,
    export_revision_order_excel,
    export_standalone_html_report,
    merge_review_decisions,
)
from .models import AuditIssue, RebarRowSummary, ReviewReport, ScopeConfig
from .rule_builder import delete_custom_rule_pack, save_custom_rule_pack
from .runner import (
    _ensure_runs_table,
    load_report_sqlite,
    run_boq_qto_review,
    run_project_review,
    update_report_sqlite,
)
from .updater import (
    apply_release_zip_update,
    get_current_version,
    get_startup_update_status,
    start_startup_update_check_async,
    wait_for_startup_update_status,
)
from .workflow_tools import (
    add_ignore_pattern,
    apply_ignore_patterns_to_report,
    clear_diff_from_report,
    compare_reports,
    delete_ignore_pattern,
    filter_issues_by_scope,
    load_ignore_patterns,
    match_ignore_pattern,
)

WORKSPACE_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTPUT_ROOT = os.path.join(WORKSPACE_ROOT, "output")
CACHE_ROOT = os.path.join(WORKSPACE_ROOT, ".qto_cache")
UPLOAD_ROOT = os.path.join(CACHE_ROOT, "uploads")
HISTORY_DB = os.path.join(CACHE_ROOT, "review_history.db")

# Multi-user isolated session store + shared run cache (for ?run=<id> real-time team collaboration!)
_SESSIONS: Dict[str, Dict[str, Any]] = {}
_SHARED_RUNS: Dict[int, ReviewReport] = {}
_DOWNLOAD_TOKENS: Dict[str, Dict[str, Any]] = {}
_PROGRESS: Dict[str, Dict[str, Any]] = {}
_ACTIVE_WEBVIEW_WINDOW: Any = None
_LAN_SERVER: Optional[ThreadingHTTPServer] = None
_LAN_PORT: int = 0
_LOCK = threading.Lock()
_COM_LOCK = threading.Lock()


def _format_eta(sec: float) -> str:
    s = max(1, int(round(sec)))
    if s < 60:
        return f"약 {s}초 남음"
    m, rem = divmod(s, 60)
    return f"약 {m}분 {rem}초 남음" if rem else f"약 {m}분 남음"


def _set_progress(
    sid: str,
    running: bool,
    stage: str,
    detail: str,
    percent: int,
    started_at: Optional[float] = None,
    step: int = 1,
    trade: str = "",
) -> None:
    now = time.time()
    with _LOCK:
        prev = _PROGRESS.get(sid) or {}
        st_at = started_at if started_at is not None else prev.get("started_at", now)
        _PROGRESS[sid] = {
            "running": running,
            "step": max(1, min(4, int(step))),
            "stage": stage,
            "trade": trade,
            "detail": detail,
            "percent": max(0, min(100, int(percent))),
            "started_at": st_at,
            "elapsed_sec": round(max(0.0, now - st_at), 1),
        }


def _get_progress(sid: str) -> Dict[str, Any]:
    with _LOCK:
        rec = dict(_PROGRESS.get(sid) or {})
    if not rec:
        return {
            "running": False, "step": 1, "stage": "", "trade": "",
            "detail": "", "percent": 0, "elapsed_sec": 0.0, "eta_text": "",
        }
    elapsed = round(max(0.0, time.time() - rec["started_at"]), 1) if (rec.get("running") and rec.get("started_at")) else rec.get("elapsed_sec", 0.0)
    rec["elapsed_sec"] = elapsed
    pct = rec.get("percent", 0)
    if not rec.get("running"):
        rec["eta_text"] = "완료" if pct >= 100 else ""
    elif pct >= 93:
        rec["eta_text"] = "곧 완료됩니다"
    elif pct >= 8 and elapsed >= 1.2:
        rem = elapsed * (100.0 - pct) / max(float(pct), 1.0)
        rec["eta_text"] = _format_eta(rem)
    else:
        rec["eta_text"] = "남은 시간 계산 중..."
    return rec


def _ensure_lan_server_running() -> int:
    """Start an on-demand 0.0.0.0 LAN listener sharing the same in-memory runs & DB (zero .bat needed!)."""
    global _LAN_SERVER, _LAN_PORT
    with _LOCK:
        if _LAN_SERVER is not None and _LAN_PORT > 0:
            return _LAN_PORT
        srv = None
        for p in (8766, 8767, 8768, 0):
            try:
                srv = ThreadingHTTPServer(("0.0.0.0", p), WorkbenchHandler)
                break
            except OSError:
                continue
        if srv is None:
            raise RuntimeError("사내 협업 서버 포트를 열 수 없습니다.")
        _LAN_SERVER = srv
        _LAN_PORT = int(srv.server_address[1])
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        return _LAN_PORT


def _stop_lan_server() -> None:
    global _LAN_SERVER, _LAN_PORT
    with _LOCK:
        srv = _LAN_SERVER
        _LAN_SERVER = None
        _LAN_PORT = 0
    if srv is not None:
        try:
            srv.shutdown()
            srv.server_close()
        except Exception:
            pass


def _pick_folder_native() -> str:
    """
    Pick a folder natively on Windows WITHOUT requiring tkinter (which is absent in Embeddable Python!).
    Order:
      1) Active pywebview native Windows Explorer folder dialog (modern Vista-style)
      2) tkinter filedialog (when running in standard Python browser mode)
      3) PowerShell WinForms FolderBrowserDialog (built into every Windows 10/11 PC)
    """
    if _ACTIVE_WEBVIEW_WINDOW is not None:
        try:
            import webview

            dialog_type = getattr(getattr(webview, "FileDialog", None), "FOLDER", getattr(webview, "FOLDER_DIALOG", 20))
            picked = _ACTIVE_WEBVIEW_WINDOW.create_file_dialog(dialog_type)
            if isinstance(picked, (list, tuple)) and picked:
                return str(picked[0])
            if isinstance(picked, str) and picked:
                return picked
            return ""
        except Exception:
            pass

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        picked = filedialog.askdirectory(title="검토할 프로젝트 폴더 선택")
        root.destroy()
        return picked or ""
    except Exception:
        pass

    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$d = New-Object System.Windows.Forms.FolderBrowserDialog; "
        "$d.Description = '검토할 프로젝트 폴더 선택'; "
        "$d.ShowNewFolderButton = $false; "
        "if ($d.ShowDialog() -eq 'OK') { [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; Write-Output $d.SelectedPath }"
    )
    cp = subprocess.run(
        ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="ignore",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=120,
    )
    return (cp.stdout or "").strip()


def _pick_zip_native() -> str:
    """Pick a local .zip file natively WITHOUT reading hundreds of MB into browser RAM."""
    if _ACTIVE_WEBVIEW_WINDOW is not None:
        try:
            import webview

            dialog_type = getattr(getattr(webview, "FileDialog", None), "OPEN", getattr(webview, "OPEN_DIALOG", 10))
            picked = _ACTIVE_WEBVIEW_WINDOW.create_file_dialog(
                dialog_type, allow_multiple=False, file_types=("ZIP 압축파일 (*.zip)",)
            )
            if isinstance(picked, (list, tuple)) and picked:
                return str(picked[0])
            if isinstance(picked, str) and picked:
                return picked
            return ""
        except Exception:
            pass

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        picked = filedialog.askopenfilename(
            title="검토할 ZIP 파일 선택",
            filetypes=[("ZIP 압축파일", "*.zip"), ("모든 파일", "*.*")],
        )
        root.destroy()
        return picked or ""
    except Exception:
        pass

    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$d = New-Object System.Windows.Forms.OpenFileDialog; "
        "$d.Title = '검토할 ZIP 파일 선택'; "
        "$d.Filter = 'ZIP 파일 (*.zip)|*.zip|모든 파일 (*.*)|*.*'; "
        "if ($d.ShowDialog() -eq 'OK') { [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; Write-Output $d.FileName }"
    )
    cp = subprocess.run(
        ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="ignore",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=120,
    )
    return (cp.stdout or "").strip()


def _pick_excel_files_native(title: str = "엑셀 파일 선택") -> List[str]:
    """Pick one or more local Excel files (.xlsx/.xlsm/.xls) natively on Windows."""
    if _ACTIVE_WEBVIEW_WINDOW is not None:
        try:
            import webview

            dialog_type = getattr(getattr(webview, "FileDialog", None), "OPEN", getattr(webview, "OPEN_DIALOG", 10))
            picked = _ACTIVE_WEBVIEW_WINDOW.create_file_dialog(
                dialog_type, allow_multiple=True, file_types=("Excel 파일 (*.xlsx;*.xlsm;*.xls)",)
            )
            if isinstance(picked, (list, tuple)):
                return [str(p) for p in picked if p]
            if isinstance(picked, str) and picked:
                return [picked]
            return []
        except Exception:
            pass

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        picked = filedialog.askopenfilenames(
            title=title,
            filetypes=[("Excel 파일", "*.xlsx *.xlsm *.xls"), ("모든 파일", "*.*")],
        )
        root.destroy()
        return list(picked) if picked else []
    except Exception:
        pass

    safe_t = re.sub(r"[\x00-\x1f'\"`$]", "", title or "엑셀 파일 선택")
    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$d = New-Object System.Windows.Forms.OpenFileDialog; "
        f"$d.Title = '{safe_t}'; "
        "$d.Multiselect = $true; "
        "$d.Filter = 'Excel 파일 (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|모든 파일 (*.*)|*.*'; "
        "if ($d.ShowDialog() -eq 'OK') { [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $d.FileNames | ForEach-Object { Write-Output $_ } }"
    )
    cp = subprocess.run(
        ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="ignore",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=120,
    )
    return [ln.strip() for ln in (cp.stdout or "").splitlines() if ln.strip()]


def _pick_save_qto_native(default_filename: str) -> str:
    """Open native Windows Save File dialog for saving a .qto.json review snapshot."""
    if _ACTIVE_WEBVIEW_WINDOW is not None:
        try:
            import webview

            dialog_type = getattr(getattr(webview, "FileDialog", None), "SAVE", getattr(webview, "SAVE_DIALOG", 30))
            picked = _ACTIVE_WEBVIEW_WINDOW.create_file_dialog(
                dialog_type,
                save_filename=default_filename,
                file_types=("QTO 검토 저장파일 (*.qto.json)",),
            )
            if isinstance(picked, (list, tuple)) and picked:
                return str(picked[0])
            if isinstance(picked, str) and picked:
                return picked
            return ""
        except Exception:
            pass

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        picked = filedialog.asksaveasfilename(
            title="검토사항 저장 위치 선택",
            initialfile=default_filename,
            defaultextension=".qto.json",
            filetypes=[("QTO 검토 저장파일", "*.qto.json"), ("JSON 파일", "*.json")],
        )
        root.destroy()
        return picked or ""
    except Exception:
        pass

    safe_def = re.sub(r"[\x00-\x1f'\"`\$\u2018\u2019\u201a\u201b\u201c\u201d]", "", default_filename or "")
    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$d = New-Object System.Windows.Forms.SaveFileDialog; "
        "$d.Title = '검토사항 저장 위치 선택'; "
        f"$d.FileName = '{safe_def}'; "
        "$d.Filter = 'QTO 검토 저장파일 (*.qto.json)|*.qto.json|모든 파일 (*.*)|*.*'; "
        "if ($d.ShowDialog() -eq 'OK') { [Console]::OutputEncoding=[System.Text.Encoding]::UTF8; Write-Output $d.FileName }"
    )
    cp = subprocess.run(
        ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="ignore",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=120,
    )
    return (cp.stdout or "").strip()


def _check_excel_com_available() -> bool:
    try:
        import win32com.client  # noqa: F401
        return True
    except Exception:
        return False


def _get_local_lan_ip() -> str:
    s = None
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        return s.getsockname()[0]
    except Exception:
        try:
            ip = socket.gethostbyname(socket.gethostname())
            if ip and not ip.startswith("127."):
                return ip
        except Exception:
            pass
        return "127.0.0.1"
    finally:
        if s is not None:
            try:
                s.close()
            except Exception:
                pass


def _safe_file_stem(name: str, fallback: str = "project") -> str:
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(name or "")).strip(" .")
    return s[:80] or fallback


def _cleanup_old_sessions(max_age_sec: int = 86400) -> None:
    now = time.time()
    with _LOCK:
        stale = [sid for sid, rec in _SESSIONS.items() if now - rec.get("updated", 0) > max_age_sec]
        for sid in stale:
            _SESSIONS.pop(sid, None)
        stale_prog = [
            sid for sid, rec in _PROGRESS.items()
            if (not rec.get("running")) and (now - rec.get("updated", 0) > max_age_sec)
        ]
        for sid in stale_prog:
            _PROGRESS.pop(sid, None)
        stale_tok = [tok for tok, rec in _DOWNLOAD_TOKENS.items() if now - rec.get("created", 0) > 3600]
        for tok in stale_tok:
            _DOWNLOAD_TOKENS.pop(tok, None)


def _register_download(file_path: str, download_name: str) -> str:
    tok = uuid.uuid4().hex[:16]
    with _LOCK:
        _DOWNLOAD_TOKENS[tok] = {"path": file_path, "name": download_name, "created": time.time()}
    return f"/api/download?token={tok}"


def _report_from_dict(d: Dict[str, Any]) -> ReviewReport:
    # Tolerate older saved JSONs missing v2.1 fields
    issue_fields = set(AuditIssue.__dataclass_fields__.keys())
    tbl_fields = set(RebarRowSummary.__dataclass_fields__.keys())
    issues = [AuditIssue(**{k: v for k, v in it.items() if k in issue_fields}) for it in d.get("issues", [])]
    tables = [RebarRowSummary(**{k: v for k, v in tb.items() if k in tbl_fields}) for tb in d.get("cad_material_tables", [])]
    return ReviewReport(
        project_dir=d.get("project_dir", ""),
        project_name=d.get("project_name", ""),
        rule_packs=d.get("rule_packs", []),
        review_mode=d.get("review_mode", "qto_cad") or "qto_cad",
        audited_excel_files=d.get("audited_excel_files", []),
        audited_cad_files=d.get("audited_cad_files", []),
        skipped_files=d.get("skipped_files", []),
        stats=d.get("stats", {}),
        issues=issues,
        cad_material_tables=tables,
        ratio_checks=d.get("ratio_checks", []),
        quantity_analysis=d.get("quantity_analysis", {}),
        boq_analysis=d.get("boq_analysis", {}),
    )


def _win_long_path(p: str) -> str:
    if os.name == "nt":
        ap = os.path.abspath(p)
        if len(ap) >= 240 and not ap.startswith("\\\\?\\"):
            return "\\\\?\\" + ap
    return p


def _dir_stats(path: str) -> Dict[str, Any]:
    total_bytes = 0
    total_files = 0
    if os.path.isdir(path):
        for root, _, files in os.walk(path):
            for fn in files:
                fp = os.path.join(root, fn)
                try:
                    total_bytes += os.path.getsize(_win_long_path(fp))
                    total_files += 1
                except Exception:
                    pass
    return {"bytes": total_bytes, "mb": round(total_bytes / (1024.0 * 1024.0), 2), "files": total_files}


def _get_cache_status() -> Dict[str, Any]:
    targets = {
        "dxf": ("ODA 변환 도면 캐시 (DXF)", os.path.join(CACHE_ROOT, "dxf_converted")),
        "xls": ("구버전 엑셀 변환 캐시 (.xls→.xlsx)", os.path.join(CACHE_ROOT, "xls_converted")),
        "uploads": ("ZIP 검토 임시 해제 파일", UPLOAD_ROOT),
    }
    items = []
    tot_b = 0
    tot_f = 0
    for key, (label, dpath) in targets.items():
        st = _dir_stats(dpath)
        tot_b += st["bytes"]
        tot_f += st["files"]
        items.append({"key": key, "label": label, "bytes": st["bytes"], "mb": st["mb"], "files": st["files"]})
    return {
        "items": items,
        "total_bytes": tot_b,
        "total_mb": round(tot_b / (1024.0 * 1024.0), 2),
        "total_files": tot_f,
    }


def _clear_cache_targets(selected_keys: List[str]) -> Dict[str, Any]:
    """
    Safely delete ONLY whitelisted temp cache folders inside .qto_cache/.
    NEVER touches review_history.db, ai_settings.json, output/, custom rules, or original files.
    """
    allowed = {
        "dxf": os.path.join(CACHE_ROOT, "dxf_converted"),
        "xls": os.path.join(CACHE_ROOT, "xls_converted"),
        "uploads": UPLOAD_ROOT,
    }
    before = _get_cache_status()
    removed_files = 0
    freed_bytes = 0
    skipped_locked = 0

    for key in selected_keys:
        dpath = allowed.get(key)
        if not dpath or not os.path.isdir(dpath):
            continue
        # Walk bottom-up to delete files and empty subdirectories safely
        for root, dirs, files in os.walk(dpath, topdown=False):
            for fn in files:
                fp = _win_long_path(os.path.join(root, fn))
                try:
                    sz = os.path.getsize(fp)
                    os.remove(fp)
                    removed_files += 1
                    freed_bytes += sz
                except Exception:
                    skipped_locked += 1
            for dn in dirs:
                dp = _win_long_path(os.path.join(root, dn))
                try:
                    os.rmdir(dp)
                except Exception:
                    pass

    after = _get_cache_status()
    return {
        "ok": True,
        "removed_files": removed_files,
        "freed_mb": round(freed_bytes / (1024.0 * 1024.0), 2),
        "skipped_locked": skipped_locked,
        "before_mb": before["total_mb"],
        "status": after,
    }


def _safe_extract_zip_file(zip_src: Any, dest_dir: str, progress_cb: Optional[Any] = None) -> str:
    """
    Safely extract a ZIP (from disk path or file-like object) with:
      - Korean CP949/UTF-8 filename decoding
      - Zip-Slip path traversal protection
      - Windows >260 char long-path support (important for nested 도면/수량 folders!)
      - Multi-root folder preservation (e.g. 도면/ + 수량/ at root of ZIP)
    """
    os.makedirs(dest_dir, exist_ok=True)
    dest_abs = os.path.abspath(dest_dir)
    with zipfile.ZipFile(zip_src) as zf:
        infos = [i for i in zf.infolist() if not i.is_dir()]
        total = max(len(infos), 1)
        for idx, info in enumerate(infos, 1):
            raw_name = info.filename
            if not (info.flag_bits & 0x800):
                try:
                    raw_name = raw_name.encode("cp437").decode("cp949")
                except Exception:
                    pass
            norm = os.path.normpath(raw_name).lstrip("\\/")
            if (
                not norm
                or norm.startswith("..")
                or os.path.isabs(norm)
                or (os.name == "nt" and ":" in norm)
                or "__MACOSX" in norm.split(os.sep)
            ):
                continue
            target_path = os.path.abspath(os.path.join(dest_abs, norm))
            try:
                if os.path.commonpath([dest_abs, target_path]) != dest_abs:
                    continue
            except ValueError:
                continue
            try:
                os.makedirs(_win_long_path(os.path.dirname(target_path)), exist_ok=True)
                with zf.open(info) as src, open(_win_long_path(target_path), "wb") as dst:
                    shutil.copyfileobj(src, dst, length=1024 * 1024)
            except Exception:
                continue
            if progress_cb and (idx == 1 or idx == total or idx % 5 == 0):
                try:
                    progress_cb(idx, total, os.path.basename(norm))
                except Exception:
                    pass
    entries = [e for e in os.listdir(dest_dir) if not e.startswith("__MACOSX")]
    if len(entries) == 1 and os.path.isdir(os.path.join(dest_dir, entries[0])):
        return os.path.join(dest_dir, entries[0])
    return dest_dir


def _resolve_excel_paths_for_issue(rep: ReviewReport, it: AuditIssue) -> Tuple[Optional[str], Optional[str]]:
    """
    Resolve (readable_xlsx_path, original_file_path) for an Excel-related issue.
    Handles .xlsx/.xlsm directly and legacy .xls via cached converted .xlsx.
    """
    orig = None
    if it.file_path and os.path.isfile(_win_long_path(it.file_path)):
        orig = it.file_path
    else:
        for p in rep.audited_excel_files:
            if os.path.basename(p) == it.file_name and os.path.isfile(_win_long_path(p)):
                orig = p
                break
        if orig is None and rep.project_dir and os.path.isdir(rep.project_dir):
            cand = os.path.join(rep.project_dir, it.file_name)
            if os.path.isfile(_win_long_path(cand)):
                orig = cand

    readable = orig
    if orig and orig.lower().endswith(".xls"):
        xls_map_path = (rep.stats or {}).get("xls_map_by_path", {})
        xls_map = (rep.stats or {}).get("xls_map", {})
        mapped = xls_map_path.get(orig) or xls_map.get(os.path.basename(orig))
        if mapped and os.path.isfile(_win_long_path(mapped)):
            readable = mapped
        else:
            # Match exact <stem>_<12hex>.xlsx inside .qto_cache/xls_converted to prevent prefix collisions
            xls_cache = os.path.join(CACHE_ROOT, "xls_converted")
            stem = os.path.splitext(os.path.basename(orig))[0]
            pat = re.compile(rf"^{re.escape(stem)}_[0-9a-f]{{12}}\.xlsx$", re.IGNORECASE)
            if os.path.isdir(xls_cache):
                cands = []
                for fn in os.listdir(xls_cache):
                    if pat.match(fn):
                        fp = os.path.join(xls_cache, fn)
                        try:
                            mt = os.path.getmtime(fp)
                        except OSError:
                            mt = 0.0
                        cands.append((mt, fp))
                if cands:
                    cands.sort(key=lambda x: x[0], reverse=True)
                    readable = cands[0][1]
    return readable, orig


def _safe_extract_zip(zip_bytes: bytes, dest_dir: str) -> str:
    return _safe_extract_zip_file(io.BytesIO(zip_bytes), dest_dir)


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>수량산출서 자동검토 워크벤치 (QTO Reviewer)</title>
<style>
  :root {
    --bg: #f4f6fa; --card: #ffffff; --border: #dce2ec; --primary: #1f4e78; --primary-h: #163a5a;
    --red: #c0392b; --red-bg: #fdecea; --amber: #9c6500; --amber-bg: #fff5d6;
    --blue: #1f5f99; --blue-bg: #e7f1fb; --green: #1e7e34; --green-bg: #e6f4ea;
    --purple: #6d28d9; --teal: #0f766e;
    --text: #1f2937; --muted: #6b7280;
  }
  * { box-sizing: border-box; font-family: "Malgun Gothic", "맑은 고딕", system-ui, sans-serif; }
  body { margin: 0; background: var(--bg); color: var(--text); height: 100vh; display: flex; flex-direction: column; }
  .update-banner { display: none; background: linear-gradient(90deg, #0f766e, #1f4e78); color: #fff; padding: 7px 20px; font-size: 12.5px; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap; }
  .update-banner.show { display: flex; }
  header { background: var(--primary); color: #fff; padding: 9px 18px; display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap; }
  header h1 { margin: 0; font-size: 15.5px; letter-spacing: -0.3px; }
  header .sub { font-size: 11px; opacity: 0.85; margin-top: 2px; }
  .hdr-right { display: flex; align-items: center; gap: 7px; flex-wrap: wrap; }
  .env-pill { font-size: 11px; padding: 3px 8px; border-radius: 12px; background: rgba(255,255,255,0.16); }
  .env-pill.ok { background: rgba(34,197,94,0.28); }
  .env-pill.warn { background: rgba(245,158,11,0.32); }
  .user-input { width: 104px; padding: 4px 8px; border-radius: 6px; border: 1px solid rgba(255,255,255,0.35); background: rgba(255,255,255,0.14); color: #fff; font-size: 12px; }
  .user-input::placeholder { color: rgba(255,255,255,0.7); }
  .toolbar { background: var(--card); border-bottom: 1px solid var(--border); padding: 8px 18px; display: flex; flex-wrap: wrap; gap: 7px; align-items: center; }
  .toolbar label { font-size: 12px; color: var(--muted); font-weight: 600; display: flex; align-items: center; gap: 4px; }
  .toolbar select, .toolbar input[type=text] { padding: 5px 8px; border: 1px solid var(--border); border-radius: 6px; font-size: 12px; }
  .toolbar input[type=text] { width: 255px; }
  .pack-group { display: flex; gap: 7px; align-items: center; padding: 3px 8px; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px; }
  .btn { padding: 6px 11px; border: none; border-radius: 6px; font-size: 12px; font-weight: 600; cursor: pointer; transition: 0.15s; white-space: nowrap; }
  .btn-primary { background: var(--primary); color: #fff; }
  .btn-primary:hover { background: var(--primary-h); }
  .btn-primary:disabled { opacity: 0.5; cursor: not-allowed; }
  .btn-green { background: var(--green); color: #fff; }
  .btn-green:hover { background: #166027; }
  .btn-teal { background: var(--teal); color: #fff; }
  .btn-teal:hover { background: #115e59; }
  .btn-purple { background: var(--purple); color: #fff; }
  .btn-purple:hover { background: #5b21b6; }
  .btn-outline { background: #fff; color: var(--primary); border: 1px solid var(--primary); }
  .btn-outline:hover { background: #eef4fa; }
  .btn-ghost { background: rgba(255,255,255,0.14); color: #fff; border: 1px solid rgba(255,255,255,0.3); }
  .btn-ghost:hover { background: rgba(255,255,255,0.26); }
  .kpi-bar { display: flex; gap: 7px; padding: 7px 18px; background: #eef2f7; border-bottom: 1px solid var(--border); align-items: center; flex-wrap: wrap; }
  .kpi { background: var(--card); border: 1px solid var(--border); border-radius: 8px; padding: 4px 11px; min-width: 84px; }
  .kpi.clickable { cursor: pointer; transition: 0.12s; user-select: none; }
  .kpi.clickable:hover { border-color: #94a3b8; transform: translateY(-1px); box-shadow: 0 2px 6px rgba(15,23,42,0.08); }
  .kpi.err.active-filter { background: #fef2f2; border-color: #dc2626; box-shadow: 0 0 0 2px rgba(220,38,38,0.2); }
  .kpi.warn.active-filter { background: #fffbeb; border-color: #d97706; box-shadow: 0 0 0 2px rgba(217,119,6,0.2); }
  .export-wrap { position: relative; display: inline-flex; }
  .export-menu { display: none; position: absolute; right: 0; top: calc(100% + 5px); z-index: 60; background: #fff; border: 1px solid #cbd5e1; border-radius: 10px; box-shadow: 0 12px 32px rgba(15,23,42,0.18); padding: 10px; width: 245px; flex-direction: column; gap: 7px; }
  .export-menu.open { display: flex; }
  .export-menu-lbl { font-size: 11px; font-weight: 700; color: #475569; margin-bottom: -3px; }
  .export-menu select { width: 100%; padding: 5px 7px; border: 1px solid #93c5fd; background: #eff6ff; color: #1e3a8a; border-radius: 6px; font-size: 12px; font-weight: 600; }
  .export-menu .btn { width: 100%; text-align: left; }
  .sync-split { display: inline-flex; border: 1px solid var(--primary); border-radius: 6px; overflow: hidden; background: #fff; }
  .sync-split button { border: none; background: transparent; padding: 4px 8px; font-size: 11.5px; font-weight: 600; color: var(--primary); cursor: pointer; }
  .sync-split button:hover { background: #eef4fa; }
  .sync-split .sync-auto-seg { border-left: 1px solid #cbd5e1; color: #64748b; padding: 4px 7px; }
  .sync-split.auto-on { border-color: #16a34a; background: #f0fdf4; }
  .sync-split.auto-on button { color: #166534; }
  .sync-split.auto-on .sync-auto-seg { background: #dcfce7; border-left-color: #86efac; color: #15803d; font-weight: 700; }
  .kpi .k-lbl { font-size: 10.5px; color: var(--muted); }
  .kpi .k-val { font-size: 15px; font-weight: 700; }
  .kpi.err .k-val { color: var(--red); }
  .kpi.warn .k-val { color: var(--amber); }
  .kpi.ok .k-val { color: var(--green); }
  .kpi-actions { margin-left: auto; display: flex; gap: 5px; align-items: center; flex-wrap: wrap; }
  .tabs { display: flex; gap: 4px; padding: 6px 18px 0; background: var(--bg); align-items: center; }
  .tab { padding: 6px 14px; border: 1px solid var(--border); border-bottom: none; border-radius: 8px 8px 0 0; background: #e8edf4; cursor: pointer; font-size: 12px; font-weight: 600; color: var(--muted); }
  .tab.active { background: var(--card); color: var(--primary); }
  .collab-bar { margin-left: auto; display: flex; gap: 6px; align-items: center; padding-bottom: 4px; }
  .main { flex: 1; display: flex; overflow: hidden; padding: 0 18px 10px; gap: 10px; }
  .pane-left { width: 49%; background: var(--card); border: 1px solid var(--border); border-radius: 0 8px 8px 8px; display: flex; flex-direction: column; overflow: hidden; }
  .pane-right { flex: 1; background: var(--card); border: 1px solid var(--border); border-radius: 8px; padding: 13px; overflow-y: auto; }
  .pane-full { flex: 1; background: var(--card); border: 1px solid var(--border); border-radius: 0 8px 8px 8px; overflow: hidden; padding: 10px; display: none; gap: 10px; }
  .cad-table-wrap { flex: 1; overflow: auto; min-width: 0; }
  .cad-drawer { width: 45%; min-width: 400px; display: none; flex-direction: column; border-left: 1px solid var(--border); padding-left: 10px; overflow: hidden; }
  .cad-drawer.open { display: flex; }
  .svg-ctrl { display: flex; align-items: center; justify-content: space-between; gap: 6px; margin-bottom: 6px; flex-wrap: wrap; }
  .svg-ctrl-btns { display: flex; align-items: center; gap: 4px; }
  .svg-ctrl-btns button { padding: 3px 8px; font-size: 11px; border: 1px solid #cbd5e1; background: #fff; color: #1e293b; border-radius: 5px; cursor: pointer; font-weight: 700; }
  .svg-ctrl-btns button:hover { background: #e0f2fe; border-color: #38bdf8; color: #0369a1; }
  .svg-viewport { position: relative; width: 100%; height: 340px; overflow: hidden; border: 1px solid #cbd5e1; border-radius: 6px; background: #0f172a; cursor: grab; user-select: none; }
  .cad-drawer .svg-viewport { flex: 1; height: auto; min-height: 360px; }
  .svg-viewport.dragging { cursor: grabbing; }
  .svg-stage { width: 100%; height: 100%; transform-origin: 0 0; display: flex; align-items: center; justify-content: center; }
  .svg-stage svg { max-width: 100%; max-height: 100%; width: 100%; height: auto; pointer-events: none; display: block; }
  .cad-modal-box { background: #fff; border-radius: 12px; width: 92vw; height: 88vh; max-width: 1600px; padding: 14px 16px; display: flex; flex-direction: column; box-shadow: 0 24px 60px rgba(0,0,0,0.45); }
  .cad-modal-box .svg-viewport { flex: 1; height: auto; }
  tr.cad-row { cursor: pointer; }
  tr.cad-row:hover { background: #f5f9ff; }
  tr.cad-row.selected { background: #dbeafe; }
  .xl-box { margin-top: 10px; border: 1px solid #bbf7d0; border-radius: 8px; padding: 8px; background: #f8fafc; }
  .xl-fxbar { display: flex; align-items: center; gap: 6px; background: #fff; border: 1px solid #cbd5e1; border-radius: 5px; padding: 4px 8px; margin-bottom: 6px; font-size: 11.5px; font-family: Consolas, "Malgun Gothic", monospace; }
  .xl-fxaddr { font-weight: 700; color: #166534; background: #dcfce7; padding: 1px 7px; border-radius: 4px; min-width: 44px; text-align: center; }
  .xl-fxtag { color: #64748b; font-style: italic; font-weight: 700; }
  .xl-fxexpr { flex: 1; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; color: #0f172a; }
  .xl-grid-wrap { overflow: auto; max-height: 310px; border: 1px solid #cbd5e1; border-radius: 5px; background: #fff; }
  .cad-modal-box .xl-grid-wrap { flex: 1; max-height: none; }
  table.xl-grid { border-collapse: collapse; font-size: 11.5px; width: max-content; min-width: 100%; }
  table.xl-grid th { position: sticky; top: 0; z-index: 2; background: #e2e8f0; color: #334155; border: 1px solid #cbd5e1; padding: 3px 7px; text-align: center; font-weight: 700; font-size: 11px; }
  table.xl-grid th.xl-hid-hdr { background: #fef3c7; color: #92400e; border-style: dashed; }
  table.xl-grid td { border: 1px solid #e2e8f0; padding: 3px 7px; max-width: 210px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; cursor: pointer; }
  table.xl-grid td.xl-rnum { position: sticky; left: 0; z-index: 1; background: #f1f5f9; color: #475569; font-weight: 700; text-align: right; min-width: 38px; cursor: default; border-right: 1px solid #cbd5e1; }
  table.xl-grid tr.xl-hdr-row td { background: #eff6ff; font-weight: 700; color: #1e3a8a; border-bottom: 2px solid #93c5fd; }
  table.xl-grid tr.xl-hid-row td { background: #fffbeb; color: #92400e; }
  table.xl-grid tr.xl-hid-row td.xl-rnum { background: #fef3c7; color: #92400e; }
  table.xl-grid td.xl-hid-col { background: #fffbeb; }
  table.xl-grid td.xl-num { text-align: right; font-variant-numeric: tabular-nums; }
  table.xl-grid td.xl-err { color: #b91c1c; font-weight: 700; background: #fef2f2; }
  table.xl-grid td.xl-target { background: #fee2e2 !important; color: #991b1b !important; font-weight: 700; outline: 2px solid #dc2626; outline-offset: -2px; }
  table.xl-grid td.xl-selected { box-shadow: inset 0 0 0 2px #16a34a; }
  table.xl-grid td.xl-gap, table.xl-grid th.xl-gap { background: #f1f5f9; color: #94a3b8; text-align: center; padding: 2px 5px; font-weight: 700; }
  .filter-bar { padding: 7px 9px; border-bottom: 1px solid var(--border); display: flex; gap: 6px; flex-wrap: wrap; align-items: center; background: #fafbfd; }
  .filter-bar select, .filter-bar input { padding: 4px 7px; font-size: 12px; border: 1px solid var(--border); border-radius: 5px; }
  .st-filter-row { padding: 5px 9px; border-bottom: 1px solid var(--border); display: flex; gap: 5px; flex-wrap: wrap; align-items: center; background: #f8fafc; }
  .st-chip { display: inline-flex; align-items: center; gap: 4px; padding: 3px 9px; border-radius: 99px; border: 1px solid #cbd5e1; background: #fff; color: #475569; font-size: 11.5px; font-weight: 600; cursor: pointer; transition: 0.12s; }
  .st-chip:hover { background: #eef4fa; border-color: #93c5fd; color: #1e3a8a; }
  .st-chip.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .st-chip .cnt { font-size: 10.5px; padding: 0 5px; border-radius: 99px; background: rgba(15,23,42,0.08); }
  .st-chip.active .cnt { background: rgba(255,255,255,0.22); color: #fff; }
  .row-st-group { display: inline-flex; gap: 3px; align-items: center; flex-wrap: nowrap; }
  .row-st-btn { padding: 2px 5px; border-radius: 4px; border: 1px solid #cbd5e1; background: #fff; color: #64748b; font-size: 10.5px; font-weight: 700; cursor: pointer; line-height: 1.25; transition: 0.1s; white-space: nowrap; }
  .row-st-btn:hover { border-color: #94a3b8; color: #1e293b; background: #f1f5f9; }
  .row-st-btn.act-req { background: #dc2626; border-color: #dc2626; color: #fff; }
  .row-st-btn.act-done { background: #16a34a; border-color: #16a34a; color: #fff; }
  .row-st-btn.act-excl { background: #64748b; border-color: #64748b; color: #fff; }
  .detail-quickbar { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; margin-top: 8px; padding: 7px 10px; background: #f8fafc; border: 1px solid var(--border); border-radius: 8px; }
  .status-pills { display: flex; gap: 5px; flex-wrap: wrap; align-items: center; }
  .st-btn { padding: 5px 10px; border-radius: 6px; border: 1px solid #cbd5e1; background: #fff; color: #334155; font-size: 12px; font-weight: 700; cursor: pointer; transition: 0.12s; }
  .st-btn:hover { background: #f1f5f9; border-color: #94a3b8; }
  .st-btn.active.st-pending { background: #e2e8f0; border-color: #64748b; color: #1e293b; box-shadow: inset 0 0 0 1px #64748b; }
  .st-btn.active.st-req { background: #dc2626; border-color: #b91c1c; color: #fff; }
  .st-btn.active.st-done { background: #16a34a; border-color: #15803d; color: #fff; }
  .st-btn.active.st-excl { background: #475569; border-color: #334155; color: #fff; }
  tr.issue-row.done-row { background: #f7fdf9; }
  tr.issue-row.done-row.selected { background: #dcfce7; }
  .mode-bar { padding: 6px 9px; border-bottom: 1px solid var(--border); display: flex; gap: 6px; flex-wrap: wrap; align-items: center; justify-content: space-between; background: #f1f5f9; }
  .seg-group { display: inline-flex; background: #e2e8f0; border-radius: 7px; padding: 2px; gap: 2px; }
  .seg-btn { padding: 3px 8px; border: none; border-radius: 5px; background: transparent; color: #475569; font-size: 11.5px; font-weight: 700; cursor: pointer; transition: 0.12s; white-space: nowrap; }
  .seg-btn.active { background: #fff; color: var(--primary); box-shadow: 0 1px 2px rgba(15,23,42,0.12); }
  .core-toggle { padding: 3px 9px; border-radius: 99px; border: 1px solid #93c5fd; background: #eff6ff; color: #1d4ed8; font-size: 11.5px; font-weight: 700; cursor: pointer; white-space: nowrap; }
  .core-toggle.all-mode { background: #fff; border-color: #cbd5e1; color: #475569; }
  .mini-prog { display: flex; align-items: center; gap: 6px; font-size: 11px; font-weight: 700; color: #334155; white-space: nowrap; }
  .mini-prog-track { width: 66px; height: 6px; background: #cbd5e1; border-radius: 99px; overflow: hidden; }
  .mini-prog-fill { height: 100%; width: 0%; background: #16a34a; border-radius: 99px; transition: width 0.2s; }
  .diff-banner { display: none; padding: 7px 10px; background: #fffbeb; border-bottom: 1px solid #fde68a; font-size: 11.5px; }
  .diff-banner.show { display: block; }
  .diff-top { display: flex; align-items: center; justify-content: space-between; gap: 6px; flex-wrap: wrap; margin-bottom: 5px; }
  .diff-chips { display: flex; gap: 4px; flex-wrap: wrap; align-items: center; }
  .diff-chip { padding: 2px 8px; border-radius: 99px; border: 1px solid #f59e0b; background: #fff; color: #92400e; font-size: 11px; font-weight: 700; cursor: pointer; }
  .diff-chip.active { background: #d97706; color: #fff; border-color: #b45309; }
  .diff-tag { display: inline-block; padding: 1px 5px; border-radius: 4px; font-size: 10px; font-weight: 700; margin-left: 3px; vertical-align: middle; }
  .dt-persist { background: #fee2e2; color: #b91c1c; }
  .dt-new { background: #dbeafe; color: #1d4ed8; }
  .dt-changed { background: #fef3c7; color: #92400e; }
  .dt-excl { background: #e2e8f0; color: #475569; }
  .dt-autoign { background: #f1f5f9; color: #64748b; border: 1px solid #cbd5e1; }
  tr.grp-hdr { background: #edf2f7; cursor: pointer; border-top: 2px solid #cbd5e1; }
  tr.grp-hdr:hover { background: #e2e8f0; }
  tr.grp-hdr td { padding: 7px 8px; font-weight: 700; color: #1e293b; }
  .grp-hdr-inner { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; }
  .grp-title { display: flex; align-items: center; gap: 6px; min-width: 0; }
  .grp-actions { display: inline-flex; gap: 3px; align-items: center; flex-shrink: 0; }
  .grp-btn { padding: 2px 6px; border-radius: 4px; border: 1px solid #94a3b8; background: #fff; color: #334155; font-size: 10.5px; font-weight: 700; cursor: pointer; }
  .grp-btn:hover { background: #1f4e78; color: #fff; border-color: #1f4e78; }
  .grp-btn.g-req:hover { background: #dc2626; border-color: #dc2626; color: #fff; }
  .grp-btn.g-done:hover { background: #16a34a; border-color: #16a34a; color: #fff; }
  .grp-btn.g-excl:hover { background: #475569; border-color: #475569; color: #fff; }
  .autosync-btn { padding: 4px 9px; font-size: 11.5px; border-radius: 6px; border: 1px solid #cbd5e1; background: #fff; color: #475569; font-weight: 600; cursor: pointer; }
  .autosync-btn.on { background: #dcfce7; border-color: #22c55e; color: #166534; }
  .toast-box { position: fixed; right: 20px; bottom: 20px; z-index: 250; background: #0f172a; color: #fff; padding: 10px 15px; border-radius: 8px; font-size: 12.5px; font-weight: 600; box-shadow: 0 10px 30px rgba(0,0,0,0.3); opacity: 0; pointer-events: none; transform: translateY(10px); transition: 0.2s; max-width: 380px; }
  .toast-box.show { opacity: 1; transform: translateY(0); }
  .fast-chk { display: inline-flex; align-items: center; gap: 4px; font-size: 11.5px; font-weight: 600; color: #334155; cursor: pointer; user-select: none; }
  .kb-hint { font-size: 10.5px; color: #64748b; margin-top: 3px; }
  .list-wrap { flex: 1; overflow-y: auto; }
  table { width: 100%; border-collapse: collapse; font-size: 12px; }
  th { position: sticky; top: 0; background: #f1f5f9; color: #334155; text-align: left; padding: 6px 7px; border-bottom: 1px solid var(--border); font-weight: 700; }
  td { padding: 6px 7px; border-bottom: 1px solid #eef1f5; vertical-align: middle; }
  tr.issue-row { cursor: pointer; }
  tr.issue-row:hover { background: #f5f9ff; }
  tr.issue-row.selected { background: #e4effc; }
  tr.issue-row.rejected { opacity: 0.45; }
  .badge { display: inline-block; padding: 2px 6px; border-radius: 10px; font-size: 10.5px; font-weight: 700; }
  .b-err { background: var(--red-bg); color: var(--red); }
  .b-warn { background: var(--amber-bg); color: var(--amber); }
  .b-info { background: var(--blue-bg); color: var(--blue); }
  .b-ok { background: var(--green-bg); color: var(--green); }
  .b-st { background: #eef2f7; color: #334155; }
  .detail-grid { display: grid; grid-template-columns: 98px 1fr; gap: 7px 10px; font-size: 12.5px; margin-top: 9px; }
  .detail-grid .dt { color: var(--muted); font-weight: 600; }
  .detail-grid .dd { word-break: break-all; }
  .formula-box { background: #f8fafc; border: 1px solid var(--border); border-radius: 6px; padding: 7px 9px; font-family: Consolas, monospace; font-size: 12px; }
  textarea { width: 100%; min-height: 62px; padding: 7px; border: 1px solid var(--border); border-radius: 6px; font-size: 12.5px; resize: vertical; }
  .collab-row { display: flex; gap: 6px; align-items: center; flex-wrap: wrap; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px; padding: 7px; }
  .collab-row select, .collab-row input { padding: 5px 8px; border: 1px solid var(--border); border-radius: 5px; font-size: 12px; }
  .svg-box { margin-top: 10px; border: 1px solid var(--border); border-radius: 8px; padding: 8px; background: #f8fafc; }
  .geom-box { margin-top: 8px; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px; padding: 8px; font-size: 11.5px; }
  .empty { padding: 36px; text-align: center; color: var(--muted); font-size: 13px; }
  .modal-bg { position: fixed; inset: 0; background: rgba(15,23,42,0.5); display: none; align-items: center; justify-content: center; z-index: 99; }
  .modal-bg.open { display: flex; }
  .modal { background: #fff; border-radius: 12px; width: 650px; max-width: 94vw; max-height: 88vh; overflow-y: auto; padding: 18px 22px; box-shadow: 0 20px 50px rgba(0,0,0,0.25); }
  .modal h3 { margin: 0 0 10px; font-size: 15px; color: var(--primary); }
  .modal-hdr { display: flex; align-items: center; justify-content: space-between; margin-bottom: 12px; border-bottom: 1px solid var(--border); padding-bottom: 10px; }
  .modal-tabs { display: flex; gap: 6px; margin-bottom: 14px; border-bottom: 1px solid var(--border); padding-bottom: 8px; }
  .modal-tab { padding: 7px 14px; border-radius: 8px; border: 1px solid var(--border); background: #f8fafc; color: #475569; font-size: 12.5px; font-weight: 700; cursor: pointer; }
  .modal-tab.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .info-box { padding: 10px 12px; border-radius: 8px; font-size: 12.5px; line-height: 1.5; margin-bottom: 12px; }
  .info-box.ok { background: #ecfdf5; border: 1px solid #a7f3d0; color: #065f46; }
  .info-box.blue { background: #eff6ff; border: 1px solid #bfdbfe; color: #1e40af; }
  .info-box.warn { background: #fffbeb; border: 1px solid #fde68a; color: #92400e; }
  .form-row { margin-bottom: 11px; }
  .form-row label { display: block; font-size: 12.5px; font-weight: 700; color: #334155; margin-bottom: 4px; }
  .form-row input, .form-row select { width: 100%; padding: 7px 10px; border: 1px solid var(--border); border-radius: 6px; font-size: 12.5px; }
  .hint { font-size: 11.5px; color: var(--muted); margin-top: 4px; line-height: 1.4; }
  .tpl-row { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 10px; }
  .tpl-btn { padding: 5px 10px; border-radius: 16px; border: 1px solid #cbd5e1; background: #f8fafc; font-size: 11.5px; font-weight: 600; color: #334155; cursor: pointer; }
  .tpl-btn:hover { background: #e0f2fe; border-color: #38bdf8; color: #0369a1; }
  .pack-item { display: flex; align-items: flex-start; justify-content: space-between; gap: 8px; padding: 8px 10px; border: 1px solid var(--border); border-radius: 8px; background: #fafbfd; margin-bottom: 6px; font-size: 12px; }
  .welcome-card { max-width: 560px; margin: 12px auto; }
  .welcome-card h2 { margin: 0 0 6px; font-size: 17px; color: var(--primary); }
  .step-card { display: flex; gap: 12px; align-items: flex-start; padding: 11px 13px; border: 1px solid var(--border); border-radius: 10px; background: #f8fafc; margin-bottom: 9px; }
  .step-num { width: 26px; height: 26px; border-radius: 50%; background: var(--primary); color: #fff; font-weight: 700; font-size: 13px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
  .step-body b { font-size: 13px; color: #1e293b; }
  .step-body p { margin: 3px 0 0; font-size: 12px; color: #475569; line-height: 1.45; }
  .faq-item { border: 1px solid var(--border); border-radius: 8px; padding: 9px 12px; margin-bottom: 8px; background: #fafbfd; font-size: 12.5px; line-height: 1.5; }
  .faq-item b { color: var(--primary); display: block; margin-bottom: 3px; }
  .btn-danger-sm { padding: 3px 8px; font-size: 11px; border-radius: 5px; border: 1px solid #fca5a5; background: #fef2f2; color: #b91c1c; cursor: pointer; font-weight: 600; }
  .btn-danger-sm:hover { background: #fee2e2; }
  details.adv-box { border: 1px dashed var(--border); border-radius: 6px; padding: 7px 10px; margin-bottom: 10px; font-size: 12px; }
  details.adv-box summary { cursor: pointer; color: var(--muted); font-weight: 600; }
  .progress-banner { display: none; background: #eff6ff; border-bottom: 1px solid #bfdbfe; padding: 9px 18px; }
  .progress-banner.show { display: block; }
  .progress-banner.done { background: #ecfdf5; border-bottom-color: #a7f3d0; }
  .progress-banner.err { background: #fef2f2; border-bottom-color: #fecaca; }
  .prog-steps { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 6px; flex-wrap: wrap; }
  .step-pills { display: flex; align-items: center; gap: 5px; flex-wrap: wrap; }
  .step-pill { font-size: 11px; font-weight: 700; padding: 2px 9px; border-radius: 99px; background: #e2e8f0; color: #64748b; }
  .step-pill.active { background: #2563eb; color: #fff; box-shadow: 0 0 0 2px rgba(37,99,235,0.2); }
  .step-pill.done { background: #dcfce7; color: #166534; }
  .step-sep { color: #94a3b8; font-size: 11px; font-weight: 700; }
  .prog-top { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-bottom: 5px; font-size: 12.5px; }
  .prog-left { display: flex; align-items: center; gap: 8px; min-width: 0; }
  .prog-spinner { width: 15px; height: 15px; border: 2.5px solid #93c5fd; border-top-color: #1d4ed8; border-radius: 50%; animation: qtoSpin 0.8s linear infinite; flex-shrink: 0; }
  .progress-banner.done .prog-spinner, .progress-banner.err .prog-spinner { display: none; }
  @keyframes qtoSpin { to { transform: rotate(360deg); } }
  .prog-stage { font-weight: 700; color: #1e3a8a; white-space: nowrap; }
  .progress-banner.done .prog-stage { color: #065f46; }
  .progress-banner.err .prog-stage { color: #991b1b; }
  .prog-trade { display: none; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 6px; background: #dbeafe; color: #1e40af; white-space: nowrap; }
  .prog-trade.show { display: inline-block; }
  .progress-banner.done .prog-trade { background: #d1fae5; color: #065f46; }
  .prog-detail { color: #475569; font-size: 12px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .prog-right { display: flex; align-items: center; gap: 10px; font-size: 12px; font-weight: 700; color: #1e40af; white-space: nowrap; }
  .progress-banner.done .prog-right { color: #047857; }
  .prog-eta { background: #fff; border: 1px solid #bfdbfe; color: #1d4ed8; padding: 1px 8px; border-radius: 99px; font-size: 11.5px; }
  .progress-banner.done .prog-eta { border-color: #a7f3d0; color: #047857; }
  .prog-track { width: 100%; height: 8px; background: #dbeafe; border-radius: 99px; overflow: hidden; }
  .progress-banner.done .prog-track { background: #d1fae5; }
  .prog-fill { height: 100%; width: 0%; background: linear-gradient(90deg, #2563eb, #0ea5e9); border-radius: 99px; transition: width 0.25s ease; }
  .progress-banner.done .prog-fill { background: linear-gradient(90deg, #16a34a, #10b981); }
  .progress-banner.err .prog-fill { background: #dc2626; }
  .qty-pane { flex-direction: column; overflow-y: auto !important; overflow-x: hidden; min-height: 0; gap: 12px; padding: 14px 16px 40px; }
  .qty-pane > * { flex-shrink: 0; }
  .qty-toolbar { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; background: #f8fafc; border: 1px solid var(--border); border-radius: 8px; padding: 10px 13px; }
  .qty-toolbar label { font-size: 12px; font-weight: 700; color: #334155; display: flex; align-items: center; gap: 6px; }
  .qty-toolbar input[type="number"], .qty-toolbar input[type="text"] { padding: 5px 8px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 12.5px; background: #fff; }
  .qty-kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; }
  .qty-kpi { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 10px 13px; }
  .qty-kpi .ql { font-size: 11.5px; color: #64748b; font-weight: 600; }
  .qty-kpi .qv { font-size: 18px; font-weight: 800; color: var(--primary); margin-top: 2px; }
  .qty-kpi .qs { font-size: 11.5px; color: #475569; margin-top: 2px; }
  .qty-anom-box { display: flex; flex-direction: column; gap: 6px; }
  .qty-anom-card { border-radius: 7px; padding: 9px 12px; font-size: 12.5px; line-height: 1.5; border: 1px solid #fde68a; background: #fffbeb; color: #78350f; }
  .qty-anom-card.err { border-color: #fecaca; background: #fef2f2; color: #991b1b; }
  .qty-anom-card.ok { border-color: #bbf7d0; background: #f0fdf4; color: #166534; }
  .qty-sec-title { font-size: 13.5px; font-weight: 800; color: var(--primary); margin: 4px 0 6px; display: flex; align-items: center; justify-content: space-between; gap: 8px; }
  .qty-tbl-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 8px; background: #fff; }
  .qty-tbl { width: 100%; border-collapse: collapse; font-size: 12px; }
  .qty-tbl th { background: #f1f5f9; color: #334155; font-weight: 700; padding: 8px 9px; border-bottom: 1px solid var(--border); text-align: right; white-space: nowrap; }
  .qty-tbl th:first-child, .qty-tbl td:first-child { text-align: left; }
  .qty-tbl th:last-child, .qty-tbl td:last-child { text-align: center; }
  .qty-tbl td { padding: 8px 9px; border-bottom: 1px solid #edf2f7; text-align: right; vertical-align: middle; }
  .qty-tbl tr.tot-row td { background: #eff6ff; font-weight: 800; border-top: 2px solid #93c5fd; }
  .qty-tbl tr.master-row td { background: #f8fafc; font-style: italic; color: #334155; }
  .qty-share { display: inline-block; font-size: 10.5px; color: #64748b; margin-left: 3px; }
  .qty-pill { display: inline-block; padding: 2px 8px; border-radius: 99px; font-size: 11px; font-weight: 700; white-space: nowrap; }
  .qty-pill.ok { background: #dcfce7; color: #166534; }
  .qty-pill.warn { background: #fef3c7; color: #92400e; }
  .qty-pill.err { background: #fee2e2; color: #b91c1c; }
  .qty-chips { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 4px; }
  .qty-chip { background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 99px; padding: 3px 10px; font-size: 11.5px; color: #334155; }
  .ai-deep-box { background: #f8fafc; border: 1.5px solid #c7d2fe; border-radius: 10px; padding: 14px 16px; }
  .ai-deep-body { font-size: 12.6px; line-height: 1.65; color: #1e293b; margin-top: 10px; }
  .ai-sec-grid { display: flex; flex-direction: column; gap: 10px; }
  .ai-sec-card { background: #fff; border: 1px solid #dbe4f0; border-radius: 8px; overflow: hidden; box-shadow: 0 1px 2px rgba(15,23,42,0.03); }
  .ai-sec-hdr { background: #eef2ff; color: #312e81; font-weight: 800; font-size: 12.8px; padding: 8px 12px; border-bottom: 1px solid #e0e7ff; }
  .ai-sec-content { padding: 10px 13px; font-size: 12.5px; line-height: 1.65; color: #1e293b; }
  .ai-sec-content ul { margin: 4px 0 6px 18px; padding: 0; }
  .ai-sec-content li { margin-bottom: 4px; }
  .ai-sec-content p { margin: 4px 0 6px; }
  .ai-md-tbl { width: 100%; border-collapse: collapse; margin: 7px 0; font-size: 12px; }
  .ai-md-tbl th { background: #f1f5f9; color: #334155; font-weight: 700; padding: 6px 8px; border: 1px solid #cbd5e1; text-align: left; }
  .ai-md-tbl td { padding: 6px 8px; border: 1px solid #e2e8f0; vertical-align: top; }
  .f1-hint-pill { display: inline-flex; align-items: center; gap: 5px; background: rgba(255,255,255,0.14); border: 1px solid rgba(255,255,255,0.28); color: #f8fafc; font-size: 11px; font-weight: 600; padding: 3px 9px; border-radius: 99px; cursor: pointer; white-space: nowrap; transition: background 0.15s; }
  .f1-hint-pill:hover { background: rgba(255,255,255,0.25); }
  .f1-hint-pill kbd, .f1-float-cue kbd, .f1-modal-kbd { display: inline-block; background: #fff; color: #1e3a8a; border: 1px solid #cbd5e1; border-bottom-width: 2px; border-radius: 4px; padding: 0px 5px; font-size: 10.5px; font-weight: 800; font-family: Consolas, monospace; line-height: 1.4; }
  .f1-float-cue { position: fixed; right: 16px; bottom: 14px; z-index: 950; display: none; align-items: center; gap: 6px; background: rgba(15, 23, 42, 0.92); color: #f8fafc; padding: 6px 12px; border-radius: 99px; font-size: 11.5px; font-weight: 600; box-shadow: 0 6px 18px rgba(15,23,42,0.26); pointer-events: none; border: 1px solid rgba(148,163,184,0.35); }
  .f1-float-cue.show { display: inline-flex; }
  .f1-help-card { background: #fff; border-radius: 12px; width: 520px; max-width: 94vw; box-shadow: 0 20px 50px rgba(15,23,42,0.32); overflow: hidden; border: 1.5px solid #bfdbfe; }
  .f1-help-hdr { background: linear-gradient(90deg, #1f4e78, #2563eb); color: #fff; padding: 12px 16px; display: flex; align-items: center; justify-content: space-between; gap: 10px; }
  .f1-help-hdr h3 { margin: 0; font-size: 14.5px; color: #fff; display: flex; align-items: center; gap: 7px; }
  .f1-help-body { padding: 15px 17px; font-size: 12.8px; line-height: 1.65; color: #1e293b; }
  .f1-help-sec { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 9px 12px; margin-top: 9px; font-size: 12.2px; }
  .f1-help-sec b { color: #1e3a8a; display: block; margin-bottom: 3px; font-size: 12px; }
  .f1-help-foot { padding: 10px 16px; background: #f8fafc; border-top: 1px solid #e2e8f0; display: flex; align-items: center; justify-content: space-between; gap: 8px; font-size: 11.5px; color: #64748b; }
  .hist-row { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding: 8px 10px; border: 1px solid var(--border); border-radius: 8px; background: #fafbfd; margin-bottom: 6px; font-size: 12px; }
  .mode-gate-box { background: #fff; border-radius: 16px; width: 760px; max-width: 94vw; padding: 26px 28px; box-shadow: 0 24px 64px rgba(15,23,42,0.38); border: 1.5px solid #cbd5e1; }
  .mode-gate-hdr { text-align: center; margin-bottom: 18px; }
  .mode-gate-hdr h2 { margin: 0 0 6px; font-size: 19px; color: var(--primary); }
  .mode-gate-hdr p { margin: 0; font-size: 12.5px; color: #475569; }
  .mode-cards { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
  @media (max-width: 680px) { .mode-cards { grid-template-columns: 1fr; } }
  .mode-card { border: 2px solid #cbd5e1; border-radius: 12px; padding: 18px 16px; background: #f8fafc; cursor: pointer; text-align: left; transition: all 0.16s; display: flex; flex-direction: column; gap: 8px; }
  .mode-card:hover { border-color: #2563eb; background: #eff6ff; transform: translateY(-2px); box-shadow: 0 10px 24px rgba(37,99,235,0.14); }
  .mode-card.boq-card:hover { border-color: #0f766e; background: #f0fdfa; box-shadow: 0 10px 24px rgba(15,118,110,0.14); }
  .mode-card .mc-icon { font-size: 28px; line-height: 1; }
  .mode-card .mc-title { font-size: 15.5px; font-weight: 800; color: #0f172a; }
  .mode-card .mc-sub { font-size: 12px; color: #475569; line-height: 1.5; }
  .mode-card ul { margin: 4px 0 6px 16px; padding: 0; font-size: 11.8px; color: #334155; line-height: 1.55; }
  .mode-card .mc-cta { margin-top: auto; display: inline-block; padding: 7px 12px; border-radius: 7px; font-size: 12.5px; font-weight: 700; text-align: center; background: var(--primary); color: #fff; }
  .mode-card.boq-card .mc-cta { background: #0f766e; }
  .mode-pill-btn { display: inline-flex; align-items: center; gap: 5px; padding: 4px 10px; border-radius: 99px; font-size: 11.5px; font-weight: 700; background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.38); color: #fff; cursor: pointer; white-space: nowrap; }
  .mode-pill-btn:hover { background: rgba(255,255,255,0.3); }
  .boq-bar { background: #f0fdfa; border-bottom: 1px solid #99f6e4; }
  .boq-field { display: inline-flex; align-items: center; gap: 5px; background: #fff; border: 1px solid #cbd5e1; border-radius: 7px; padding: 3px 6px; }
  .boq-field input { border: none; outline: none; font-size: 12px; width: 175px; background: transparent; }
  .boq-pill { display: inline-block; padding: 2px 7px; border-radius: 99px; font-size: 11px; font-weight: 700; white-space: nowrap; }
  .bp-ok { background: #dcfce7; color: #166534; }
  .bp-err { background: #fee2e2; color: #b91c1c; }
  .bp-warn { background: #fef3c7; color: #92400e; }
  .bp-muted { background: #e2e8f0; color: #475569; }
</style>
</head>
<body>

<div class="update-banner" id="updateBanner">
  <div id="updateText">🔔 새 버전이 확인되었습니다!</div>
  <div style="display:flex;gap:6px;align-items:center;">
    <button class="btn btn-green" id="btnApplyUpdate" onclick="applyAutoUpdate()">⚡ 업데이트하기</button>
    <button class="btn btn-ghost" id="btnOpenRelease" onclick="openReleasePage()">🌐 변경내용 보기</button>
    <button class="btn btn-ghost" style="padding:4px 9px;" onclick="document.getElementById('updateBanner').classList.remove('show')">나중에</button>
  </div>
</div>

<header id="appHeader">
  <div>
    <h1><span id="hdrMainTitle">수량산출서 자동검토 워크벤치</span> <span id="verTag" style="font-size:12px;opacity:.85;">v2.1</span></h1>
    <div class="sub" id="hdrSubTitle">엑셀·CAD 수량 자동검토 · 도면 오류위치 표시 · 수정지시서/공유리포트 자동 생성</div>
  </div>
  <div class="hdr-right">
    <button type="button" class="mode-pill-btn" id="modeSwitchBtn" data-help="mode_switch" onclick="openModeGate()" title="수량↔도면 검토와 내역서↔수량 검토 모드를 완전히 분리하여 전환합니다 (F1: 상세 설명)">
      <span id="modeBadgeTxt">📐 수량↔도면 모드</span> · ⇄ 전환
    </button>
    <input class="user-input" id="reviewerName" data-help="reviewer_name" placeholder="👤 내 이름(선택)" onchange="saveReviewerName()" title="팀 협업 시 수정자/담당자로 기록될 본인 이름 (마우스 올리고 F1 = 도움말)" />
    <span class="env-pill" id="envOda" style="display:none">CAD</span>
    <span class="env-pill" id="envExcel" style="display:none">Excel</span>
    <span class="env-pill" id="envAi" style="display:none">AI</span>
    <span class="env-pill" id="statusPill">준비 완료</span>
    <span class="f1-hint-pill" data-help="f1_guide" onclick="showF1HelpForKey('f1_guide')" title="아무 버튼·탭에 마우스를 올리고 키보드 F1을 누르면 해당 기능 설명이 뜹니다">💡 올리고 <kbd>F1</kbd> 도움말</span>
    <button class="btn btn-ghost" data-help="help_btn" onclick="openHelp()">❓ 사용법</button>
    <button class="btn btn-ghost" data-help="settings_btn" onclick="openSettings('ai')">⚙️ 설정</button>
  </div>
</header>

<div class="progress-banner" id="progressBanner">
  <div class="prog-steps">
    <div class="step-pills">
      <span class="step-pill active" id="pStep1">① 파일 탐색</span>
      <span class="step-sep">›</span>
      <span class="step-pill" id="pStep2">② 엑셀 수량 검토</span>
      <span class="step-sep">›</span>
      <span class="step-pill" id="pStep3">③ CAD 도면 분석</span>
      <span class="step-sep">›</span>
      <span class="step-pill" id="pStep4">④ 교차 대조·저장</span>
    </div>
    <div class="prog-right">
      <span id="progPct">0%</span>
      <span id="progTime" style="color:#64748b;font-weight:600;">경과 0.0초</span>
      <span class="prog-eta" id="progEta">남은 시간 계산 중...</span>
    </div>
  </div>
  <div class="prog-top">
    <div class="prog-left">
      <div class="prog-spinner" id="progSpinner"></div>
      <span class="prog-stage" id="progStage">검토 준비 중...</span>
      <span class="prog-trade" id="progTrade"></span>
      <span class="prog-detail" id="progDetail"></span>
    </div>
  </div>
  <div class="prog-track"><div class="prog-fill" id="progFill"></div></div>
</div>

<div class="toolbar" id="qtoToolbar">
  <label id="presetWrap" style="display:none">빠른 선택:
    <select id="presetSelect" onchange="onPresetChange()"><option value="">-- 샘플/폴더 --</option></select>
  </label>
  <label data-help="project_dir">폴더:
    <input type="text" id="projectDir" placeholder="프로젝트 폴더 경로 또는 [찾아보기]/[ZIP 검토]" />
  </label>
  <button class="btn btn-outline" id="browseBtn" data-help="browse_btn" onclick="pickFolder()">📂 찾아보기</button>
  <button class="btn btn-outline" id="zipBtn" data-help="zip_btn" onclick="onZipButtonClick()" title="도면·수량 폴더가 들어있는 ZIP 파일을 바로 선택해 검토합니다 (F1: 상세 설명)">📦 ZIP 검토</button>
  <input type="file" id="zipUpload" accept=".zip" style="display:none" onchange="runZipUpload(this)" />
  <div class="pack-group" id="packCheckboxes" data-help="pack_group"></div>
  <label data-help="include_cad"><input type="checkbox" id="includeCad" checked /> CAD</label>
  <label data-help="print_area_only"><input type="checkbox" id="printAreaOnly" checked /> 인쇄영역한정</label>
  <button class="btn btn-primary" id="runBtn" data-help="run_btn" onclick="runReview()">▶ 검토 실행</button>
</div>

<div class="toolbar boq-bar" id="boqToolbar" style="display:none;">
  <div class="boq-field" data-help="boq_input">
    <span style="font-size:11.5px;font-weight:700;color:#0f766e;">내역서:</span>
    <input type="text" id="boqPathsInput" placeholder="내역서 엑셀 파일 또는 폴더" />
    <button type="button" class="btn btn-outline" style="padding:3px 7px;font-size:11px;border-color:#0f766e;color:#0f766e;" onclick="pickBoqFiles('boq')">📄 파일</button>
    <button type="button" class="btn btn-outline" style="padding:3px 7px;font-size:11px;border-color:#0f766e;color:#0f766e;" onclick="pickBoqFolder('boq')">📂 폴더</button>
  </div>
  <div class="boq-field" data-help="qto_input">
    <span style="font-size:11.5px;font-weight:700;color:#1f4e78;">수량산출서:</span>
    <input type="text" id="qtoPathsInput" placeholder="수량산출서 엑셀 파일 또는 폴더" />
    <button type="button" class="btn btn-outline" style="padding:3px 7px;font-size:11px;" onclick="pickBoqFiles('qto')">📊 파일</button>
    <button type="button" class="btn btn-outline" style="padding:3px 7px;font-size:11px;" onclick="pickBoqFolder('qto')">📂 폴더</button>
  </div>
  <button type="button" class="btn btn-outline" id="boqAutoBtn" data-help="boq_auto_dir" style="border-color:#0f766e;color:#0f766e;" onclick="pickBoqAutoFolder()">📁 통합폴더 자동분류</button>
  <label data-help="print_area_only"><input type="checkbox" id="boqPrintAreaOnly" checked /> 인쇄영역한정</label>
  <button type="button" class="btn btn-teal" id="runBoqBtn" data-help="run_boq_btn" onclick="runBoqReview()">▶ 내역↔수량 검토 실행</button>
</div>

<div class="kpi-bar">
  <div class="kpi" data-help="kpi_files"><div class="k-lbl" id="kFilesLabel">엑셀 / CAD</div><div class="k-val"><span id="kExcel">0</span> / <span id="kCad">0</span></div></div>
  <div class="kpi err clickable" id="kpiErrCard" data-help="kpi_err" onclick="toggleSevFilter('확정오류')" title="클릭: 확정오류만 필터링 (F1: 상세 설명)"><div class="k-lbl">🔴 확정오류</div><div class="k-val" id="kErr">0</div></div>
  <div class="kpi warn clickable" id="kpiWarnCard" data-help="kpi_warn" onclick="toggleSevFilter('검토필요')" title="클릭: 검토필요만 필터링 (F1: 상세 설명)"><div class="k-lbl">🟡 검토필요</div><div class="k-val" id="kWarn">0</div></div>
  <div class="kpi ok" data-help="kpi_acc"><div class="k-lbl">✅ 채택 / 반영완료</div><div class="k-val"><span id="kAcc">0</span> / <span id="kDone">0</span></div></div>
  <div class="kpi err" id="kpiCostCard" data-help="kpi_cost" style="display:none;"><div class="k-lbl">💰 예상 금액영향</div><div class="k-val" id="kCostImpact" style="font-size:13.5px;">0원</div></div>
  <div class="kpi-actions">
    <select id="historySelect" data-help="history_select" onchange="loadHistory(this.value)" style="padding:5px 7px;border:1px solid var(--border);border-radius:6px;font-size:12px;">
      <option value="">🕒 검토 이력</option>
    </select>
    <button type="button" class="btn btn-outline" id="historyMgrBtn" data-help="history_mgr" onclick="openHistoryModal()" style="padding:5px 8px;font-size:12px;" title="이전 검토 이력 삭제 또는 현재 화면 초기화 (F1: 상세 설명)">🗑️ 이력 관리</button>
    <button class="btn btn-green" data-help="export_order" onclick="exportOrder()">📥 수정지시서(.xlsx)<span id="orderScopeTag" style="font-size:10.5px;opacity:.9;"></span></button>
    <div class="export-wrap" id="exportWrap">
      <button type="button" class="btn btn-teal" id="exportMenuBtn" data-help="export_menu" onclick="toggleExportMenu(event)">📤 내보내기 ▾</button>
      <div class="export-menu" id="exportMenu" onclick="event.stopPropagation()">
        <div class="export-menu-lbl">출력 대상 범위 (모든 내보내기 공통)</div>
        <select id="exportScope" onchange="onExportScopeChange()">
          <option value="accepted">채택 전체 (기본)</option>
          <option value="requested_only">🔴 수정요청만</option>
          <option value="open_only">⏳ 미처리만 (검토중+요청)</option>
          <option value="diff_active">🚨 재검토 미반영+신규만</option>
          <option value="all">📋 제외 포함 전체</option>
        </select>
        <button class="btn btn-green" data-help="export_order" onclick="closeExportMenu();exportOrder()">📥 수정지시서 (.xlsx)</button>
        <button class="btn btn-teal" data-help="export_html" onclick="closeExportMenu();exportHtmlReport()" title="팀원 PC에 설치 없이 더블클릭으로 열어보는 단일 HTML 리포트">🌐 공유 리포트 (.html)</button>
        <button class="btn btn-outline" data-help="export_annotated" onclick="closeExportMenu();exportAnnotated()">📥 원본보존 검토표시본</button>
        <button class="btn btn-outline" id="openOutBtn" data-help="open_out" onclick="closeExportMenu();openOutputFolder()">📂 결과폴더 열기</button>
      </div>
    </div>
  </div>
</div>

<div class="tabs">
  <div class="tab active" id="tabIssues" data-help="tab_issues" onclick="switchTab('issues')">검토 이슈 목록 & 팀 검수</div>
  <div class="tab" id="tabQty" data-help="tab_qty" onclick="switchTab('qty')">📊 공종별 물량·타당성 <span id="qtyWarnBadge"></span></div>
  <div class="tab" id="tabCad" data-help="tab_cad" onclick="switchTab('cad')">CAD 재료표 KS 검산 (<span id="cadTblCnt">0</span>)</div>
  <div class="tab" id="tabBoqDiff" data-help="tab_boq_diff" style="display:none;" onclick="switchTab('boqDiff')">📊 내역서 ↔ 수량 대조표 (<span id="boqCompCnt">0</span>)</div>
  <div class="tab" id="tabBoqCost" data-help="tab_boq_cost" style="display:none;" onclick="switchTab('boqCost')">💰 공사비 · 단가 요약</div>
  <div class="collab-bar">
    <button class="btn btn-outline" data-help="diff_btn" style="padding:4px 9px;font-size:11.5px;border-color:#d97706;color:#b45309;" onclick="openDiffModal()" title="1차 검토 이력(또는 저장 파일)과 현재 수정본을 자동 비교해 해결됨/미반영/신규를 판정합니다 (F1: 상세 설명)">🔄 재검토 비교</button>
    <button class="btn btn-primary" data-help="save_qto" style="padding:4px 10px;font-size:11.5px;" onclick="exportQtoJson()" title="현재 검토 결과와 체크·상태·메모를 파일(.qto.json)로 저장해 나중에 다시 이어서 볼 수 있습니다 (F1: 상세 설명)">💾 검토 저장</button>
    <label class="btn btn-outline" data-help="load_merge" style="padding:4px 10px;font-size:11.5px;margin:0;cursor:pointer;" title="저장해 둔 검토 파일(.qto.json)을 불러오거나 팀원 검수 내용을 병합합니다 (F1: 상세 설명)">
      📂 불러오기 / 병합
      <input type="file" id="mergeJsonInput" accept=".json,.qto.json" style="display:none" onchange="mergeQtoJson(this)" />
    </label>
    <button class="btn btn-outline" data-help="collab_link" style="padding:4px 9px;font-size:11.5px;" onclick="copyCollabLink()" title="같은 사내망 팀원에게 공유할 실시간 협업 주소 복사 (F1: 상세 설명)">🔗 협업 링크</button>
    <div class="sync-split" id="syncSplitWrap" data-help="sync_btn">
      <button type="button" onclick="syncSharedRun()" title="팀원이 수정한 최신 상태·메모 즉시 불러오기 (F1: 상세 설명)">🔄 동기화</button>
      <button type="button" class="sync-auto-seg" id="autoSyncBtn" onclick="toggleAutoSync()" title="15초마다 팀원 변경사항 자동 동기화 켜기/끄기">⏱ 자동</button>
    </div>
  </div>
</div>

<div class="main">
  <div class="pane-left" id="paneLeft">
    <div class="mode-bar">
      <div class="seg-group" id="viewModeGroup" data-help="view_mode">
        <button type="button" class="seg-btn active" data-mode="list" onclick="setViewMode('list')">📄 목록</button>
        <button type="button" class="seg-btn" data-mode="cause" onclick="setViewMode('cause')" title="같은 오류 원인끼리 묶어 보고 한 번에 처리합니다">📦 동일 원인 묶기</button>
        <button type="button" class="seg-btn" data-mode="file" onclick="setViewMode('file')" title="파일별로 묶어 담당자 배정 및 일괄 처리합니다">📁 파일별 묶기</button>
      </div>
      <button type="button" class="core-toggle" id="coreModeBtn" data-help="core_mode" onclick="toggleCoreMode()" title="처음 검토할 때는 물량·금액에 바로 영향을 주는 핵심 항목만 집중해서 볼 수 있습니다 (F1: 상세 설명)">🎯 핵심만 보기</button>
      <div class="mini-prog" data-help="mini_prog" title="반영완료 + 제외 처리 진행률">
        <span id="progReviewTxt">처리 0/0</span>
        <div class="mini-prog-track"><div class="mini-prog-fill" id="progReviewFill"></div></div>
      </div>
    </div>
    <div class="filter-bar">
      <input type="hidden" id="fSev" value="" />
      <input type="hidden" id="fSt" value="" />
      <select id="fDomain" data-help="domain_filter" onchange="renderIssueList()" title="업무 영역별 분류">
        <option value="">전체 업무</option>
        <option value="수식·집계">📐 수식·집계</option>
        <option value="규격·단위·중량">⚖️ 규격·단위·중량</option>
        <option value="도면↔엑셀">🗺️ 도면↔엑셀</option>
        <option value="물량·총괄표">📊 물량·총괄표</option>
        <option value="내역·단가·금액">💰 내역·단가·금액</option>
        <option value="반올림·참고">📝 반올림·참고</option>
      </select>
      <input type="text" id="fSearch" data-help="search_box" placeholder="파일·시트·유형·담당자·메모 검색..." oninput="renderIssueList()" style="flex:1" />
    </div>
    <div class="st-filter-row" id="stFilterRow" data-help="status_filter">
      <button type="button" class="st-chip active" data-st="" onclick="setStatusFilter('')">전체 <span class="cnt" id="cntStAll">0</span></button>
      <button type="button" class="st-chip" data-st="검토중" onclick="setStatusFilter('검토중')">⏳ 검토중 <span class="cnt" id="cntStPending">0</span></button>
      <button type="button" class="st-chip" data-st="수정요청" onclick="setStatusFilter('수정요청')">🔴 수정요청 <span class="cnt" id="cntStReq">0</span></button>
      <button type="button" class="st-chip" data-st="반영완료" onclick="setStatusFilter('반영완료')">✅ 반영완료 <span class="cnt" id="cntStDone">0</span></button>
      <button type="button" class="st-chip" data-st="제외" onclick="setStatusFilter('제외')">❌ 제외 <span class="cnt" id="cntStExcl">0</span></button>
      <button type="button" class="st-chip" id="mineFilterBtn" data-help="mine_filter" onclick="toggleMineFilter()" title="상단 [👤 내 이름]과 일치하는 내 담당 항목만 보기 (F1: 상세 설명)">👤 내 담당만 <span class="cnt" id="cntMine">0</span></button>
    </div>
    <div class="diff-banner" id="diffBanner"></div>
    <div class="list-wrap">
      <table>
        <thead>
          <tr>
            <th style="width:30px">채택</th>
            <th style="width:66px">등급</th>
            <th style="width:124px">바로 체크</th>
            <th style="width:100px">유형</th>
            <th>파일 / 시트 / 위치</th>
            <th style="width:86px">기존 → 적정</th>
          </tr>
        </thead>
        <tbody id="issueTbody">
          <tr><td colspan="6" class="empty">폴더 선택([찾아보기]) 또는 [ZIP 검토] 후 [검토 실행]을 눌러주세요.</td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <div class="pane-right" id="paneRight">
    <div class="welcome-card">
      <div id="recentRunsBox" style="display:none;margin-bottom:14px;"></div>
      <h2>👋 처음 사용하시나요? 딱 3단계면 끝납니다</h2>
      <div class="info-box ok" style="margin-bottom:12px;">
        <b>별도 설정(AI·규칙·업데이트)을 전혀 만지지 않아도 바로 실행됩니다!</b><br/>
        원본 엑셀·CAD 도면 파일은 읽기 전용으로만 열람하며 절대 수정하지 않습니다.
      </div>
      <div class="step-card">
        <div class="step-num">1</div>
        <div class="step-body">
          <b>검토할 폴더 선택</b>
          <p>왼쪽 위 <b>[📂 찾아보기]</b> 버튼을 눌러 엑셀 수량산출서와 CAD 도면이 들어 있는 폴더를 고르세요.<br/>
          (이미 압축된 파일이라면 <b>[📦 ZIP 검토]</b>로 바로 올릴 수 있습니다.)</p>
        </div>
      </div>
      <div class="step-card">
        <div class="step-num">2</div>
        <div class="step-body">
          <b>[▶ 검토 실행] 클릭</b>
          <p>파란색 <b>[▶ 검토 실행]</b> 버튼을 누르면 엑셀 수식·숨김행 합산·규격 모순·CAD 철근/형강 KS 단위중량까지 자동으로 검토합니다.</p>
        </div>
      </div>
      <div class="step-card">
        <div class="step-num">3</div>
        <div class="step-body">
          <b>오류 확인 후 결과 파일 저장</b>
          <p>좌측 목록에서 항목을 클릭해 근거와 도면 위치를 확인하고, 불필요한 항목은 체크를 해제한 뒤 상단 <b>[📥 수정지시서(.xlsx)]</b> 또는 <b>[🌐 공유 리포트(.html)]</b>로 저장하세요.</p>
        </div>
      </div>
      <div class="info-box blue" style="margin-top:6px;margin-bottom:8px;">
        <b>💡 기능별 빠른 도움말:</b> 궁금한 버튼이나 탭 위에 <b>마우스 커서를 올린 상태에서 키보드 <kbd class="f1-modal-kbd">F1</kbd></b>을 누르면 그 기능의 설명이 바로 뜹니다.
      </div>
      <div style="text-align:right;margin-top:8px;">
        <button class="btn btn-outline" onclick="openHelp()">📖 버튼별 상세 사용법 보기</button>
      </div>
    </div>
  </div>

  <div class="pane-full" id="paneCad">
    <div class="cad-table-wrap">
      <table>
        <thead>
          <tr>
            <th>도면 파일</th><th>도면명</th><th>구분</th><th>규격/직경</th>
            <th>총길이(m)</th><th>CAD 단위중량</th><th>KS 표준</th><th>CAD 중량</th><th>KS 적정중량</th><th>판정</th><th>보기</th>
          </tr>
        </thead>
        <tbody id="cadTbody"></tbody>
      </table>
    </div>
    <div class="cad-drawer" id="cadPreviewDrawer"></div>
  </div>

  <div class="pane-full qty-pane" id="paneQty">
    <div class="empty">폴더를 선택하고 [▶ 검토 실행]을 완료하면 공종별 콘크리트·철근·거푸집·토공 물량과 이상치 진단이 표시됩니다.</div>
  </div>

  <div class="pane-full qty-pane" id="paneBoqDiff">
    <div class="empty">내역서와 수량산출서를 선택하고 [▶ 내역↔수량 검토 실행]을 누르면 항목별 수량·금액 대조표가 표시됩니다.</div>
  </div>

  <div class="pane-full qty-pane" id="paneBoqCost">
    <div class="empty">내역서↔수량 검토 완료 후 공종별 공사비 합계, 수량 오류 금액 영향, 동일 품목 단가 이원화 현황이 표시됩니다.</div>
  </div>
</div>

<!-- Startup Mode Selection Gate Modal (Complete Separation: QTO<->CAD vs BOQ<->QTO) -->
<div class="modal-bg" id="modeGateModal" style="z-index:200;">
  <div class="mode-gate-box">
    <div class="mode-gate-hdr">
      <h2>🔍 어떤 검토 작업을 진행하시겠습니까?</h2>
      <p>두 검토 모드는 화면·이력·분석 엔진·결과 파일이 <b>완전히 분리</b>되어 서로 섞이지 않습니다. (작업 중 상단 [⇄ 전환]으로 언제든 바꿀 수 있습니다.)</p>
    </div>
    <div class="mode-cards">
      <button type="button" class="mode-card" onclick="selectAppMode('qto_cad')">
        <div class="mc-icon">📐</div>
        <div class="mc-title">수량산출서 ↔ CAD 도면 검토</div>
        <div class="mc-sub">엑셀 수량산출서 자체 수식 오류와 CAD 도면 재료표(KS 단위중량·공법)를 교차 검토합니다.</div>
        <ul>
          <li>엑셀 수식 에러·숨김행 합산·SUM 누락·규격 모순</li>
          <li>CAD 철근·형강 KS 단위중량 검산 및 도면 위치 표시</li>
          <li>공종별 콘크리트·철근·거푸집·토공 물량 타당성 진단</li>
        </ul>
        <div class="mc-cta">📐 수량 ↔ 도면 검토 시작</div>
      </button>
      <button type="button" class="mode-card boq-card" onclick="selectAppMode('boq_qto')">
        <div class="mc-icon">💰</div>
        <div class="mc-title">내역서 ↔ 수량산출서 검토</div>
        <div class="mc-sub">설계내역서(공사비·단가·일위대가)와 수량산출서의 물량 일치 여부 및 금액 영향을 정밀 검토합니다.</div>
        <ul>
          <li>내역 금액 산술 검산(수량×단가, 재·노·경 합계)·단가 누락</li>
          <li>수량산출서 대비 물량 불일치·단위 오류·누락 및 <b>금액 영향(원)</b></li>
          <li>동일 품목 단가 이원화 및 일위대가 단가 교차 대조</li>
        </ul>
        <div class="mc-cta">💰 내역서 ↔ 수량 검토 시작</div>
      </button>
    </div>
  </div>
</div>

<!-- Fullscreen CAD Zoom Modal -->
<div class="modal-bg" id="cadZoomModal" onclick="if(event.target===this) closeCadZoomModal()">
  <div class="cad-modal-box">
    <div class="svg-ctrl" style="border-bottom:1px solid var(--border);padding-bottom:8px;margin-bottom:8px;">
      <b id="cadModalTitle" style="color:var(--primary);font-size:14px;">📍 CAD 도면 크게 보기</b>
      <div class="svg-ctrl-btns">
        <span style="font-size:11px;color:#64748b;margin-right:6px;">마우스 휠: 확대/축소 · 드래그: 이동</span>
        <button onclick="zoomSvgHost('cadModalHost', 0.8)">➖ 축소</button>
        <button id="cadModalHost_lbl" onclick="resetSvgHost('cadModalHost')">100%</button>
        <button onclick="zoomSvgHost('cadModalHost', 1.25)">➕ 확대</button>
        <button onclick="resetSvgHost('cadModalHost')">↺ 초기화</button>
        <button onclick="closeCadZoomModal()" style="background:#f1f5f9;">✕ 닫기</button>
      </div>
    </div>
    <div class="svg-viewport" id="cadModalHost_vp">
      <div class="svg-stage" id="cadModalHost"></div>
    </div>
  </div>
</div>

<!-- Fullscreen Excel Cell Preview Modal -->
<div class="modal-bg" id="excelZoomModal" onclick="if(event.target===this) closeExcelZoomModal()">
  <div class="cad-modal-box">
    <div class="svg-ctrl" style="border-bottom:1px solid var(--border);padding-bottom:8px;margin-bottom:8px;">
      <b id="excelModalTitle" style="color:#166534;font-size:14px;">📊 엑셀 시트 크게 보기</b>
      <div class="svg-ctrl-btns">
        <button id="excelModalModeBtn" onclick="toggleExcelFormulaMode('excelModalHost')">ƒx 수식 보기</button>
        <button id="excelModalOpenBtn" onclick="openIssueExcelFile()">📂 원본 엑셀 열기</button>
        <button onclick="closeExcelZoomModal()" style="background:#f1f5f9;">✕ 닫기</button>
      </div>
    </div>
    <div class="xl-fxbar" id="excelModalHost_fx">
      <span class="xl-fxaddr" id="excelModalHost_addr">-</span>
      <span class="xl-fxtag">fx</span>
      <span class="xl-fxexpr" id="excelModalHost_expr">셀을 클릭하면 수식과 계산값이 표시됩니다.</span>
    </div>
    <div class="xl-grid-wrap" id="excelModalHost"></div>
  </div>
</div>

<!-- Context-Sensitive F1 Feature Help Modal & Floating Hover Cue -->
<div class="f1-float-cue" id="f1FloatCue">
  <span>💡</span><kbd>F1</kbd><span id="f1FloatText">기능 도움말</span>
</div>

<div class="modal-bg" id="f1HelpModal" onclick="if(event.target===this) closeF1Help()">
  <div class="f1-help-card">
    <div class="f1-help-hdr">
      <h3 id="f1HelpTitle">💡 기능 도움말</h3>
      <button class="btn btn-ghost" style="padding:3px 9px;font-size:11.5px;" onclick="closeF1Help()">✕ 닫기</button>
    </div>
    <div class="f1-help-body" id="f1HelpBody"></div>
    <div class="f1-help-foot">
      <span>다른 버튼에도 마우스를 올리고 <kbd class="f1-modal-kbd">F1</kbd>을 눌러보세요.</span>
      <button class="btn btn-outline" style="padding:4px 10px;font-size:11.5px;" onclick="closeF1Help();openHelp()">📖 전체 사용법</button>
    </div>
  </div>
</div>

<!-- Previous Review History Manager Modal -->
<div class="modal-bg" id="historyModal" onclick="if(event.target===this) closeHistoryModal()">
  <div class="modal" style="width:620px;">
    <div class="modal-hdr">
      <h3 style="margin:0;">🕒 이전 검토 이력 관리 · 삭제</h3>
      <button class="btn btn-outline" style="padding:3px 9px;" onclick="closeHistoryModal()">닫기</button>
    </div>
    <div class="info-box blue">
      원본 엑셀·CAD 파일과 내보낸 결과물(<code>output/</code>)은 건드리지 않고, 프로그램에 자동 저장된 <b>이전 검토 이력만 안전하게 정리</b>합니다.<br/>
      새로 <b>[▶ 검토 실행]</b>을 누르면 이전 검토 화면과 메모리 캐시는 자동으로 완전히 초기화됩니다.
    </div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px;">
      <button type="button" class="btn btn-outline" onclick="clearCurrentReviewScreen()">🧹 현재 화면 비우기</button>
      <button type="button" class="btn-danger-sm" style="padding:6px 12px;font-size:12px;" onclick="clearAllHistoryRuns()">🗑️ 저장된 이전 이력 전체 삭제</button>
    </div>
    <div id="historyModalList" style="max-height:360px;overflow-y:auto;"></div>
  </div>
</div>

<!-- Help Modal (Plain-Korean Quick Start & FAQ) -->
<div class="modal-bg" id="helpModal" onclick="if(event.target===this) closeHelp()">
  <div class="modal">
    <div class="modal-hdr">
      <h3 style="margin:0;">❓ 수량산출서 자동검토 프로그램 사용법</h3>
      <button class="btn btn-outline" style="padding:3px 9px;" onclick="closeHelp()">닫기</button>
    </div>

    <div class="info-box ok">
      <b>가장 빠른 시작:</b> 상단 <b>[📂 찾아보기]</b>로 프로젝트 폴더 선택 → <b>[▶ 검토 실행]</b> 클릭 → <b>[📥 수정지시서(.xlsx)]</b> 저장!
    </div>

    <h3 style="font-size:13.5px;margin-top:12px;">📁 결과 저장 버튼은 어떤 차이가 있나요?</h3>
    <div class="faq-item">
      <b>🌐 공유 리포트(.html) — 팀원·설계사에게 가장 편하게 공유</b>
      파일 1개만 메신저/메일로 보내면 받는 사람 PC에 프로그램이 없어도 더블클릭만으로 오류 목록과 CAD 도면 빨간색 강조 위치를 그대로 볼 수 있습니다.
    </div>
    <div class="faq-item">
      <b>📥 수정지시서(.xlsx) — 공식 제출·인쇄용 엑셀</b>
      좌측에서 <b>체크(채택)</b>된 항목만 모아 A4 인쇄용 검토의견서 엑셀로 만들어 줍니다.
    </div>
    <div class="faq-item">
      <b>📥 검토표시본 — 원본 엑셀에 색칠 + 메모 자동 표시</b>
      원본 엑셀의 서식·그림(WMF)을 100% 보존한 복사본을 만들고 문제 셀에 색상과 검토 메모를 달아줍니다. (PC에 Microsoft Excel이 설치되어 있어야 합니다.)
    </div>

    <h3 style="font-size:13.5px;margin-top:12px;">💡 자주 묻는 질문</h3>
    <div class="faq-item">
      <b>Q. 설정에서 AI나 체크 규칙을 입력하지 않으면 실행이 안 되나요?</b>
      아니요! <b>전혀 설정하지 않아도 100% 정상 작동</b>합니다. 엑셀 수식·심층 누락 오류 4종(SUM 누락·수식 열 덮어쓰기·미참조 시트·단위 혼용), 공종별 물량·원단위·총괄표 대조, CAD 도면 주기·KS 검산이 모두 오프라인으로 기본 내장되어 있습니다.
    </div>
    <div class="faq-item">
      <b>Q. AI를 켜면 추가로 무엇을 더 검토할 수 있나요?</b>
      기본 검토(정밀 계산·오류 탐지)는 파이썬 엔진이 처리하고, AI를 켜면 <b>① 공종별 물량·연장·규모 타당성 종합 진단</b>, <b>② 공종별 세부 품목(BOM) 기반 누락 부대·연계 공종 및 품셈 규격 점검</b>, <b>③ CAD 도면 주기(강도·강종·강재·일반사항) ↔ 산출서 정합성 교차 진단</b>, <b>④ 검출 오류 우선 조치 TOP 3 & 설계사 질의 포인트 작성</b>(수정지시서 엑셀·공유 HTML 함께 저장), <b>⑤ 이슈별 공문체 문구 다듬기</b>를 추가로 활용할 수 있습니다.
    </div>
    <div class="faq-item">
      <b>Q. 원본 엑셀이나 CAD 도면 파일이 바뀔 위험은 없나요?</b>
      없습니다. 모든 원본 파일은 읽기 전용으로만 분석하며, 결과물은 항상 별도의 <code>output</code> 폴더에 새로 저장됩니다.
    </div>
    <div class="faq-item">
      <b>Q. 새 버전 업데이트는 어떻게 받나요?</b>
      따로 설정하실 필요가 없습니다. 프로그램을 <b>실행할 때 처음 1회</b> 최신 버전을 자동으로 확인해 상단에 알림 배너를 띄워줍니다. 원하실 때 <b>[⚡ 업데이트하기]</b> 버튼을 누르면 바로 업데이트되고, 원하지 않으시면 <b>[나중에]</b>를 눌러 기존 버전으로 계속 사용하실 수 있습니다.
    </div>
    <div class="faq-item">
      <b>Q. 상단 [CAD] · [인쇄영역한정] 체크박스는 뭔가요?</b>
      <b>CAD</b>를 끄면 도면 분석을 건너뛰고 엑셀만 초고속으로 검토합니다. <b>인쇄영역한정</b>은 숨긴 시트·숨긴 행·인쇄영역 바깥의 임시 메모를 오탐에서 제외하는 옵션이므로 평소엔 켜두는 것을 권장합니다.
    </div>
  </div>
</div>

<!-- Friendly Settings Modal (AI Assistant + Custom Team Checklist — NO Git update settings!) -->
<div class="modal-bg" id="settingsModal" onclick="if(event.target===this) closeSettings()">
  <div class="modal">
    <div class="modal-hdr">
      <h3 style="margin:0;">⚙️ 선택 설정 (건드리지 않아도 기본 검토는 100% 작동합니다)</h3>
      <button class="btn btn-outline" style="padding:3px 9px;" onclick="closeSettings()">닫기</button>
    </div>

    <div class="modal-tabs" style="flex-wrap:wrap;">
      <button class="modal-tab active" id="stabAi" onclick="switchSettingsTab('ai')">🤖 AI 심층 진단 (선택)</button>
      <button class="modal-tab" id="stabRules" onclick="switchSettingsTab('rules')">📋 우리 팀 맞춤 체크 규칙</button>
      <button class="modal-tab" id="stabIgnores" onclick="switchSettingsTab('ignores')">🙈 반복 예외(오탐) 관리</button>
      <button class="modal-tab" id="stabCache" onclick="switchSettingsTab('cache')">🧹 용량 정리</button>
    </div>

    <!-- Tab 1: Friendly AI Settings -->
    <div id="settingsPaneAi">
      <div class="info-box ok">
        <b>💡 AI는 완전히 선택 기능입니다!</b> (끄고 써도 엑셀·CAD·공종별 물량·심층 오류 검토가 100% 오프라인 작동)<br/>
        <b>AI를 켜면 아래 5가지를 추가로 검토·작성할 수 있습니다:</b><br/>
        • <b>① 공종별 물량·연장·규모 타당성</b> 종합 감리 소견<br/>
        • <b>② 공종별 세부 품목(BOM)</b> 기반 <b>누락 부대·연계 공종 및 품셈 규격</b> 점검<br/>
        • <b>③ CAD 도면 주기</b>(설계강도·철근강종·강재·일반사항) ↔ 수량산출서 정합성 교차 진단<br/>
        • <b>④ 검출 오류 우선 조치 TOP 3 & 설계사 질의 포인트</b> 정리 <i>(엑셀·HTML 리포트 함께 저장)</i><br/>
        • <b>⑤ 이슈별 [✨ AI 문구 다듬기]</b> (수정지시 문구 공문체 정리)
      </div>

      <div class="form-row">
        <label>1. AI 사용 방식 선택</label>
        <select id="aiProvider" onchange="onAiProviderChange(true)">
          <option value="disabled">사용 안 함 (기본 · 완전 오프라인, 설정 필요 없음)</option>
          <option value="gemini">Google Gemini (추천 · 무료 API 키 발급 가능)</option>
          <option value="openai">OpenAI (ChatGPT API 키 보유 시)</option>
          <option value="ollama">사내 로컬 Ollama (PC 내부 실행 · 외부 전송 없음)</option>
        </select>
      </div>

      <div id="aiOffNotice" class="info-box blue" style="margin-bottom:10px;">
        ✅ 현재 <b>AI 사용 안 함(오프라인)</b> 모드입니다. 아래 입력 없이 바로 사용하시면 됩니다.
      </div>

      <div id="aiConfigFields" style="display:none;">
        <div class="form-row" id="aiKeyRow">
          <label id="aiKeyLabel">2. API Key 붙여넣기</label>
          <input type="password" id="aiKey" placeholder="발급받은 API Key를 붙여넣으세요" />
          <div class="hint" id="aiKeyHint"></div>
        </div>

        <div class="form-row" id="aiOllamaUrlRow" style="display:none;">
          <label>2. Ollama 서버 주소</label>
          <input type="text" id="aiOllamaUrl" placeholder="http://127.0.0.1:11434" />
          <div class="hint">보통 기본값(<code>http://127.0.0.1:11434</code>) 그대로 두시면 됩니다.</div>
        </div>

        <div class="form-row">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:4px;">
            <label style="margin:0;">3. 사용할 모델 (모르시면 '자동' 그대로 두세요!)</label>
            <button type="button" class="btn btn-outline" id="btnFetchAiModels" style="padding:3px 9px;font-size:11.5px;" onclick="fetchLiveAiModelsUI(false)">🔄 최신 모델 불러오기</button>
          </div>
          <select id="aiModelPreset" onchange="onAiModelPresetChange()"></select>
          <input type="text" id="aiModelCustom" placeholder="직접 입력할 모델명" style="display:none;margin-top:6px;" />
          <div class="hint" id="aiModelHint">※ <b>자동</b>으로 두면 실행할 때 API 키에서 사용 가능한 <b>최신 모델을 자동 조회해 선택</b>하며, 일시 혼잡 시 다른 최신 모델로 자동 전환됩니다.</div>
        </div>

        <details class="adv-box" id="aiAdvancedBox" style="display:none;">
          <summary>고급 설정 (사내 프록시·호환 API 서버를 쓸 때만 입력)</summary>
          <div style="margin-top:8px;">
            <input type="text" id="aiBaseUrl" placeholder="비워두면 공식 기본 주소 사용 (예: https://api.openai.com/v1)" />
          </div>
        </details>
      </div>

      <div id="aiTestResult" style="display:none;margin-bottom:10px;"></div>

      <div style="display:flex;gap:8px;justify-content:flex-end;">
        <button class="btn btn-outline" id="btnAiTest" onclick="testAiConnectionUI()" style="display:none;">🔌 연결 테스트</button>
        <button class="btn btn-primary" onclick="saveAiSettingsUI()">💾 AI 설정 저장</button>
      </div>
    </div>

    <!-- Tab 2: Friendly Custom Team Checklist (Zero JSON, Zero English ID!) -->
    <div id="settingsPaneRules" style="display:none;">
      <div class="info-box blue">
        <b>💡 기본 검토 기준(KS 철근·형강, 전력구, 교량)은 이미 프로그램에 들어 있습니다.</b><br/>
        "우리 현장에서 <b>A 공종</b>이 나오면 <b>B 항목</b>이 빠지지 않았는지 체크해줘" 같은 규칙을 한국어로 간단히 추가할 때만 사용하세요. (JSON 코드를 알 필요가 전혀 없습니다!)
      </div>

      <div style="font-size:12.5px;font-weight:700;color:#334155;margin-bottom:6px;">📌 현재 등록된 체크 규칙</div>
      <div id="packListHost" style="max-height:170px;overflow-y:auto;margin-bottom:14px;"></div>

      <hr style="border:none;border-top:1px solid var(--border);margin:12px 0;" />
      <div style="font-size:13px;font-weight:700;color:var(--primary);margin-bottom:6px;">➕ 새 누락 체크 규칙 추가하기</div>
      <div class="hint" style="margin-bottom:8px;">처음이라면 아래 <b>예시 버튼</b>을 한 번 눌러보세요. 입력 칸이 자동으로 채워집니다!</div>
      <div class="tpl-row">
        <button type="button" class="tpl-btn" onclick="applyPackTemplate('retaining')">🧱 옹벽·암거 예시</button>
        <button type="button" class="tpl-btn" onclick="applyPackTemplate('tunnel')">🚇 터널(NATM) 예시</button>
        <button type="button" class="tpl-btn" onclick="applyPackTemplate('road')">🛣️ 도로·포장 예시</button>
        <button type="button" class="tpl-btn" onclick="applyPackTemplate('pile')">🏗️ 말뚝·기초 예시</button>
      </div>

      <div class="form-row">
        <label>① 규칙 이름 (알아보기 쉬운 한국어 이름)</label>
        <input type="text" id="newPackName" placeholder="예: 옹벽 누락 체크" oninput="updatePackPreview()" />
      </div>
      <div class="form-row">
        <label>② 산출서에 이 단어가 들어 있으면 (여러 개는 쉼표로 구분)</label>
        <input type="text" id="newPackTrigger" placeholder="예: 옹벽, 역T형, L형옹벽" oninput="updatePackPreview()" />
      </div>
      <div class="form-row">
        <label>③ 아래 항목들이 빠져 있는지 자동으로 확인 (쉼표로 구분)</label>
        <input type="text" id="newPackExpected" placeholder="예: 배수공, 유공관, 필터재, 신축이음" oninput="updatePackPreview()" />
      </div>

      <div id="packPreviewBox" class="info-box warn" style="font-size:12px;">
        👉 위 3칸을 입력하거나 예시 버튼을 누르면 규칙 동작 방식이 여기에 표시됩니다.
      </div>

      <div style="display:flex;gap:8px;justify-content:flex-end;">
        <button class="btn btn-outline" onclick="closeSettings()">닫기</button>
        <button class="btn btn-green" onclick="saveNewPackUI()">➕ 체크 규칙 추가하기</button>
      </div>
    </div>

    <!-- Tab 3: Safe Cache / Temp Storage Cleanup -->
    <div id="settingsPaneCache" style="display:none;">
      <div class="info-box ok" style="margin-bottom:12px;">
        <b>✅ 안전한 임시파일 정리</b><br/>
        아래 <b>변환·임시 작업 캐시</b>만 정리하며, <b>원본 파일·검토 이력·메모·AI 설정·내보낸 결과물(output)은 절대 삭제되지 않습니다.</b><br/>
        <i>(정리 후 같은 프로젝트를 다시 검토하면 필요한 파일만 자동으로 다시 변환됩니다.)</i>
      </div>
      <div id="cacheStatusHost" style="margin-bottom:12px;">용량 계산 중...</div>
      <div id="cacheClearResult" style="display:none;margin-bottom:10px;"></div>
      <div style="display:flex;gap:8px;justify-content:flex-end;">
        <button class="btn btn-outline" onclick="loadCacheStatusUI()">🔄 용량 새로고침</button>
        <button class="btn btn-primary" id="btnClearCache" onclick="clearCacheUI()" style="background:#dc2626;border-color:#dc2626;">🧹 선택한 임시파일 정리하기</button>
      </div>
    </div>

    <!-- Tab 4: Project / Global Ignore Patterns (False-positive memory) -->
    <div id="settingsPaneIgnores" style="display:none;">
      <div class="info-box blue" style="margin-bottom:12px;">
        <b>🙈 반복 예외(오탐) 자동 기억</b><br/>
        검토 상세 화면에서 <b>[🙈 다음에도 제외]</b>를 눌러 등록한 패턴 목록입니다. 같은 프로젝트(또는 전체)를 다시 검토할 때 해당 패턴은 자동으로 <b>제외</b> 처리됩니다.
      </div>
      <div id="ignorePatternsHost" style="max-height:320px;overflow-y:auto;margin-bottom:10px;">목록 불러오는 중...</div>
      <div style="display:flex;justify-content:flex-end;">
        <button class="btn btn-outline" onclick="closeSettings()">닫기</button>
      </div>
    </div>
  </div>
</div>

<!-- Re-review Diff Comparison Modal -->
<div class="modal-bg" id="diffModal" onclick="if(event.target===this) closeDiffModal()">
  <div class="modal" style="width:560px;">
    <div class="modal-hdr">
      <h3 style="margin:0;">🔄 재검토 비교 (1차 검토 vs 현재 수정본)</h3>
      <button class="btn btn-outline" style="padding:3px 9px;" onclick="closeDiffModal()">닫기</button>
    </div>
    <div class="info-box blue">
      현재 열려 있는 수정본 검토 결과와 <b>이전(1차) 검토</b>를 자동 대조해 <b>✅ 해결됨 / 🚨 미반영 / 🆕 신규 발생 / ⏭️ 기존 제외 승계</b>를 판정합니다.<br/>
      <i>(파일명의 _v2, _수정, 날짜 표기 차이나 행 번호 밀림도 자동으로 보정해 비교합니다.)</i>
    </div>
    <div class="form-row">
      <label>① 저장된 검토 이력에서 비교 기준(1차 검토) 선택</label>
      <select id="diffHistorySelect"><option value="">-- 이전 검토 이력 선택 --</option></select>
    </div>
    <div class="form-row">
      <label>또는 ② 저장해 둔 검토 파일(.qto.json)로 비교</label>
      <input type="file" id="diffJsonFile" accept=".json,.qto.json" />
      <div class="hint">파일을 선택하면 위 이력 선택보다 파일이 우선 적용됩니다.</div>
    </div>
    <div class="form-row">
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:600;">
        <input type="checkbox" id="diffInheritChk" checked style="width:auto;" />
        1차 검토의 담당자·팀 메모·❌ 제외(오탐) 판단을 자동으로 이어받기
      </label>
    </div>
    <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:14px;">
      <button class="btn btn-outline" onclick="closeDiffModal()">취소</button>
      <button class="btn btn-primary" onclick="runDiffComparison()">🔍 재검토 비교 실행</button>
    </div>
  </div>
</div>

<!-- Resolved Issues Inspection Modal -->
<div class="modal-bg" id="resolvedModal" onclick="if(event.target===this) closeResolvedModal()">
  <div class="modal" style="width:820px;">
    <div class="modal-hdr">
      <h3 style="margin:0;">✅ 이번 수정본에서 해결된 항목 목록</h3>
      <button class="btn btn-outline" style="padding:3px 9px;" onclick="closeResolvedModal()">닫기</button>
    </div>
    <div id="resolvedModalBody" style="max-height:66vh;overflow-y:auto;"></div>
  </div>
</div>

<div class="toast-box" id="toastBox"></div>

<script>
let SESSION_ID = sessionStorage.getItem('qto_sid');
if (!SESSION_ID) {
  SESSION_ID = 's_' + Math.random().toString(36).slice(2) + Date.now().toString(36);
  sessionStorage.setItem('qto_sid', SESSION_ID);
}

let REPORT = null;
let SELECTED_ID = null;
let HEALTH = {};
let UPDATE_INFO = null;
let ACTIVE_RUN_ID = null;
let HISTORY_RUNS = [];
let VIEW_MODE = 'list';        // 'list' | 'cause' | 'file'
let CORE_ONLY = true;          // Beginner-friendly Core Review mode ON by default
let MINE_ONLY = false;         // Filter issues assigned to current reviewer
let DIFF_STATE = null;         // Active re-review comparison summary
let DIFF_FILTER = '';          // '' | '미반영' | '신규' | '값변경' | '제외승계' | 'active'
let EXPANDED_GROUPS = {};      // Accordion open state per group key
let FAST_ADVANCE = localStorage.getItem('qto_fast_advance') === '1';
let AUTO_SYNC_ON = false;
let AUTO_SYNC_TIMER = null;
let _TOAST_TIMER = null;
let _RUN_GEN = 0;
let _WELCOME_HTML = '';
let APP_MODE = 'qto_cad';      // 'qto_cad' | 'boq_qto'
let BOQ_SEL_PATHS = [];
let QTO_SEL_PATHS = [];
let BOQ_AUTO_DIR = '';
let BOQ_DIFF_FILTER = '';
let _XL_CUR_SIDE = '';         // '' (boq/default) | 'qto'

const DETAIL_ONLY_CATS = new Set([
  '정수단위소수표기', '중간반올림오차', '반올림수식불일치', 'CAD표단위혼용', '연계공종누락확인', '내역수량0항목',
]);
const CAT_DOMAIN_MAP = {
  '수식에러': '수식·집계', '숨김행·열합산': '수식·집계', '숨김행참조': '수식·집계',
  '숨김시트참조': '수식·집계', 'SUM범위누락': '수식·집계', '수식열하드코딩': '수식·집계',
  '타공종셀오참조': '수식·집계', '집계표미반영의심': '수식·집계', '산출식불일치': '수식·집계',
  '중복규격행': '수식·집계', '외부링크불일치': '수식·집계',
  'CAD단위중량오기': '규격·단위·중량', 'CAD표총길이계산오류': '규격·단위·중량', 'CAD할증계산오류': '규격·단위·중량',
  '품셈등급불일치': '규격·단위·중량', '집계표규격불일치': '규격·단위·중량', '레미콘규격불일치': '규격·단위·중량',
  '중량정수반올림오기': '규격·단위·중량', '단위혼용의심': '규격·단위·중량',
  'CAD→엑셀이기오류': '도면↔엑셀', '도면↔수량공법불일치': '도면↔엑셀', '지층심도불일치': '도면↔엑셀',
  '공종물량이상치': '물량·총괄표', '자재↔시공물량불일치': '물량·총괄표', '총괄표물량불일치': '물량·총괄표',
  '내역수식에러': '내역·단가·금액', '내역숨김행합산': '내역·단가·금액', '내역금액산술오류': '내역·단가·금액',
  '내역단가누락': '내역·단가·금액', '내역수량0항목': '내역·단가·금액', '내역↔수량불일치': '내역·단가·금액',
  '내역↔수량단위불일치': '내역·단가·금액', '수량→내역누락': '내역·단가·금액', '내역근거미확인': '내역·단가·금액',
  '동일품목단가불일치': '내역·단가·금액', '일위대가단가불일치': '내역·단가·금액',
  '정수단위소수표기': '반올림·참고', '중간반올림오차': '반올림·참고', '반올림수식불일치': '반올림·참고',
  'CAD표단위혼용': '반올림·참고', '연계공종누락확인': '반올림·참고',
};

function showToast(msg, ms = 2800) {
  const el = document.getElementById('toastBox');
  if (!el) return;
  el.textContent = msg;
  el.classList.add('show');
  if (_TOAST_TIMER) clearTimeout(_TOAST_TIMER);
  _TOAST_TIMER = setTimeout(() => el.classList.remove('show'), ms);
}

function getIssueDomain(i) {
  if (CAT_DOMAIN_MAP[i.category]) return CAT_DOMAIN_MAP[i.category];
  if (i.severity === '참고알림') return '반올림·참고';
  return '수식·집계';
}

function isCoreIssue(i) {
  if (i.severity === '확정오류') return true;
  if (i.severity === '참고알림') return false;
  return !DETAIL_ONLY_CATS.has(i.category);
}

function apiFetch(url, opts = {}) {
  opts.headers = Object.assign({'X-Session-Id': SESSION_ID}, opts.headers || {});
  return fetch(url, opts);
}

function esc(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
    .replace(/\\/g, '&#92;')
    .replace(/\r/g, ' ')
    .replace(/\n/g, ' ');
}

function getReviewerName() {
  return (document.getElementById('reviewerName').value || '').trim() || '담당자';
}

function saveReviewerName() {
  localStorage.setItem('qto_reviewer_name', document.getElementById('reviewerName').value.trim());
  updateKPIs();
  if (MINE_ONLY) renderIssueList();
}

let PACKS_LIST = [];

async function fetchModeHistory(mode = APP_MODE) {
  const res = await apiFetch('/api/history?mode=' + encodeURIComponent(mode || 'qto_cad'));
  const data = await res.json();
  refreshHistoryDropdown(data.runs || []);
  return data.runs || [];
}

function getBoqWelcomeHtml() {
  return `<div class="welcome-card">
    <div id="recentRunsBox" style="display:none;margin-bottom:14px;"></div>
    <h2>💰 내역서 ↔ 수량산출서 검토 모드</h2>
    <div class="info-box ok" style="margin-bottom:12px;">
      <b>수량↔도면 모드와 완전히 분리된 전용 검토 화면입니다.</b><br/>
      원본 내역서·수량산출서 엑셀 파일은 읽기 전용으로만 열람하며 절대 수정하지 않습니다.
    </div>
    <div class="step-card">
      <div class="step-num">1</div>
      <div class="step-body">
        <b>내역서와 수량산출서 선택</b>
        <p>상단 <b>[📄 파일 / 📂 폴더]</b>로 내역서와 수량산출서를 각각 선택하거나, 한 폴더에 같이 있다면 <b>[📁 통합폴더 자동분류]</b>를 누르세요.</p>
      </div>
    </div>
    <div class="step-card">
      <div class="step-num">2</div>
      <div class="step-body">
        <b>[▶ 내역↔수량 검토 실행] 클릭</b>
        <p>금액 산술 검산(수량×단가·재/노/경 합계), 단가 누락, 수량산출서 대비 물량 불일치·단위 오류·누락, <b>예상 공사비 영향(원)</b>, 동일 품목 단가 이원화 및 일위대가 단가를 자동으로 대조합니다.</p>
      </div>
    </div>
    <div class="step-card">
      <div class="step-num">3</div>
      <div class="step-body">
        <b>대조표·공사비 요약 확인 & 수정지시서 저장</b>
        <p><b>[📊 내역서 ↔ 수량 대조표]</b>와 <b>[💰 공사비·단가 요약]</b> 탭을 확인하고, <b>[📥 수정지시서(.xlsx)]</b>·<b>[🌐 공유 리포트(.html)]</b>로 내보내세요.</p>
      </div>
    </div>
    <div class="info-box blue" style="margin-top:6px;">
      <b>💡 기능별 빠른 도움말:</b> 궁금한 버튼이나 탭 위에 <b>마우스 커서를 올린 상태에서 키보드 <kbd class="f1-modal-kbd">F1</kbd></b>을 누르면 그 기능의 설명이 바로 뜹니다.
    </div>
  </div>`;
}

function applyAppModeUI(mode) {
  APP_MODE = (mode === 'boq_qto') ? 'boq_qto' : 'qto_cad';
  const isBoq = APP_MODE === 'boq_qto';

  const hdr = document.getElementById('appHeader');
  if (hdr) hdr.style.background = isBoq ? '#0f766e' : 'var(--primary)';
  const hTitle = document.getElementById('hdrMainTitle');
  if (hTitle) hTitle.textContent = isBoq ? '내역서 ↔ 수량산출서 자동검토 워크벤치' : '수량산출서 자동검토 워크벤치';
  const hSub = document.getElementById('hdrSubTitle');
  if (hSub) hSub.textContent = isBoq
    ? '내역서 금액·단가 검산 · 수량산출서 대조 · 예상 공사비 영향(원) 자동 산출'
    : '엑셀·CAD 수량 자동검토 · 도면 오류위치 표시 · 수정지시서/공유리포트 자동 생성';
  const badge = document.getElementById('modeBadgeTxt');
  if (badge) badge.textContent = isBoq ? '💰 내역서↔수량 모드' : '📐 수량↔도면 모드';

  const qt = document.getElementById('qtoToolbar');
  const bt = document.getElementById('boqToolbar');
  if (qt) qt.style.display = isBoq ? 'none' : 'flex';
  if (bt) bt.style.display = isBoq ? 'flex' : 'none';

  const kLbl = document.getElementById('kFilesLabel');
  if (kLbl) kLbl.textContent = isBoq ? '내역서 / 산출서' : '엑셀 / CAD';
  const costCard = document.getElementById('kpiCostCard');
  if (costCard) costCard.style.display = isBoq ? 'block' : 'none';

  const showEl = (id, on) => { const el = document.getElementById(id); if (el) el.style.display = on ? '' : 'none'; };
  showEl('tabQty', !isBoq);
  showEl('tabCad', !isBoq);
  showEl('tabBoqDiff', isBoq);
  showEl('tabBoqCost', isBoq);

  // Update progress bar step pill names per mode
  const s1 = document.getElementById('pStep1');
  const s2 = document.getElementById('pStep2');
  const s3 = document.getElementById('pStep3');
  const s4 = document.getElementById('pStep4');
  if (isBoq) {
    if (s1) s1.textContent = '① 파일 분류';
    if (s2) s2.textContent = '② 내역·산출서 로드';
    if (s3) s3.textContent = '③ 내역↔수량·단가 대조';
    if (s4) s4.textContent = '④ 금액집계·저장';
  } else {
    if (s1) s1.textContent = '① 파일 탐색';
    if (s2) s2.textContent = '② 엑셀 수량 검토';
    if (s3) s3.textContent = '③ CAD 도면 분석';
    if (s4) s4.textContent = '④ 교차 대조·저장';
  }
}

function openModeGate() {
  const m = document.getElementById('modeGateModal');
  if (m) m.classList.add('open');
}

async function selectAppMode(mode, opts = {}) {
  const m = document.getElementById('modeGateModal');
  if (m) m.classList.remove('open');
  const target = (mode === 'boq_qto') ? 'boq_qto' : 'qto_cad';
  const changed = APP_MODE !== target;
  applyAppModeUI(target);
  if (!opts.keepReport) {
    if (changed || REPORT) {
      await apiFetch('/api/session_clear', { method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}' }).catch(() => {});
    }
    switchTab('issues');
    const emptyPrompt = target === 'boq_qto'
      ? '상단에서 내역서와 수량산출서를 선택하고 [▶ 내역↔수량 검토 실행]을 눌러주세요.'
      : '폴더 선택([찾아보기]) 또는 [ZIP 검토] 후 [검토 실행]을 눌러주세요.';
    resetWorkbenchForNewRun(emptyPrompt, true);
  }
  await fetchModeHistory(target);
  if (!opts.silent) {
    showToast(target === 'boq_qto' ? '💰 내역서 ↔ 수량산출서 검토 모드로 전환되었습니다.' : '📐 수량산출서 ↔ CAD 도면 검토 모드로 전환되었습니다.');
  }
}

async function init() {
  const _prInit = document.getElementById('paneRight');
  if (_prInit && !_WELCOME_HTML) _WELCOME_HTML = _prInit.innerHTML;
  document.getElementById('reviewerName').value = localStorage.getItem('qto_reviewer_name') || '';

  const [preRes, healthRes, histRes] = await Promise.all([
    apiFetch('/api/presets'),
    apiFetch('/api/health'),
    apiFetch('/api/history?mode=qto_cad'),
  ]);
  const pre = await preRes.json();
  HEALTH = await healthRes.json();
  const hist = await histRes.json();

  document.getElementById('verTag').textContent = 'v' + (HEALTH.version || '2.1.0');

  const odaEl = document.getElementById('envOda');
  if (HEALTH.oda_available) {
    odaEl.style.display = 'none';
  } else {
    odaEl.textContent = 'CAD 변환기 미설치';
    odaEl.className = 'env-pill warn';
    odaEl.style.display = 'inline-block';
  }
  const exEl = document.getElementById('envExcel');
  if (HEALTH.excel_com_available) {
    exEl.style.display = 'none';
  } else {
    exEl.textContent = 'Excel 미설치';
    exEl.className = 'env-pill warn';
    exEl.style.display = 'inline-block';
  }
  updateAiBadge(HEALTH.ai);

  if (!HEALTH.is_local_client) {
    document.getElementById('browseBtn').style.display = 'none';
    document.getElementById('openOutBtn').style.display = 'none';
  }

  const sel = document.getElementById('presetSelect');
  const pWrap = document.getElementById('presetWrap');
  sel.innerHTML = '<option value="">-- 샘플/폴더 --</option>';
  pre.projects.forEach(p => {
    const opt = document.createElement('option');
    opt.value = p.path; opt.textContent = p.name;
    sel.appendChild(opt);
  });
  if (pWrap) pWrap.style.display = pre.projects.length > 0 ? 'flex' : 'none';
  if (pre.projects.length > 0 && !document.getElementById('projectDir').value) {
    sel.value = pre.projects[0].path;
    document.getElementById('projectDir').value = pre.projects[0].path;
  }

  PACKS_LIST = pre.packs || [];
  renderPackCheckboxes(PACKS_LIST);
  refreshHistoryDropdown(hist.runs || []);

  // Auto-load shared collaboration run if URL has ?run=<id>, otherwise show startup Mode Chooser!
  const urlParams = new URLSearchParams(window.location.search);
  const sharedRun = urlParams.get('run');
  if (sharedRun && /^\d+$/.test(sharedRun)) {
    await loadHistory(sharedRun);
    document.getElementById('statusPill').textContent = `협업 링크 #${sharedRun} 연결됨`;
    setAutoSync(true, true);
  } else {
    openModeGate();
  }

  // Show startup-once Git update check result (runs strictly 1 time on launch in background)
  if (HEALTH.startup_update && HEALTH.startup_update.checked) {
    showStartupUpdateBanner(HEALTH.startup_update);
  } else {
    apiFetch('/api/startup_update').then(r => r.json()).then(showStartupUpdateBanner).catch(() => {});
  }
}

function showStartupUpdateBanner(info) {
  if (!info) return;
  UPDATE_INFO = info;
  const banner = document.getElementById('updateBanner');
  if (info.updated) {
    banner.style.background = 'linear-gradient(90deg, #15803d, #0f766e)';
    document.getElementById('updateText').textContent = `✅ ${info.message || ('최신 버전 v' + info.current_version + '이 자동 반영되었습니다!')}`;
    document.getElementById('btnApplyUpdate').style.display = 'none';
    document.getElementById('btnOpenRelease').style.display = 'none';
    banner.classList.add('show');
  } else if (info.update_available) {
    const notes = info.notes ? ` — ${info.notes.split('\n')[0].slice(0, 70)}` : '';
    document.getElementById('updateText').textContent = `🔔 새 버전 v${info.latest_version} 이 있습니다! (현재 v${info.current_version})${notes}`;
    document.getElementById('btnApplyUpdate').style.display = info.download_url ? 'inline-block' : 'none';
    document.getElementById('btnOpenRelease').style.display = info.release_url ? 'inline-block' : 'none';
    banner.classList.add('show');
  }
}

function openHelp() { document.getElementById('helpModal').classList.add('open'); }
function closeHelp() { document.getElementById('helpModal').classList.remove('open'); }

function refreshHistoryDropdown(runs) {
  HISTORY_RUNS = runs || [];
  const hsel = document.getElementById('historySelect');
  hsel.innerHTML = '<option value="">🕒 검토 이력</option>';
  HISTORY_RUNS.forEach(r => {
    const opt = document.createElement('option');
    opt.value = r.id;
    opt.textContent = `#${r.id} [${r.date}] ${r.project_name} (${r.issue_count}건)`;
    hsel.appendChild(opt);
  });
  if (ACTIVE_RUN_ID && HISTORY_RUNS.some(r => Number(r.id) === Number(ACTIVE_RUN_ID))) {
    hsel.value = String(ACTIVE_RUN_ID);
  }
  renderRecentRunsCard(HISTORY_RUNS);
  const hModal = document.getElementById('historyModal');
  if (hModal && hModal.classList.contains('open')) {
    renderHistoryModalList();
  }
}

function renderRecentRunsCard(runs) {
  const box = document.getElementById('recentRunsBox');
  if (!box) return;
  if (!runs || !runs.length) {
    box.style.display = 'none';
    return;
  }
  const top5 = runs.slice(0, 5);
  box.style.display = 'block';
  box.innerHTML = `
    <div style="border:1px solid #bfdbfe;background:#eff6ff;border-radius:10px;padding:11px 13px;">
      <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px;flex-wrap:wrap;">
        <b style="font-size:13.5px;color:#1e3a8a;">🕒 최근 검토 이어서 보기 <span style="font-weight:400;font-size:11.5px;color:#475569;">(자동 저장됨 · 클릭하면 다시 검토 없이 바로 열림)</span></b>
        <button type="button" class="btn-danger-sm" onclick="clearAllHistoryRuns()" title="저장된 이전 검토 이력을 모두 삭제합니다">🗑️ 전체 삭제</button>
      </div>
      ${top5.map(r => `
        <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;background:#fff;border:1px solid #dbeafe;border-radius:7px;padding:6px 10px;margin-bottom:5px;font-size:12px;">
          <div style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">
            <b>${esc(r.project_name)}</b>
            <span style="color:#64748b;margin-left:6px;">${esc(r.date)} · 이슈 ${r.issue_count}건</span>
          </div>
          <div style="display:flex;gap:5px;flex-shrink:0;">
            <button class="btn btn-primary" style="padding:3px 9px;font-size:11.5px;" onclick="loadHistory('${r.id}')">▶ 이어서 보기</button>
            <button class="btn-danger-sm" onclick="deleteHistoryRun('${r.id}', '${esc(r.project_name)}')" title="이력 삭제">🗑️</button>
          </div>
        </div>
      `).join('')}
    </div>`;
}

function resetWorkbenchForNewRun(statusMsg, restoreWelcome = false) {
  _RUN_GEN++;
  if (AUTO_SYNC_ON) setAutoSync(false, true);
  closeExportMenu();
  closeCadZoomModal();
  closeExcelZoomModal();
  closeDiffModal();
  closeResolvedModal();

  REPORT = null;
  ACTIVE_RUN_ID = null;
  SELECTED_ID = null;
  FILTERED_ISSUES = [];
  DIFF_STATE = null;
  DIFF_FILTER = '';
  EXPANDED_GROUPS = {};
  MINE_ONLY = false;
  SELECTED_CAD_IDX = null;
  _XL_MODAL_ISSUE_ID = null;

  Object.keys(_XL_PREVIEW_STATE).forEach(k => delete _XL_PREVIEW_STATE[k]);
  Object.keys(_SVG_STATE).forEach(k => delete _SVG_STATE[k]);
  Object.keys(_CAD_SVG_SEQ).forEach(k => { _CAD_SVG_SEQ[k] = (_CAD_SVG_SEQ[k] || 0) + 1; });
  Object.keys(_XL_PREV_SEQ).forEach(k => { _XL_PREV_SEQ[k] = (_XL_PREV_SEQ[k] || 0) + 1; });
  _CAD_GEOM_SEQ++;

  const resetVal = (id, v = '') => { const el = document.getElementById(id); if (el) el.value = v; };
  resetVal('fSev', '');
  resetVal('fSt', '');
  resetVal('fDomain', '');
  resetVal('fSearch', '');
  resetVal('historySelect', '');

  const errC = document.getElementById('kpiErrCard');
  const warnC = document.getElementById('kpiWarnCard');
  if (errC) errC.classList.remove('active-filter');
  if (warnC) warnC.classList.remove('active-filter');
  const mBtn = document.getElementById('mineFilterBtn');
  if (mBtn) mBtn.classList.remove('active');
  document.querySelectorAll('#stFilterRow .st-chip[data-st]').forEach(btn => {
    btn.classList.toggle('active', (btn.dataset.st || '') === '');
  });

  const diffBanner = document.getElementById('diffBanner');
  if (diffBanner) {
    diffBanner.classList.remove('show');
    diffBanner.innerHTML = '';
  }

  // Strip ?run= query parameter if present so browser refresh never resurrects an old run
  try {
    const u = new URL(window.location.href);
    if (u.searchParams.has('run')) {
      u.searchParams.delete('run');
      window.history.replaceState({}, '', u.toString());
    }
  } catch (e) {}

  const setTxt = (id, v) => { const el = document.getElementById(id); if (el) el.textContent = v; };
  ['kExcel', 'kCad', 'kErr', 'kWarn', 'kAcc', 'kDone', 'cadTblCnt',
   'cntStAll', 'cntStPending', 'cntStReq', 'cntStDone', 'cntStExcl', 'cntMine'].forEach(id => setTxt(id, '0'));
  setTxt('progReviewTxt', '처리 0/0');
  const pFill = document.getElementById('progReviewFill');
  if (pFill) pFill.style.width = '0%';
  const qBadge = document.getElementById('qtyWarnBadge');
  if (qBadge) qBadge.innerHTML = '';

  const tbody = document.getElementById('issueTbody');
  if (tbody) {
    tbody.innerHTML = `<tr><td colspan="6" class="empty">${esc(statusMsg || '폴더 선택([찾아보기]) 또는 [ZIP 검토] 후 [검토 실행]을 눌러주세요.')}</td></tr>`;
  }

  const paneR = document.getElementById('paneRight');
  if (paneR) {
    if (restoreWelcome) {
      paneR.innerHTML = APP_MODE === 'boq_qto' ? getBoqWelcomeHtml() : (_WELCOME_HTML || '');
      renderRecentRunsCard(HISTORY_RUNS);
    } else {
      paneR.innerHTML = `<div class="empty">${esc(statusMsg || '새 검토를 실행 중입니다. 이전 검토 결과는 완전히 초기화되었습니다.')}</div>`;
    }
  }

  const cadTbody = document.getElementById('cadTbody');
  if (cadTbody) cadTbody.innerHTML = '';
  const cadDrw = document.getElementById('cadPreviewDrawer');
  if (cadDrw) {
    cadDrw.classList.remove('open');
    cadDrw.innerHTML = '';
  }
  const paneQty = document.getElementById('paneQty');
  if (paneQty) {
    paneQty.innerHTML = `<div class="empty">${esc(statusMsg || '폴더를 선택하고 [▶ 검토 실행]을 완료하면 공종별 물량과 이상치 진단이 표시됩니다.')}</div>`;
  }
  const paneBD = document.getElementById('paneBoqDiff');
  if (paneBD) paneBD.innerHTML = `<div class="empty">${esc(statusMsg || '내역서와 수량산출서를 선택하고 [▶ 내역↔수량 검토 실행]을 누르면 대조표가 표시됩니다.')}</div>`;
  const paneBC = document.getElementById('paneBoqCost');
  if (paneBC) paneBC.innerHTML = `<div class="empty">${esc(statusMsg || '내역서↔수량 검토 완료 후 공사비·단가 요약이 표시됩니다.')}</div>`;
  setTxt('boqCompCnt', '0');
  setTxt('kCostImpact', '0원');
}

async function openHistoryModal() {
  try {
    await fetchModeHistory(APP_MODE);
  } catch (e) {}
  renderHistoryModalList();
  document.getElementById('historyModal').classList.add('open');
}

function closeHistoryModal() {
  const m = document.getElementById('historyModal');
  if (m) m.classList.remove('open');
}

function renderHistoryModalList() {
  const host = document.getElementById('historyModalList');
  if (!host) return;
  if (!HISTORY_RUNS || !HISTORY_RUNS.length) {
    host.innerHTML = '<div class="empty" style="padding:24px;">저장된 이전 검토 이력이 없습니다.</div>';
    return;
  }
  host.innerHTML = HISTORY_RUNS.map(r => {
    const isCur = ACTIVE_RUN_ID && Number(ACTIVE_RUN_ID) === Number(r.id);
    return `<div class="hist-row">
      <div style="min-width:0;flex:1;">
        <div><b>#${r.id} ${esc(r.project_name)}</b> ${isCur ? '<span class="badge b-ok">현재 열람중</span>' : ''}</div>
        <div style="font-size:11px;color:#64748b;margin-top:2px;">${esc(r.date)} · 검출 이슈 ${r.issue_count}건</div>
      </div>
      <div style="display:flex;gap:5px;flex-shrink:0;">
        <button type="button" class="btn btn-primary" style="padding:3px 9px;font-size:11.5px;" onclick="closeHistoryModal();loadHistory('${r.id}')">▶ 열기</button>
        <button type="button" class="btn-danger-sm" onclick="deleteHistoryRun('${r.id}', '${esc(r.project_name)}')">🗑️ 삭제</button>
      </div>
    </div>`;
  }).join('');
}

async function clearCurrentReviewScreen() {
  try {
    await apiFetch('/api/session_clear', { method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}' });
  } catch (e) {}
  closeHistoryModal();
  switchTab('issues');
  resetWorkbenchForNewRun('폴더 선택([찾아보기]) 또는 [ZIP 검토] 후 [검토 실행]을 눌러주세요.', true);
  document.getElementById('statusPill').textContent = '화면 초기화됨';
  showToast('🧹 현재 검토 화면이 깨끗하게 비워졌습니다.');
}

async function clearAllHistoryRuns() {
  const modeLbl = APP_MODE === 'boq_qto' ? '내역서↔수량' : '수량↔도면';
  if (!confirm(`현재 모드(${modeLbl})에 저장된 이전 검토 이력을 모두 삭제하고 현재 화면도 비울까요?\n\n※ 다른 모드의 이력, 원본 엑셀·CAD 파일, output 폴더 결과물은 삭제되지 않습니다.`)) return;
  try {
    const res = await apiFetch('/api/history_clear_all', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ mode: APP_MODE }),
    });
    const data = await res.json();
    if (!res.ok) return alert(data.error || '전체 삭제 실패');
    await apiFetch('/api/session_clear', { method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}' }).catch(() => {});
    HISTORY_RUNS = [];
    resetWorkbenchForNewRun('이전 검토 이력이 모두 삭제되었습니다. 새로 검토를 실행하세요.', true);
    refreshHistoryDropdown([]);
    renderHistoryModalList();
    switchTab('issues');
    document.getElementById('statusPill').textContent = '이전 검토 이력 전체 삭제됨';
    showToast(`🗑️ ${modeLbl} 이전 검토 이력 ${data.deleted || 0}건이 모두 삭제되었습니다.`);
  } catch (e) {
    alert('전체 삭제 오류: ' + e.message);
  }
}

async function deleteHistoryRun(runId, pname) {
  if (!confirm(`'${pname}' 검토 이력을 삭제할까요?`)) return;
  try {
    const res = await apiFetch('/api/history_delete', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ run_id: Number(runId) }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) return alert(data.error || '삭제 실패');
    const wasActive = ACTIVE_RUN_ID && Number(ACTIVE_RUN_ID) === Number(runId);
    const nextRuns = await fetchModeHistory(APP_MODE);
    if (wasActive) {
      await apiFetch('/api/session_clear', { method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}' }).catch(() => {});
      HISTORY_RUNS = nextRuns;
      resetWorkbenchForNewRun('삭제한 검토 이력이 화면에서 비워졌습니다. 새로 검토를 실행하세요.', true);
      switchTab('issues');
    }
    refreshHistoryDropdown(nextRuns);
    showToast(`🗑️ '${pname}' 검토 이력이 삭제되었습니다.`);
  } catch (e) {
    alert('삭제 오류: ' + e.message);
  }
}

async function openReleasePage() {
  if (UPDATE_INFO && UPDATE_INFO.release_url) {
    if (HEALTH.is_local_client) {
      await apiFetch('/api/open_external', {
        method: 'POST', headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({url: UPDATE_INFO.release_url})
      });
    } else {
      window.open(UPDATE_INFO.release_url, '_blank');
    }
  }
}

async function openOutputFolder() {
  await apiFetch('/api/open_external', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({open_output_dir: true})
  });
}

async function applyAutoUpdate() {
  if (!UPDATE_INFO || !UPDATE_INFO.download_url) return openReleasePage();
  if (!confirm(`새 버전(v${UPDATE_INFO.latest_version})으로 업데이트할까요?\n(기존 캐시·결과물·AI 설정·맞춤 체크 규칙은 그대로 보존됩니다)`)) return;
  const btn = document.getElementById('btnApplyUpdate');
  btn.disabled = true;
  btn.textContent = '⏳ 업데이트 중...';
  document.getElementById('statusPill').textContent = '새 버전 다운로드 및 반영 중...';
  try {
    const res = await apiFetch('/api/update_apply', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({
        download_url: UPDATE_INFO.download_url,
        commit_sha: UPDATE_INFO.commit_sha || '',
      })
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '업데이트 실패');
    alert(data.message);
    document.getElementById('updateBanner').classList.remove('show');
    document.getElementById('statusPill').textContent = '업데이트 완료 (재시작 필요)';
  } catch (e) {
    alert('업데이트 실패: ' + e.message);
    btn.disabled = false;
    btn.textContent = '⚡ 업데이트하기';
    document.getElementById('statusPill').textContent = '업데이트 실패';
  }
}

function updateAiBadge(ai) {
  const el = document.getElementById('envAi');
  if (ai && ai.configured) {
    el.textContent = `AI: ${ai.provider}`;
    el.className = 'env-pill ok';
    el.style.display = 'inline-block';
  } else {
    el.style.display = 'none';
  }
}

function renderPackCheckboxes(packs) {
  const box = document.getElementById('packCheckboxes');
  const nonCommon = packs.filter(p => p.pack_id !== 'common_ks');
  box.innerHTML = nonCommon.map(p =>
    `<label><input type="checkbox" class="pack-cb" value="${esc(p.pack_id)}" checked /> ${esc(p.pack_name.replace(' 기준 팩','').replace(' 수량산출',''))}</label>`
  ).join('');
}

function getSelectedPacks() {
  const packs = ['common_ks'];
  document.querySelectorAll('.pack-cb:checked').forEach(cb => packs.push(cb.value));
  return packs;
}

function onPresetChange() {
  const v = document.getElementById('presetSelect').value;
  if (v) document.getElementById('projectDir').value = v;
}

async function pickFolder() {
  document.getElementById('statusPill').textContent = '폴더 선택 창 대기 중...';
  try {
    const res = await apiFetch('/api/pick_folder', {method: 'POST'});
    const data = await res.json();
    if (data.path) {
      document.getElementById('projectDir').value = data.path;
      document.getElementById('statusPill').textContent = '폴더 선택됨';
    } else {
      document.getElementById('statusPill').textContent = '취소됨';
    }
  } catch (e) {
    document.getElementById('statusPill').textContent = '폴더 선택 불가';
  }
}

// Prevent WebView2 / browser accidental drag-and-drop navigation to file:///...
window.addEventListener('dragover', e => e.preventDefault());
window.addEventListener('drop', e => e.preventDefault());

let _PROG_POLL = null;
let _PROG_GEN = 0;
let _PROG_TIMER = null;
let _PROG_HIDE = null;
let _PROG_START = 0;

function updateStepPills(activeStep, isDone) {
  for (let i = 1; i <= 4; i++) {
    const pill = document.getElementById('pStep' + i);
    if (!pill) continue;
    pill.classList.remove('active', 'done');
    if (isDone || i < activeStep) pill.classList.add('done');
    else if (i === activeStep) pill.classList.add('active');
  }
}

function setTradeBadge(txt) {
  const el = document.getElementById('progTrade');
  if (!el) return;
  if (txt) {
    el.textContent = txt;
    el.classList.add('show');
  } else {
    el.textContent = '';
    el.classList.remove('show');
  }
}

function startTopProgress(initialStage, initialDetail) {
  stopTopProgress();
  if (_PROG_HIDE) { clearTimeout(_PROG_HIDE); _PROG_HIDE = null; }
  _PROG_START = Date.now();
  const el = document.getElementById('progressBanner');
  el.className = 'progress-banner show';
  updateStepPills(1, false);
  setTradeBadge('');
  document.getElementById('progStage').textContent = initialStage || '1/4 단계 · 검토 시작 중...';
  document.getElementById('progDetail').textContent = initialDetail || '';
  document.getElementById('progPct').textContent = '2%';
  document.getElementById('progFill').style.width = '2%';
  document.getElementById('progTime').textContent = '경과 0.0초';
  document.getElementById('progEta').textContent = '남은 시간 계산 중...';

  let myProgGen = ++_PROG_GEN;
  _PROG_TIMER = setInterval(() => {
    if (myProgGen !== _PROG_GEN) return;
    const sec = ((Date.now() - _PROG_START) / 1000).toFixed(1);
    document.getElementById('progTime').textContent = `경과 ${sec}초`;
  }, 200);

  _PROG_POLL = setInterval(async () => {
    try {
      const r = await apiFetch('/api/progress');
      const p = await r.json();
      if (myProgGen !== _PROG_GEN) return;
      if (p && p.running) {
        updateStepPills(p.step || 1, false);
        if (p.stage) document.getElementById('progStage').textContent = p.stage;
        setTradeBadge(p.trade || '');
        if (p.detail !== undefined) document.getElementById('progDetail').textContent = p.detail;
        const pct = Math.max(2, Math.min(99, p.percent || 0));
        document.getElementById('progPct').textContent = `${pct}%`;
        document.getElementById('progFill').style.width = `${pct}%`;
        if (p.eta_text) document.getElementById('progEta').textContent = p.eta_text;
        document.getElementById('statusPill').textContent = `${pct}% · ${p.trade || p.stage || '분석 중'}`;
      }
    } catch (e) {}
  }, 300);
}

function stopTopProgress() {
  _PROG_GEN++;
  if (_PROG_POLL) { clearInterval(_PROG_POLL); _PROG_POLL = null; }
  if (_PROG_TIMER) { clearInterval(_PROG_TIMER); _PROG_TIMER = null; }
}

function finishTopProgress(ok, stageText, detailText) {
  stopTopProgress();
  const el = document.getElementById('progressBanner');
  const sec = ((Date.now() - _PROG_START) / 1000).toFixed(1);
  el.className = 'progress-banner show ' + (ok ? 'done' : 'err');
  updateStepPills(4, ok);
  setTradeBadge(ok ? '전체 완료' : '오류');
  document.getElementById('progStage').textContent = (ok ? '✅ ' : '⚠️ ') + stageText;
  document.getElementById('progDetail').textContent = detailText || '';
  document.getElementById('progPct').textContent = ok ? '100%' : '중단';
  document.getElementById('progFill').style.width = '100%';
  document.getElementById('progTime').textContent = `총 ${sec}초`;
  document.getElementById('progEta').textContent = ok ? '완료됨' : '확인 필요';
  _PROG_HIDE = setTimeout(() => { el.classList.remove('show'); }, ok ? 5000 : 7000);
}

async function onZipButtonClick() {
  if (HEALTH && HEALTH.is_local_client) {
    document.getElementById('statusPill').textContent = 'ZIP 파일 선택 창 대기 중...';
    try {
      const pRes = await apiFetch('/api/pick_zip', { method: 'POST' });
      const pData = await pRes.json();
      if (!pData.path) {
        document.getElementById('statusPill').textContent = '취소됨';
        return;
      }
      await runLocalZipPath(pData.path);
    } catch (e) {
      alert('ZIP 선택 오류: ' + e.message);
      document.getElementById('statusPill').textContent = '오류 발생';
    }
  } else {
    document.getElementById('zipUpload').click();
  }
}

async function runLocalZipPath(zipPath) {
  const btn = document.getElementById('runBtn');
  const zbtn = document.getElementById('zipBtn');
  btn.disabled = true;
  if (zbtn) zbtn.disabled = true;
  const fname = zipPath.split(/[\\/]/).pop() || zipPath;
  resetWorkbenchForNewRun(`새 ZIP 파일(${fname})을 처음부터 검토 중입니다... (이전 검토 결과 초기화됨)`);
  const myRunGen = _RUN_GEN;
  startTopProgress('1/4 단계 · ZIP 압축 해제 중...', fname);
  document.getElementById('statusPill').textContent = `ZIP 분석 중... (${fname})`;
  try {
    const res = await apiFetch('/api/run_zip_local', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({
        zip_path: zipPath,
        rule_packs: getSelectedPacks(),
        include_cad: document.getElementById('includeCad').checked,
        print_area_only: document.getElementById('printAreaOnly').checked,
      })
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || 'ZIP 검토 실패');
    if (myRunGen !== _RUN_GEN) return;
    applyReport(data);
    finishTopProgress(true, '검토 완료!', `엑셀 ${data.audited_excel_files.length}개 · CAD ${data.audited_cad_files.length}개 · 이슈 ${data.issues.length}건`);
    await fetchModeHistory(APP_MODE);
  } catch (e) {
    finishTopProgress(false, 'ZIP 검토 중 오류 발생', e.message);
    alert('오류: ' + e.message);
    document.getElementById('statusPill').textContent = '오류 발생';
  } finally {
    btn.disabled = false;
    if (zbtn) zbtn.disabled = false;
  }
}

async function runZipUpload(inputEl) {
  const file = inputEl.files && inputEl.files[0];
  if (!file) return;
  const btn = document.getElementById('runBtn');
  const zbtn = document.getElementById('zipBtn');
  btn.disabled = true;
  if (zbtn) zbtn.disabled = true;
  resetWorkbenchForNewRun(`새 ZIP 파일(${file.name})을 처음부터 검토 중입니다... (이전 검토 결과 초기화됨)`);
  const myRunGen = _RUN_GEN;
  startTopProgress('1/4 단계 · ZIP 전송 및 압축 해제 중...', `${file.name} (${(file.size / 1048576).toFixed(1)}MB)`);
  document.getElementById('statusPill').textContent = `ZIP 분석 중... (${file.name})`;
  try {
    const qs = new URLSearchParams({
      filename: file.name,
      packs: getSelectedPacks().join(','),
      include_cad: document.getElementById('includeCad').checked ? '1' : '0',
      print_area_only: document.getElementById('printAreaOnly').checked ? '1' : '0',
    });
    // Stream File directly without file.arrayBuffer() RAM spike!
    const res = await apiFetch('/api/upload_zip?' + qs.toString(), {
      method: 'POST', headers: {'Content-Type': 'application/zip'}, body: file,
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || 'ZIP 검토 실패');
    if (myRunGen !== _RUN_GEN) return;
    applyReport(data);
    finishTopProgress(true, '검토 완료!', `엑셀 ${data.audited_excel_files.length}개 · CAD ${data.audited_cad_files.length}개 · 이슈 ${data.issues.length}건`);
    await fetchModeHistory(APP_MODE);
  } catch (e) {
    finishTopProgress(false, 'ZIP 검토 중 오류 발생', e.message);
    alert('오류: ' + e.message);
    document.getElementById('statusPill').textContent = '오류 발생';
  } finally {
    btn.disabled = false;
    if (zbtn) zbtn.disabled = false;
    inputEl.value = '';
  }
}

let CURRENT_TAB = 'issues';
let FILTERED_ISSUES = [];

function switchTab(t) {
  CURRENT_TAB = t;
  const setAct = (id, on) => { const el = document.getElementById(id); if (el) el.classList.toggle('active', on); };
  setAct('tabIssues', t === 'issues');
  setAct('tabQty', t === 'qty');
  setAct('tabCad', t === 'cad');
  setAct('tabBoqDiff', t === 'boqDiff');
  setAct('tabBoqCost', t === 'boqCost');
  const setDisp = (id, v) => { const el = document.getElementById(id); if (el) el.style.display = v; };
  setDisp('paneLeft', t === 'issues' ? 'flex' : 'none');
  setDisp('paneRight', t === 'issues' ? 'block' : 'none');
  setDisp('paneQty', t === 'qty' ? 'flex' : 'none');
  setDisp('paneCad', t === 'cad' ? 'flex' : 'none');
  setDisp('paneBoqDiff', t === 'boqDiff' ? 'flex' : 'none');
  setDisp('paneBoqCost', t === 'boqCost' ? 'flex' : 'none');
}

function applyReport(data, opts = {}) {
  const repMode = (data && data.review_mode === 'boq_qto') ? 'boq_qto' : 'qto_cad';
  if (repMode !== APP_MODE) {
    applyAppModeUI(repMode);
    fetchModeHistory(repMode).catch(() => {});
  }
  const prevRunId = ACTIVE_RUN_ID;
  REPORT = data;
  ACTIVE_RUN_ID = (REPORT.stats && REPORT.stats.run_id) ? REPORT.stats.run_id : null;
  const isNewRun = prevRunId !== ACTIVE_RUN_ID;
  if (isNewRun) {
    EXPANDED_GROUPS = {};
    DIFF_FILTER = '';
    BOQ_DIFF_FILTER = '';
    SELECTED_CAD_IDX = null;
    const cadDrw = document.getElementById('cadPreviewDrawer');
    if (cadDrw) cadDrw.style.display = 'none';
    if (REPORT.stats && REPORT.stats.diff_summary) {
      DIFF_STATE = Object.assign({ resolved_issues: [] }, REPORT.stats.diff_summary);
    } else {
      DIFF_STATE = null;
    }
    // Auto-fallback to All mode if a project has only detail/reference issues
    const hasCore = (REPORT.issues || []).some(isCoreIssue);
    if (CORE_ONLY && !hasCore && (REPORT.issues || []).length > 0) {
      CORE_ONLY = false;
    }
  }
  updateKPIs();
  renderDiffBanner();
  renderIssueList();
  if (!SELECTED_ID || !REPORT.issues.some(x => x.issue_id === SELECTED_ID) || (isNewRun && FILTERED_ISSUES.length && !FILTERED_ISSUES.some(x => x.issue_id === SELECTED_ID))) {
    SELECTED_ID = FILTERED_ISSUES.length
      ? FILTERED_ISSUES[0].issue_id
      : (REPORT.issues.length ? REPORT.issues[0].issue_id : null);
    renderIssueList();
  }
  if (APP_MODE === 'boq_qto') {
    renderBoqDiffTab();
    renderBoqCostTab();
  } else {
    renderQtyDashboard();
    renderCadTables();
  }
  if (!opts.skipDetail) renderDetail();
  if (!opts.silent) {
    const ignCnt = (REPORT.stats && REPORT.stats.auto_ignored_count) || 0;
    const ignTxt = ignCnt > 0 ? ` · 자동제외 ${ignCnt}건` : '';
    document.getElementById('statusPill').textContent = `완료 (${REPORT.stats.elapsed_sec || 0}초, ${REPORT.issues.length}건${ignTxt})`;
  }
}

function fmtNum(v, d = 1) {
  if (v === null || v === undefined || v === '' || isNaN(Number(v))) return '-';
  const n = Number(v);
  if (Math.abs(n) < 1e-6) return '-';
  return n.toLocaleString('ko-KR', { minimumFractionDigits: 0, maximumFractionDigits: d });
}

function renderQtyDashboard() {
  const pane = document.getElementById('paneQty');
  const badge = document.getElementById('qtyWarnBadge');
  if (!pane) return;
  const qa = (REPORT && REPORT.quantity_analysis) ? REPORT.quantity_analysis : null;
  if (!qa || !qa.trades || !qa.trades.length) {
    if (badge) badge.innerHTML = '';
    pane.innerHTML = `<div class="empty">집계 가능한 공종별 수량 집계표가 아직 없습니다. (이전 버전에서 저장한 검토 파일이라면 [▶ 검토 실행]을 다시 눌러 공종별 물량 분석을 생성하세요.)</div>`;
    return;
  }

  const anoms = qa.anomalies || [];
  const tots = qa.totals || {};
  const effLen = Number(qa.user_length_m || qa.detected_length_m || 0) || 0;
  const scaleNote = qa.scale_note || '';
  const perM = (v, d = 2) => (effLen > 0 && v > 0) ? `${fmtNum(v / effLen, d)}` : null;

  // Per-meter live outlier check when user enters length (computed before badge & total verdict!)
  const liveAnoms = [...anoms];
  if (effLen >= 5 && qa.user_length_m && qa.user_length_m !== qa.detected_length_m) {
    if (tots.concrete_m3 / effLen > 180) {
      liveAnoms.push({ trade: '프로젝트 전체', level: '이상치', category: '연장대비 이상치', metric: `콘크리트 ${fmtNum(tots.concrete_m3 / effLen, 1)} ㎥/m`, message: `입력 연장(${effLen}m) 대비 m당 콘크리트가 매우 큽니다 — 연장 단위 또는 중복 집계 여부를 확인하세요.` });
    }
    if (tots.rebar_ton / effLen > 35) {
      liveAnoms.push({ trade: '프로젝트 전체', level: '이상치', category: '연장대비 이상치', metric: `철근 ${fmtNum(tots.rebar_ton / effLen, 2)} ton/m`, message: `입력 연장(${effLen}m) 대비 m당 철근량이 매우 큽니다 — 단위(kg↔ton) 또는 연장 입력값을 확인하세요.` });
    }
  }

  if (badge) {
    badge.innerHTML = liveAnoms.length
      ? `<span class="qty-pill ${liveAnoms.some(a => a.level === '이상치') ? 'err' : 'warn'}" style="margin-left:4px;">이상치·확인 ${liveAnoms.length}</span>`
      : `<span class="qty-pill ok" style="margin-left:4px;">적정</span>`;
  }

  const kpiHtml = `
    <div class="qty-kpis">
      <div class="qty-kpi">
        <div class="ql">총 콘크리트 (철근+무근)</div>
        <div class="qv">${fmtNum(tots.concrete_m3, 1)} <span style="font-size:12px;font-weight:600;">㎥</span></div>
        <div class="qs">${perM(tots.concrete_m3, 2) ? `연장당 <b>${perM(tots.concrete_m3, 2)} ㎥/m</b>` : '연장 입력 시 m당 산출'} ${tots.concrete_plain_m3 > 0 ? `· 무근 ${fmtNum(tots.concrete_plain_m3,1)}㎥` : ''}</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">총 철근량 (정미)</div>
        <div class="qv">${fmtNum(tots.rebar_ton, 2)} <span style="font-size:12px;font-weight:600;">ton</span></div>
        <div class="qs">${perM(tots.rebar_ton, 3) ? `연장당 <b>${perM(tots.rebar_ton, 3)} t/m</b>` : ''}${tots.rebar_ratio_kg_m3 ? ` · 전체 철근비 <b>${tots.rebar_ratio_kg_m3} kg/㎥</b>` : ''}</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">총 거푸집</div>
        <div class="qv">${fmtNum(tots.formwork_m2, 1)} <span style="font-size:12px;font-weight:600;">㎡</span></div>
        <div class="qs">${perM(tots.formwork_m2, 2) ? `연장당 <b>${perM(tots.formwork_m2, 2)} ㎡/m</b>` : ''}${tots.formwork_ratio_m2_m3 ? ` · 전체 거푸집비 <b>${tots.formwork_ratio_m2_m3} ㎡/㎥</b>` : ''}</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">총 토공 (터파기 / 되메우기 / 잔토)</div>
        <div class="qv">${fmtNum(tots.excavation_m3, 1)} <span style="font-size:12px;font-weight:600;">㎥</span></div>
        <div class="qs">되메우기 ${fmtNum(tots.backfill_m3, 1)} · 잔토 ${fmtNum(tots.spoil_m3, 1)}㎥${perM(tots.excavation_m3, 1) ? ` · <b>${perM(tots.excavation_m3, 1)} ㎥/m</b>` : ''}</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">주요 강재 · 기타</div>
        <div class="qv">${tots.steel_ton > 0 ? fmtNum(tots.steel_ton, 2) + ' <span style="font-size:12px;font-weight:600;">ton</span>' : (tots.waterproof_m2 > 0 ? fmtNum(tots.waterproof_m2, 1) + ' <span style="font-size:12px;font-weight:600;">㎡</span>' : '-')}</div>
        <div class="qs">${tots.shotcrete_m3 > 0 ? `숏크리트 ${fmtNum(tots.shotcrete_m3,1)}㎥ · ` : ''}${tots.waterproof_m2 > 0 ? `방수 ${fmtNum(tots.waterproof_m2,1)}㎡` : ''}${tots.pavement_m2 > 0 ? ` · 포장 ${fmtNum(tots.pavement_m2,1)}㎡` : ''}${tots.cad_rebar_total_ton > 0 ? ` · CAD철근 ${fmtNum(tots.cad_rebar_total_ton,1)}t` : ''}</div>
      </div>
    </div>`;

  const anomHtml = liveAnoms.length
    ? `<div class="qty-anom-box">${liveAnoms.map(a => `
        <div class="qty-anom-card ${a.level === '이상치' ? 'err' : ''}">
          <b>[${esc(a.trade)}] ${esc(a.category)}</b>
          <span style="margin-left:6px;font-weight:700;">(${esc(a.metric)})</span><br/>
          ${esc(a.message)}
        </div>`).join('')}</div>`
    : `<div class="qty-anom-card ok"><b>✅ 공종별 물량·원단위·토공 수지 및 총괄표 대조에서 특이 이상치가 발견되지 않았습니다.</b></div>`;

  const tradeRowsHtml = qa.trades.map(t => {
    const vCls = t.verdict === '이상치 의심' ? 'err' : (t.verdict === '확인 필요' ? 'warn' : 'ok');
    const extras = [];
    if (t.steel_ton > 0) extras.push(`강재 ${fmtNum(t.steel_ton, 2)}t`);
    if (t.shotcrete_m3 > 0) extras.push(`숏크리트 ${fmtNum(t.shotcrete_m3, 1)}㎥`);
    if (t.waterproof_m2 > 0) extras.push(`방수 ${fmtNum(t.waterproof_m2, 1)}㎡`);
    if (t.pavement_m2 > 0) extras.push(`포장 ${fmtNum(t.pavement_m2, 1)}㎡`);
    if (t.grouting_qty > 0) extras.push(`주입 ${fmtNum(t.grouting_qty, 1)}${t.grouting_unit || ''}`);
    if (!extras.length && t.other_items && t.other_items.length) {
      t.other_items.slice(0, 2).forEach(o => extras.push(`${o.name} ${fmtNum(o.qty, 1)}${o.unit}`));
    }
    const earthParts = [];
    if (t.excavation_m3 > 0) earthParts.push(`굴착 ${fmtNum(t.excavation_m3, 1)}`);
    if (t.backfill_m3 > 0) earthParts.push(`되메움 ${fmtNum(t.backfill_m3, 1)}`);
    if (t.spoil_m3 > 0) earthParts.push(`잔토 ${fmtNum(t.spoil_m3, 1)}`);
    const perMParts = [];
    if (effLen > 0) {
      if (t.concrete_m3 > 0) perMParts.push(`콘 ${fmtNum(t.concrete_m3 / effLen, 2)}㎥/m`);
      if (t.rebar_ton > 0) perMParts.push(`철 ${fmtNum(t.rebar_ton / effLen, 3)}t/m`);
      if (t.excavation_m3 > 0) perMParts.push(`토 ${fmtNum(t.excavation_m3 / effLen, 1)}㎥/m`);
    }
    const tip = (t.flags && t.flags.length) ? t.flags.map(f => f.message).join('\n') : (t.sheets_used || []).join(', ');
    return `<tr title="${esc(tip)}">
      <td><b>${esc(t.trade)}</b><div style="font-size:10.5px;color:#64748b;">${esc((t.files || []).slice(0, 2).join(', '))}${(t.files || []).length > 2 ? ` 외 ${t.files.length - 2}` : ''}</div></td>
      <td>${t.concrete_m3 > 0 ? `<b>${fmtNum(t.concrete_m3, 1)}</b><span class="qty-share">(${t.concrete_share_pct}%)</span>` : '-'}</td>
      <td>${t.rebar_ton > 0 ? `<b>${fmtNum(t.rebar_ton, 2)}</b><span class="qty-share">(${t.rebar_share_pct}%)</span>` : '-'}</td>
      <td>${t.formwork_m2 > 0 ? fmtNum(t.formwork_m2, 1) : '-'}</td>
      <td style="font-size:11.5px;text-align:left;">${earthParts.length ? earthParts.join(' / ') : '-'}</td>
      <td style="font-size:11.5px;text-align:left;">${extras.length ? esc(extras.join(', ')) : '-'}</td>
      <td>${t.rebar_ratio_kg_m3 !== null && t.rebar_ratio_kg_m3 !== undefined ? `<b>${t.rebar_ratio_kg_m3}</b>` : '-'}</td>
      <td>${t.formwork_ratio_m2_m3 !== null && t.formwork_ratio_m2_m3 !== undefined ? `<b>${t.formwork_ratio_m2_m3}</b>` : '-'}</td>
      <td style="font-size:11.5px;text-align:left;">${perMParts.length ? perMParts.join(' · ') : (effLen > 0 ? '-' : '<span style="color:#94a3b8;">연장 미입력</span>')}</td>
      <td><span class="qty-pill ${vCls}">${esc(t.verdict)}</span></td>
    </tr>`;
  }).join('');

  const masterRowsHtml = (qa.master_comparisons || []).map(m => `
    <tr class="master-row">
      <td>📑 총괄자재집계표 대조<div style="font-size:10.5px;color:#64748b;">${esc((m.files || []).slice(0, 2).join(', '))}</div></td>
      <td>${fmtNum(m.concrete_m3, 1)}</td>
      <td>${fmtNum(m.rebar_ton, 2)}</td>
      <td>-</td>
      <td style="text-align:left;font-size:11px;color:#64748b;">공종합계 대비 대조용</td>
      <td style="text-align:left;font-size:11.5px;">${m.steel_ton > 0 ? `강재 ${fmtNum(m.steel_ton, 2)}t` : '-'}</td>
      <td>-</td><td>-</td><td>-</td>
      <td><span class="qty-pill ok">참고대조</span></td>
    </tr>`).join('');

  const specChips = (qa.concrete_by_spec || []).map(x => `<span class="qty-chip">레미콘 <b>${esc(x.spec)}</b>: ${fmtNum(x.m3, 1)} ㎥</span>`).join('');
  const diaChips = (qa.rebar_by_dia || []).map(x => `<span class="qty-chip">철근 <b>${esc(x.dia)}</b>: ${fmtNum(x.ton, 2)} t</span>`).join('');
  const cn = qa.cad_notes || {};
  const cadNoteChips = [
    ...(cn.concrete_specs || []).map(x => `<span class="qty-chip">도면 콘크리트 <b>${esc(x)}</b></span>`),
    ...(cn.rebar_grades || []).map(x => `<span class="qty-chip">철근강종 <b>${esc(x)}</b></span>`),
    ...(cn.steel_grades || []).map(x => `<span class="qty-chip">강재 <b>${esc(x)}</b></span>`),
  ].join('');
  const aiText = qa.ai_deep_review || '';

  pane.innerHTML = `
    <div class="qty-toolbar">
      <label data-help="qty_len">📏 프로젝트 연장 (m):
        <input type="number" id="qtyLenInput" min="0" step="0.1" value="${effLen > 0 ? effLen : ''}" placeholder="예: 250" style="width:110px;" />
      </label>
      <label data-help="qty_len">🏗️ 규모·단면 메모 (선택):
        <input type="text" id="qtyScaleInput" value="${esc(scaleNote)}" placeholder="예: 2열 박스 4.0×3.5m / 수직구 Φ10m 3개소" style="width:260px;" />
      </label>
      <button class="btn btn-primary" data-help="qty_len" style="padding:5px 12px;font-size:12px;" onclick="applyUserLength()">📐 연장·규모 반영</button>
      <span style="font-size:11.5px;color:#64748b;">${esc(qa.length_source || '')}</span>
      <button class="btn btn-outline" id="btnAiDeep" data-help="ai_deep" style="margin-left:auto;padding:5px 12px;font-size:12px;border-color:#818cf8;color:#3730a3;font-weight:700;" onclick="runAiDeepReview()">🤖 AI 시니어 감리 심층 진단</button>
    </div>

    ${kpiHtml}

    <div>
      <div class="qty-sec-title"><span>🚨 이상치 · 공학적 정합성 자동 진단</span><span style="font-size:11.5px;font-weight:500;color:#64748b;">고정 기준범위 나열 없이 실제 이상치·불일치 항목만 선별 표시합니다</span></div>
      ${anomHtml}
    </div>

    <div>
      <div class="qty-sec-title"><span>📋 공종별 주요 자재 집계 · 비중 · 원단위 현황</span><span style="font-size:11.5px;font-weight:500;color:#64748b;">행에 마우스를 올리면 집계 시트와 상세 진단 내용을 볼 수 있습니다</span></div>
      <div class="qty-tbl-wrap">
        <table class="qty-tbl">
          <thead>
            <tr>
              <th>공종</th>
              <th>콘크리트 (㎥)</th>
              <th>철근 (ton)</th>
              <th>거푸집 (㎡)</th>
              <th style="text-align:left;">토공 (㎥)</th>
              <th style="text-align:left;">강재·기타 주요자재</th>
              <th>철근비<br/>(kg/㎥)</th>
              <th>거푸집비<br/>(㎡/㎥)</th>
              <th style="text-align:left;">연장당 (m당)</th>
              <th>판정</th>
            </tr>
          </thead>
          <tbody>
            ${tradeRowsHtml}
            <tr class="tot-row">
              <td>전체 공종 합계</td>
              <td>${fmtNum(tots.concrete_m3, 1)} <span class="qty-share">(100%)</span></td>
              <td>${fmtNum(tots.rebar_ton, 2)} <span class="qty-share">(100%)</span></td>
              <td>${fmtNum(tots.formwork_m2, 1)}</td>
              <td style="text-align:left;font-size:11.5px;">굴착 ${fmtNum(tots.excavation_m3, 1)} / 되메움 ${fmtNum(tots.backfill_m3, 1)} / 잔토 ${fmtNum(tots.spoil_m3, 1)}</td>
              <td style="text-align:left;font-size:11.5px;">${tots.steel_ton > 0 ? `강재 ${fmtNum(tots.steel_ton, 2)}t` : '-'}</td>
              <td>${tots.rebar_ratio_kg_m3 ?? '-'}</td>
              <td>${tots.formwork_ratio_m2_m3 ?? '-'}</td>
              <td style="text-align:left;font-size:11.5px;">${effLen > 0 ? `콘 ${fmtNum(tots.concrete_m3 / effLen, 2)}㎥/m · 철 ${fmtNum(tots.rebar_ton / effLen, 3)}t/m` : '-'}</td>
              <td>${liveAnoms.length ? `<span class="qty-pill warn">확인 ${liveAnoms.length}건</span>` : '<span class="qty-pill ok">적정</span>'}</td>
            </tr>
            ${masterRowsHtml}
          </tbody>
        </table>
      </div>
    </div>

    ${(specChips || diaChips || cadNoteChips) ? `
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:12px;">
      <div style="background:#fff;border:1px solid var(--border);border-radius:8px;padding:10px 12px;">
        <div style="font-size:12px;font-weight:700;color:var(--primary);margin-bottom:5px;">🧱 규격별 레미콘 집계</div>
        <div class="qty-chips">${specChips || '<span style="font-size:11.5px;color:#94a3b8;">규격 구분 없음</span>'}</div>
      </div>
      <div style="background:#fff;border:1px solid var(--border);border-radius:8px;padding:10px 12px;">
        <div style="font-size:12px;font-weight:700;color:var(--primary);margin-bottom:5px;">🔩 직경별 철근 집계</div>
        <div class="qty-chips">${diaChips || '<span style="font-size:11.5px;color:#94a3b8;">직경 구분 없음</span>'}</div>
      </div>
      ${cadNoteChips ? `
      <div style="background:#fff;border:1px solid var(--border);border-radius:8px;padding:10px 12px;">
        <div style="font-size:12px;font-weight:700;color:var(--primary);margin-bottom:5px;">📐 CAD 도면 주기 추출 (${cn.drawing_count || 0}개 도면)</div>
        <div class="qty-chips">${cadNoteChips}</div>
      </div>` : ''}
    </div>` : ''}

    <div class="ai-deep-box" id="aiDeepBox">
      <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">
        <b style="color:#3730a3;font-size:13.5px;">🤖 AI 시니어 감리 심층 진단 소견</b>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span style="font-size:11px;color:#64748b;">${aiText ? `${qa.ai_deep_model ? `사용 모델: ${esc(qa.ai_deep_model)} · ` : ''}공종별 세부 품목(BOM)·CAD 도면 주기·오류 통계를 근거로 생성됨 (엑셀·HTML 함께 저장)` : '선택 기능 · 상단 [⚙️ 설정]에서 AI 연결 시 실행 가능'}</span>
          ${aiText ? `<button class="btn btn-outline" style="padding:3px 9px;font-size:11px;" onclick="copyAiReviewText()">📋 소견 복사</button>` : ''}
        </div>
      </div>
      ${aiText
        ? `<div class="ai-deep-body" id="aiDeepBody">${renderAiStructuredHtml(aiText)}</div>`
        : `<div class="ai-deep-body" id="aiDeepBody" style="color:#475569;font-size:12px;">위 <b>[🤖 AI 시니어 감리 심층 진단]</b> 버튼을 누르면 기본 검토 결과에 더해 아래 4가지를 <b>섹션별 카드·표 형식</b>으로 정리해 줍니다.<br/>
• <b>[1] 공종별 물량·규모 타당성</b>: 입력한 연장·규모 대비 공종별 콘크리트·철근·거푸집·토공 비중 및 이상치 진단<br/>
• <b>[2] 세부 품목(BOM) 누락·품셈 점검</b>: 각 공종 실제 품목 리스트를 보고 빠진 연계·부대 품목과 품셈 규격 적정성 지적<br/>
• <b>[3] CAD 도면 주기 ↔ 산출서 교차 점검</b>: 도면에서 추출한 설계강도(fck)·철근강종(SD)·강재·일반사항과 산출서 불일치 확인<br/>
• <b>[4] 우선 조치 TOP 3 & 설계사 질의 포인트</b>: 검토 결과는 자동저장 및 <b>수정지시서(.xlsx)·공유 리포트(.html)</b>에 함께 포함됨</div>`}
    </div>
  `;
}

function fmtAiInline(s) {
  let out = esc(s);
  out = out.replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
  out = out.replace(/`([^`]+)`/g, '<code style="background:#f1f5f9;padding:1px 4px;border-radius:3px;font-size:11.5px;">$1</code>');
  return out;
}

function renderAiBlockLines(lines) {
  let html = '';
  let inUl = false;
  let i = 0;
  const closeUl = () => { if (inUl) { html += '</ul>'; inUl = false; } };
  while (i < lines.length) {
    const ln = lines[i].trim();
    if (!ln) { closeUl(); i++; continue; }
    // Markdown table block
    if (ln.startsWith('|') && ln.endsWith('|') && i + 1 < lines.length && /^\|[\s:\-\|]+\|$/.test(lines[i + 1].trim())) {
      closeUl();
      const parseRow = r => r.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim());
      const hdrs = parseRow(ln);
      i += 2;
      const bodyRows = [];
      while (i < lines.length && lines[i].trim().startsWith('|') && lines[i].trim().endsWith('|')) {
        bodyRows.push(parseRow(lines[i]));
        i++;
      }
      html += `<table class="ai-md-tbl"><thead><tr>${hdrs.map(h => `<th>${fmtAiInline(h)}</th>`).join('')}</tr></thead><tbody>`
        + bodyRows.map(r => `<tr>${r.map(c => `<td>${fmtAiInline(c)}</td>`).join('')}</tr>`).join('')
        + '</tbody></table>';
      continue;
    }
    // Bullet line
    const mBul = ln.match(/^(?:[-*•]|(?:\d+\.))\s+(.*)$/);
    if (mBul) {
      if (!inUl) { html += '<ul>'; inUl = true; }
      html += `<li>${fmtAiInline(mBul[1])}</li>`;
      i++;
      continue;
    }
    // Sub-heading inside section
    if (/^#{1,4}\s+/.test(ln)) {
      closeUl();
      html += `<p style="font-weight:700;color:#1e3a8a;margin-top:8px;">${fmtAiInline(ln.replace(/^#{1,4}\s+/, ''))}</p>`;
      i++;
      continue;
    }
    closeUl();
    html += `<p>${fmtAiInline(ln)}</p>`;
    i++;
  }
  closeUl();
  return html;
}

function renderAiStructuredHtml(rawText) {
  const lines = String(rawText || '').replace(/\r\n/g, '\n').split('\n');
  const secRe = /^(?:#{1,4}\s*)?(?:\*\*)?(\[[1-9]\][^\n]*?)(?:\*\*)?\s*$/;
  const sections = [];
  let cur = { title: '', lines: [] };
  for (const ln of lines) {
    const m = ln.trim().match(secRe);
    if (m) {
      if (cur.title || cur.lines.some(x => x.trim())) sections.push(cur);
      cur = { title: m[1].replace(/\*\*/g, '').trim(), lines: [] };
    } else {
      cur.lines.push(ln);
    }
  }
  if (cur.title || cur.lines.some(x => x.trim())) sections.push(cur);

  if (sections.length <= 1 && !sections[0]?.title) {
    return `<div class="ai-sec-card"><div class="ai-sec-content">${renderAiBlockLines(lines)}</div></div>`;
  }
  const icons = { '1': '📊', '2': '🔍', '3': '📐', '4': '🚨' };
  return `<div class="ai-sec-grid">${sections.map(s => {
    const mNum = s.title.match(/^\[(\d+)\]/);
    const ic = mNum ? (icons[mNum[1]] || '📌') : '📌';
    const body = renderAiBlockLines(s.lines);
    if (!s.title) return `<div class="ai-sec-card"><div class="ai-sec-content">${body}</div></div>`;
    return `<div class="ai-sec-card"><div class="ai-sec-hdr">${ic} ${esc(s.title)}</div><div class="ai-sec-content">${body || '<p style="color:#64748b;">특이사항 없음</p>'}</div></div>`;
  }).join('')}</div>`;
}

function copyAiReviewText() {
  const txt = REPORT && REPORT.quantity_analysis ? (REPORT.quantity_analysis.ai_deep_review || '') : '';
  if (!txt) return;
  const clean = txt.replace(/\*\*/g, '').replace(/^#{1,4}\s+/gm, '');
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(clean)
      .then(() => alert('AI 심층 진단 소견이 클립보드에 복사되었습니다.'))
      .catch(() => prompt('아래 텍스트를 복사하세요:', clean));
  } else {
    prompt('아래 텍스트를 복사하세요:', clean);
  }
}

async function applyUserLength() {
  if (!REPORT || !REPORT.quantity_analysis) return;
  const rawLen = document.getElementById('qtyLenInput').value.trim();
  const scaleNote = document.getElementById('qtyScaleInput').value.trim();
  const lenVal = rawLen ? parseFloat(rawLen) : null;
  if (rawLen && (isNaN(lenVal) || lenVal <= 0)) {
    return alert('프로젝트 연장은 0보다 큰 숫자(m)로 입력해 주세요.');
  }
  REPORT.quantity_analysis.user_length_m = lenVal;
  REPORT.quantity_analysis.scale_note = scaleNote;
  renderQtyDashboard();
  try {
    await apiFetch('/api/qty_meta', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ user_length_m: lenVal, scale_note: scaleNote })
    });
  } catch (e) {}
}

async function runAiDeepReview() {
  if (!REPORT || !REPORT.quantity_analysis) return alert('먼저 검토를 실행해 주세요.');
  const btn = document.getElementById('btnAiDeep');
  const rawLen = document.getElementById('qtyLenInput')?.value.trim();
  const scaleNote = document.getElementById('qtyScaleInput')?.value.trim() || '';
  const lenVal = rawLen ? parseFloat(rawLen) : null;
  if (rawLen && (isNaN(lenVal) || lenVal <= 0)) {
    return alert('프로젝트 연장은 0보다 큰 숫자(m)로 입력해 주세요.');
  }
  if (btn) { btn.disabled = true; btn.textContent = '🤖 AI 심층 진단 분석 중...'; }
  try {
    const res = await apiFetch('/api/ai_deep_review', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ user_length_m: lenVal, scale_note: scaleNote })
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || 'AI 심층 진단 실패');
    REPORT.quantity_analysis.ai_deep_review = data.text;
    if (data.model) REPORT.quantity_analysis.ai_deep_model = data.model;
    if (lenVal) REPORT.quantity_analysis.user_length_m = lenVal;
    REPORT.quantity_analysis.scale_note = scaleNote;
    renderQtyDashboard();
    document.getElementById('aiDeepBox')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) {
    alert(e.message);
  } finally {
    const b2 = document.getElementById('btnAiDeep');
    if (b2) { b2.disabled = false; b2.textContent = '🤖 AI 시니어 감리 심층 진단'; }
  }
}

async function runReview() {
  const pdir = document.getElementById('projectDir').value.trim();
  if (!pdir) return alert('폴더 경로를 입력하거나 [찾아보기]/[ZIP 검토]를 이용하세요.');
  const btn = document.getElementById('runBtn');
  const zbtn = document.getElementById('zipBtn');
  btn.disabled = true;
  if (zbtn) zbtn.disabled = true;
  resetWorkbenchForNewRun('선택한 폴더를 처음부터 다시 검토 중입니다... (이전 검토 결과 완전 초기화됨)');
  const myRunGen = _RUN_GEN;
  startTopProgress('1/4 단계 · 검토 시작 중...', pdir);
  document.getElementById('statusPill').textContent = '검토 실행 중...';
  try {
    const res = await apiFetch('/api/run', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({
        project_dir: pdir,
        rule_packs: getSelectedPacks(),
        include_cad: document.getElementById('includeCad').checked,
        print_area_only: document.getElementById('printAreaOnly').checked
      })
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '실행 실패');
    if (myRunGen !== _RUN_GEN) return;
    applyReport(data);
    finishTopProgress(true, '검토 완료!', `엑셀 ${data.audited_excel_files.length}개 · CAD ${data.audited_cad_files.length}개 · 이슈 ${data.issues.length}건`);
    await fetchModeHistory(APP_MODE);
  } catch (e) {
    finishTopProgress(false, '검토 중 오류 발생', e.message);
    alert('오류: ' + e.message);
    document.getElementById('statusPill').textContent = '오류 발생';
  } finally {
    btn.disabled = false;
    if (zbtn) zbtn.disabled = false;
  }
}

async function loadHistory(runId) {
  if (!runId) return;
  const myRunGen = ++_RUN_GEN;
  document.getElementById('statusPill').textContent = '이력 불러오는 중...';
  try {
    const res = await apiFetch('/api/history_load?id=' + encodeURIComponent(runId));
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '이력 불러오기 실패';
      return alert(data.error || '불러오기 실패');
    }
    if (myRunGen !== _RUN_GEN) return;
    applyReport(data);
    const hsel = document.getElementById('historySelect');
    if (hsel) hsel.value = String(runId);
  } catch (e) {
    document.getElementById('statusPill').textContent = '이력 불러오기 오류';
    alert('이력 불러오기 오류: ' + e.message);
  }
}

async function syncSharedRun(silent = false) {
  if (!ACTIVE_RUN_ID) {
    if (!silent) alert('먼저 검토를 실행하거나 이력을 불러오세요.');
    return;
  }
  const myRunGen = _RUN_GEN;
  const targetRid = ACTIVE_RUN_ID;
  try {
    const res = await apiFetch('/api/history_load?id=' + encodeURIComponent(String(targetRid)));
    const data = await res.json();
    if (myRunGen !== _RUN_GEN || ACTIVE_RUN_ID !== targetRid) return;
    if (!res.ok) {
      if (!silent) alert(data.error || '동기화 실패');
      return;
    }
    // Detect changes from teammates when running silently
    let changedCnt = 0;
    if (silent && REPORT && REPORT.issues && data.issues) {
      const oldMap = {};
      REPORT.issues.forEach(x => { oldMap[x.issue_id] = `${x.status}|${x.accepted}|${x.assignee}|${x.comment}|${x.instruction}`; });
      data.issues.forEach(x => {
        const sig = `${x.status}|${x.accepted}|${x.assignee}|${x.comment}|${x.instruction}`;
        if (oldMap[x.issue_id] !== sig) changedCnt++;
      });
      if (changedCnt === 0) return;
    }
    const ae = document.activeElement;
    const typingInDetail = ae && ['INPUT', 'TEXTAREA'].includes(ae.tagName) && ae.closest && ae.closest('#paneRight');
    applyReport(data, { silent: true, skipDetail: !!typingInDetail });
    if (silent && changedCnt > 0) {
      showToast(`🔄 팀원 변경사항 ${changedCnt}건이 자동 반영되었습니다.`);
    } else if (!silent) {
      document.getElementById('statusPill').textContent = `공유 건 #${ACTIVE_RUN_ID} 최신 동기화 완료`;
      showToast(`🔄 공유 건 #${ACTIVE_RUN_ID} 최신 동기화 완료`);
    }
  } catch (e) {
    if (!silent) alert('동기화 오류: ' + e.message);
  }
}

function toggleExportMenu(ev) {
  if (ev) ev.stopPropagation();
  const m = document.getElementById('exportMenu');
  if (m) m.classList.toggle('open');
}

function closeExportMenu() {
  const m = document.getElementById('exportMenu');
  if (m) m.classList.remove('open');
}

function onExportScopeChange() {
  const sc = _getSelectedExportScope();
  const tag = document.getElementById('orderScopeTag');
  const map = { requested_only: ' · 요청만', open_only: ' · 미처리', diff_active: ' · 미반영+신규', all: ' · 전체' };
  if (tag) tag.textContent = map[sc] || '';
}

function toggleSevFilter(sev) {
  const el = document.getElementById('fSev');
  if (!el) return;
  el.value = (el.value === sev) ? '' : sev;
  const errC = document.getElementById('kpiErrCard');
  const warnC = document.getElementById('kpiWarnCard');
  if (errC) errC.classList.toggle('active-filter', el.value === '확정오류');
  if (warnC) warnC.classList.toggle('active-filter', el.value === '검토필요');
  renderIssueList();
}

document.addEventListener('click', () => closeExportMenu());

function setAutoSync(on, quiet = false) {
  AUTO_SYNC_ON = !!on;
  const btn = document.getElementById('autoSyncBtn');
  const wrap = document.getElementById('syncSplitWrap');
  if (wrap) wrap.classList.toggle('auto-on', AUTO_SYNC_ON);
  if (btn) {
    btn.textContent = AUTO_SYNC_ON ? '🟢 자동' : '⏱ 자동';
  }
  if (AUTO_SYNC_TIMER) { clearInterval(AUTO_SYNC_TIMER); AUTO_SYNC_TIMER = null; }
  if (AUTO_SYNC_ON) {
    AUTO_SYNC_TIMER = setInterval(() => {
      if (!ACTIVE_RUN_ID || document.hidden) return;
      const ae = document.activeElement;
      if (ae && ['INPUT', 'TEXTAREA'].includes(ae.tagName) && ae.closest && ae.closest('#paneRight')) return;
      syncSharedRun(true);
    }, 15000);
    if (!quiet) showToast('🟢 사내 협업 자동동기화 켜짐 (15초마다 자동 갱신)');
  } else if (!quiet) {
    showToast('⏱ 자동동기화 꺼짐');
  }
}

function toggleAutoSync() {
  if (!ACTIVE_RUN_ID) return alert('먼저 검토를 실행하거나 이력을 불러오세요.');
  setAutoSync(!AUTO_SYNC_ON);
}

async function copyCollabLink() {
  if (!ACTIVE_RUN_ID) return alert('먼저 검토를 실행하거나 이력을 불러오세요.');
  let host = window.location.hostname;
  let port = window.location.port || '8765';
  if (HEALTH.is_local_client) {
    try {
      const res = await apiFetch('/api/collab_enable', { method: 'POST' });
      const data = await res.json();
      if (res.ok && data.port) {
        host = data.lan_ip || HEALTH.lan_ip || '127.0.0.1';
        port = String(data.port);
      }
    } catch (e) {}
  }
  const link = `http://${host}:${port}/?run=${ACTIVE_RUN_ID}`;
  if (navigator.clipboard && navigator.clipboard.writeText) {
    try { await navigator.clipboard.writeText(link); } catch (e) {}
  }
  setAutoSync(true, true);
  document.getElementById('statusPill').textContent = `사내 협업 활성화 (${host}:${port})`;
  alert(
    `팀원 실시간 협업 서버가 켜졌고 링크가 복사되었습니다:\n\n${link}\n\n` +
    `• 같은 사내망 팀원에게 이 주소를 메신저로 보내면 설치 없이 브라우저로 바로 접속해 함께 검수할 수 있습니다.\n` +
    `• 자동동기화(15초 주기)도 자동으로 켜졌습니다.\n` +
    `• 이 프로그램을 닫으면 사내 협업 서버도 자동으로 종료됩니다.`
  );
}

function updateKPIs() {
  if (!REPORT) return;
  const issues = REPORT.issues || [];
  if (APP_MODE === 'boq_qto') {
    const st = REPORT.stats || {};
    document.getElementById('kExcel').textContent = st.boq_file_count ?? 0;
    document.getElementById('kCad').textContent = st.qto_file_count ?? 0;
    const ba = REPORT.boq_analysis || {};
    const t = ba.totals || {};
    const imp = Number(t.net_cost_impact_krw || 0);
    const impEl = document.getElementById('kCostImpact');
    if (impEl) impEl.textContent = (imp > 0 ? '+' : '') + imp.toLocaleString('ko-KR') + '원';
    const cEl = document.getElementById('boqCompCnt');
    if (cEl) cEl.textContent = (ba.comparisons || []).length;
  } else {
    document.getElementById('kExcel').textContent = REPORT.audited_excel_files.length;
    document.getElementById('kCad').textContent = REPORT.audited_cad_files.length;
  }
  document.getElementById('kErr').textContent = issues.filter(i => i.severity === '확정오류').length;
  document.getElementById('kWarn').textContent = issues.filter(i => i.severity === '검토필요').length;
  document.getElementById('kAcc').textContent = issues.filter(i => i.accepted).length;
  document.getElementById('kDone').textContent = issues.filter(i => i.status === '반영완료').length;
  document.getElementById('cadTblCnt').textContent = REPORT.cad_material_tables.length;

  const visibleBase = CORE_ONLY ? issues.filter(isCoreIssue) : issues;
  const hiddenDetailCnt = issues.length - issues.filter(isCoreIssue).length;
  const coreBtn = document.getElementById('coreModeBtn');
  if (coreBtn) {
    coreBtn.classList.toggle('all-mode', !CORE_ONLY);
    coreBtn.textContent = CORE_ONLY
      ? `🎯 핵심만 보기${hiddenDetailCnt > 0 ? ` (세부 ${hiddenDetailCnt}건 숨김)` : ''}`
      : `🔍 전체(정밀) 보기 (${issues.length}건)`;
  }

  const setCnt = (id, v) => { const el = document.getElementById(id); if (el) el.textContent = v; };
  setCnt('cntStAll', visibleBase.length);
  setCnt('cntStPending', visibleBase.filter(i => (i.status || '검토중') === '검토중').length);
  setCnt('cntStReq', visibleBase.filter(i => i.status === '수정요청').length);
  setCnt('cntStDone', visibleBase.filter(i => i.status === '반영완료').length);
  setCnt('cntStExcl', visibleBase.filter(i => i.status === '제외').length);
  const myName = (document.getElementById('reviewerName').value || '').trim().toLowerCase();
  if (MINE_ONLY && !myName) {
    MINE_ONLY = false;
    const mBtn = document.getElementById('mineFilterBtn');
    if (mBtn) mBtn.classList.remove('active');
  }
  setCnt('cntMine', myName ? visibleBase.filter(i => (i.assignee || '').trim().toLowerCase() === myName).length : 0);

  // Progress bar (반영완료 + 제외 = 처리 완료)
  const handled = visibleBase.filter(i => i.status === '반영완료' || i.status === '제외').length;
  const tot = visibleBase.length;
  const pct = tot > 0 ? Math.round((handled / tot) * 100) : 0;
  const pTxt = document.getElementById('progReviewTxt');
  const pFill = document.getElementById('progReviewFill');
  if (pTxt) pTxt.textContent = `처리 ${handled}/${tot} (${pct}%)`;
  if (pFill) pFill.style.width = pct + '%';
}

function setViewMode(mode) {
  VIEW_MODE = mode;
  document.querySelectorAll('#viewModeGroup .seg-btn').forEach(b => {
    b.classList.toggle('active', b.dataset.mode === mode);
  });
  renderIssueList();
}

function toggleCoreMode() {
  CORE_ONLY = !CORE_ONLY;
  updateKPIs();
  renderIssueList();
}

function toggleMineFilter() {
  const myName = (document.getElementById('reviewerName').value || '').trim();
  if (!MINE_ONLY && !myName) {
    alert('먼저 오른쪽 위 [👤 내 이름(선택)] 칸에 본인 이름을 입력해 주세요.');
    document.getElementById('reviewerName').focus();
    return;
  }
  MINE_ONLY = !MINE_ONLY;
  const btn = document.getElementById('mineFilterBtn');
  if (btn) btn.classList.toggle('active', MINE_ONLY);
  renderIssueList();
}

function setStatusFilter(st) {
  const el = document.getElementById('fSt');
  if (el) el.value = st;
  document.querySelectorAll('#stFilterRow .st-chip[data-st]').forEach(btn => {
    btn.classList.toggle('active', (btn.dataset.st || '') === st);
  });
  renderIssueList();
}

function sevBadge(s) {
  if (s === '확정오류') return '<span class="badge b-err">확정오류</span>';
  if (s === '검토필요') return '<span class="badge b-warn">검토필요</span>';
  return '<span class="badge b-info">참고알림</span>';
}

function diffBadge(i) {
  const ds = i.meta && i.meta.diff_status;
  if (!ds) return '';
  if (ds === '미반영') return '<span class="diff-tag dt-persist" title="1차 검토에 이어 수정본에도 남아있는 오류">🚨미반영</span>';
  if (ds === '신규') return '<span class="diff-tag dt-new" title="이번 수정본에서 새로 발생한 오류">🆕신규</span>';
  if (ds === '값변경') return '<span class="diff-tag dt-changed" title="1차 대비 값이 변경되었으나 여전히 불일치">🔁값변경</span>';
  if (ds === '제외승계') return '<span class="diff-tag dt-excl" title="1차 검토에서 제외(오탐) 처리되어 자동 승계됨">⏭️제외승계</span>';
  return '';
}

function statusBadge(st) {
  if (st === '반영완료') return '<span class="badge b-ok">반영완료</span>';
  if (st === '수정요청') return '<span class="badge b-err">수정요청</span>';
  if (st === '제외') return '<span class="badge b-st">제외</span>';
  return '<span class="badge b-st">검토중</span>';
}

function renderRowStatusButtons(i) {
  const st = i.status || '검토중';
  const id = esc(i.issue_id);
  return `<div class="row-st-group" onclick="event.stopPropagation()">
    <button type="button" class="row-st-btn ${st==='수정요청'?'act-req':''}" title="수정요청 (다시 클릭 시 검토중)" onclick="setIssueStatus('${id}','수정요청',true)">요청</button>
    <button type="button" class="row-st-btn ${st==='반영완료'?'act-done':''}" title="반영완료 / 검토완료 (다시 클릭 시 검토중)" onclick="setIssueStatus('${id}','반영완료',true)">✓완료</button>
    <button type="button" class="row-st-btn ${st==='제외'?'act-excl':''}" title="제외(미채택) (다시 클릭 시 검토중)" onclick="setIssueStatus('${id}','제외',true)">제외</button>
  </div>${i.assignee ? `<div style="font-size:10px;color:#475569;margin-top:2px;">👤 ${esc(i.assignee)}</div>` : ''}`;
}

function cleanSpecToken(val) {
  return String(val ?? '')
    .trim()
    .replace(/\s*\([\d.,+\-\s]+[a-zA-Z㎥㎡%]*\)\s*/g, ' ')
    .replace(/^(?:집계표|산출근거|원천|도면|엑셀|수량)\s*[:：]\s*/, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function getCauseGroupInfo(i) {
  const cat = i.category || '기타';
  const blob = `${i.item_name || ''} ${i.current_value ?? ''} ${i.expected_value ?? ''} ${i.formula_or_expr || ''}`;
  const mSpec = blob.match(/\b(?:[HD]\d{2}|SHD\d{2}|SD\d{3}|25-\d{2}-\d{2,3}|H-\d+x\d+(?:x\d+x\d+)?|LS-\d+x\d+x\d+|#[A-Z0-9\/!]+)\b/i);
  if (['CAD단위중량오기', 'CAD표총길이계산오류', 'CAD할증계산오류', 'CAD→엑셀이기오류'].includes(cat)) {
    const sp = mSpec ? mSpec[0].toUpperCase() : (i.item_name || '재료표').slice(0, 18);
    return { key: `${cat}::${sp}`, label: `${cat} (${sp})` };
  }
  if (cat === '수식에러') {
    const tok = String(i.current_value || '수식에러').trim();
    return { key: `${cat}::${tok}`, label: `${cat} (${tok})` };
  }
  if (['품셈등급불일치', '집계표규격불일치', '레미콘규격불일치'].includes(cat)) {
    const cTok = cleanSpecToken(i.current_value);
    const eTok = cleanSpecToken(i.expected_value);
    if (cTok && eTok) {
      const pair = `${cTok} → ${eTok}`;
      return { key: `${cat}::${pair}`, label: `${cat} (${pair})` };
    }
    return { key: `${cat}::all`, label: cat };
  }
  return { key: `${cat}::all`, label: cat };
}

function renderIssueRowHtml(i) {
  const autoIgnTag = (i.meta && i.meta.auto_ignored) ? '<span class="diff-tag dt-autoign" title="저장된 반복 예외 패턴에 의해 자동 제외됨">🙈자동제외</span>' : '';
  return `
    <tr class="issue-row ${i.issue_id === SELECTED_ID ? 'selected' : ''} ${i.accepted ? '' : 'rejected'} ${i.status === '반영완료' ? 'done-row' : ''}" data-issue-id="${esc(i.issue_id)}" onclick="selectIssue('${esc(i.issue_id)}')">
      <td onclick="event.stopPropagation()">
        <input type="checkbox" ${i.accepted ? 'checked' : ''} onchange="toggleIssueAccepted('${esc(i.issue_id)}', this.checked)" />
      </td>
      <td>${sevBadge(i.severity)}${diffBadge(i)}</td>
      <td onclick="event.stopPropagation()">${renderRowStatusButtons(i)}</td>
      <td><b>${esc(i.category)}</b>${autoIgnTag}<div style="font-size:10px;color:#6b7280">${esc(getIssueDomain(i))}</div></td>
      <td><div style="font-weight:600">${esc(i.file_name)}</div><div style="color:#475569">${esc(i.sheet_or_drawing)} ! <b>${esc(i.location)}</b></div></td>
      <td style="font-size:11px;text-align:right">${esc(i.current_value)}<br/>→ <b>${esc(i.expected_value)}</b></td>
    </tr>`;
}

const _GROUP_KEYS = [];
const _GROUP_ID_MAP = [];

function toggleGroupExpand(gIdx) {
  const gkey = _GROUP_KEYS[gIdx];
  if (gkey === undefined) return;
  EXPANDED_GROUPS[gkey] = !EXPANDED_GROUPS[gkey];
  renderIssueList();
}

async function bulkUpdateGroup(gIdx, action) {
  const ids = _GROUP_ID_MAP[gIdx] || [];
  if (!ids.length) return;
  const body = { issue_ids: ids, updated_by: getReviewerName() };
  if (action === 'assign') {
    const defName = (document.getElementById('reviewerName').value || '').trim();
    const who = prompt(`이 묶음(${ids.length}건)에 일괄 배정할 담당자 이름을 입력하세요:\n(비우면 담당자 해제)`, defName);
    if (who === null) return;
    body.assignee = who.trim();
  } else {
    body.status = action;
    body.accepted = action !== '제외';
  }
  const res = await apiFetch('/api/bulk_update_issues', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(body),
  });
  const data = await res.json();
  if (!res.ok) return alert(data.error || '일괄 변경 실패');
  const byId = {};
  (data.issues || []).forEach(u => { byId[u.issue_id] = u; });
  REPORT.issues.forEach(it => { if (byId[it.issue_id]) Object.assign(it, byId[it.issue_id]); });
  updateKPIs();
  renderIssueList();
  if (SELECTED_ID && byId[SELECTED_ID]) syncDetailStatusUI(byId[SELECTED_ID]);
  const msg = action === 'assign'
    ? `👤 ${data.updated_count}건 담당자 일괄 지정됨 (${body.assignee || '해제'})`
    : `✅ ${data.updated_count}건 일괄 상태 변경됨 (${action})`;
  showToast(msg);
  document.getElementById('statusPill').textContent = msg;
}

function renderIssueList() {
  const tbody = document.getElementById('issueTbody');
  if (!REPORT) return;
  const fSev = document.getElementById('fSev').value;
  const fSt = document.getElementById('fSt').value;
  const fDom = document.getElementById('fDomain') ? document.getElementById('fDomain').value : '';
  const q = document.getElementById('fSearch').value.trim().toLowerCase();
  const myName = (document.getElementById('reviewerName').value || '').trim().toLowerCase();
  if (MINE_ONLY && !myName) {
    MINE_ONLY = false;
    const mBtn = document.getElementById('mineFilterBtn');
    if (mBtn) mBtn.classList.remove('active');
  }

  const filtered = REPORT.issues.filter(i => {
    if (CORE_ONLY && !isCoreIssue(i)) return false;
    if (fSev && i.severity !== fSev) return false;
    if (fSt && (i.status || '검토중') !== fSt) return false;
    if (fDom && getIssueDomain(i) !== fDom) return false;
    if (MINE_ONLY && myName && (i.assignee || '').trim().toLowerCase() !== myName) return false;
    if (DIFF_FILTER) {
      const ds = (i.meta && i.meta.diff_status) || '';
      if (DIFF_FILTER === 'active') {
        if (!['미반영', '값변경', '신규'].includes(ds)) return false;
      } else if (ds !== DIFF_FILTER) {
        return false;
      }
    }
    if (q) {
      const blob = `${i.file_name} ${i.sheet_or_drawing} ${i.location} ${i.category} ${getIssueDomain(i)} ${i.item_name} ${i.detail} ${i.assignee||''} ${i.comment||''}`.toLowerCase();
      if (!blob.includes(q)) return false;
    }
    return true;
  });

  // Priority sort: 확정오류 -> 검토필요 -> 참고알림, then larger |diff_value| first
  const sevRank = { '확정오류': 0, '검토필요': 1, '참고알림': 2 };
  filtered.sort((a, b) => {
    const sr = (sevRank[a.severity] ?? 9) - (sevRank[b.severity] ?? 9);
    if (sr !== 0) return sr;
    const da = Math.abs(Number(a.diff_value) || 0);
    const db = Math.abs(Number(b.diff_value) || 0);
    if (db !== da) return db - da;
    return (a.file_name || '').localeCompare(b.file_name || '');
  });

  FILTERED_ISSUES = filtered;
  if (!filtered.length) {
    const hint = CORE_ONLY && REPORT.issues.length > 0
      ? '<br/><button type="button" class="btn btn-outline" style="margin-top:8px;" onclick="toggleCoreMode()">🔍 전체(정밀) 모드로 전환해 보기</button>'
      : '';
    tbody.innerHTML = `<tr><td colspan="6" class="empty">조건에 맞는 이슈가 없습니다.${hint}</td></tr>`;
    return;
  }

  if (VIEW_MODE === 'list') {
    tbody.innerHTML = filtered.map(renderIssueRowHtml).join('');
    return;
  }

  // Grouped Accordion View ('cause' or 'file')
  const groups = [];
  const gMap = {};
  const _normGrpU = u => String(u || '').trim().toLowerCase().replace(/㎥|m³/g, 'm3').replace(/㎡|m²/g, 'm2').replace(/tonf|톤/g, 'ton');
  filtered.forEach(i => {
    const info = VIEW_MODE === 'file'
      ? { key: 'file::' + (i.file_name || '기타'), label: i.file_name || '기타 파일' }
      : getCauseGroupInfo(i);
    if (!gMap[info.key]) {
      gMap[info.key] = { key: info.key, label: info.label, items: [], files: new Set(), topSev: i.severity, diffSum: 0, hasNum: false, unit: '', units: new Set() };
      groups.push(gMap[info.key]);
    }
    const g = gMap[info.key];
    g.items.push(i);
    if (i.file_name) g.files.add(i.file_name);
    if ((sevRank[i.severity] ?? 9) < (sevRank[g.topSev] ?? 9)) g.topSev = i.severity;
    if (i.diff_value !== '' && i.diff_value !== null && !isNaN(Number(i.diff_value))) {
      g.diffSum += Number(i.diff_value);
      g.hasNum = true;
      if (i.unit) {
        if (!g.unit) g.unit = i.unit;
        g.units.add(_normGrpU(i.unit));
      }
    }
  });
  groups.sort((a, b) => ((sevRank[a.topSev] ?? 9) - (sevRank[b.topSev] ?? 9)) || (b.items.length - a.items.length));

  // Align FILTERED_ISSUES to exact visual group order so ArrowUp/ArrowDown & fast-advance follow screen order
  FILTERED_ISSUES = [];
  const htmlParts = [];
  _GROUP_KEYS.length = 0;
  _GROUP_ID_MAP.length = 0;
  groups.forEach((g, idx) => {
    _GROUP_KEYS[idx] = g.key;
    _GROUP_ID_MAP[idx] = g.items.map(x => x.issue_id);
    if (EXPANDED_GROUPS[g.key] === undefined) {
      EXPANDED_GROUPS[g.key] = (groups.length <= 4 || filtered.length <= 25 || idx < 2);
    }
    const isOpen = !!EXPANDED_GROUPS[g.key];
    const doneCnt = g.items.filter(x => x.status === '반영완료' || x.status === '제외').length;
    const reqCnt = g.items.filter(x => x.status === '수정요청').length;
    const fileCntBadge = (VIEW_MODE === 'cause' && g.files.size > 1)
      ? `<span style="font-size:10.5px;color:#475569;font-weight:600;">· 파일 ${g.files.size}개</span>`
      : '';
    const diffTxt = g.hasNum && g.units.size <= 1 && Math.abs(g.diffSum) > 1e-6
      ? `<span style="font-size:11px;color:#b91c1c;font-weight:700;">(${g.diffSum > 0 ? '+' : ''}${fmtNum(g.diffSum, 2)} ${esc(g.unit)})</span>`
      : '';
    htmlParts.push(`
      <tr class="grp-hdr" onclick="toggleGroupExpand(${idx})">
        <td colspan="6">
          <div class="grp-hdr-inner">
            <div class="grp-title">
              <span style="font-size:11px;color:#475569;width:14px;">${isOpen ? '▼' : '▶'}</span>
              ${sevBadge(g.topSev)}
              <span>${esc(g.label)}</span>
              <span class="badge b-st">${g.items.length}건</span>
              ${fileCntBadge}
              ${doneCnt ? `<span class="badge b-ok">처리 ${doneCnt}</span>` : ''}
              ${reqCnt ? `<span class="badge b-err">요청 ${reqCnt}</span>` : ''}
              ${diffTxt}
            </div>
            <div class="grp-actions" onclick="event.stopPropagation()">
              <button type="button" class="grp-btn g-req" title="이 묶음 전체를 수정요청으로 일괄 변경" onclick="bulkUpdateGroup(${idx},'수정요청')">일괄요청</button>
              <button type="button" class="grp-btn g-done" title="이 묶음 전체를 반영완료로 일괄 변경" onclick="bulkUpdateGroup(${idx},'반영완료')">일괄완료</button>
              <button type="button" class="grp-btn g-excl" title="이 묶음 전체를 제외(미채택)로 일괄 변경" onclick="bulkUpdateGroup(${idx},'제외')">일괄제외</button>
              <button type="button" class="grp-btn" title="이 묶음 전체에 담당자 일괄 배정" onclick="bulkUpdateGroup(${idx},'assign')">👤담당</button>
            </div>
          </div>
        </td>
      </tr>`);
    if (isOpen) {
      g.items.forEach(it => {
        FILTERED_ISSUES.push(it);
        htmlParts.push(renderIssueRowHtml(it));
      });
    }
  });
  tbody.innerHTML = htmlParts.join('');
}

function selectIssue(id, scrollIntoView = false) {
  SELECTED_ID = id;
  if (document.activeElement && ['SELECT', 'BUTTON', 'INPUT'].includes(document.activeElement.tagName)) {
    if (document.activeElement.id !== 'fSearch') document.activeElement.blur();
  }
  const rows = document.querySelectorAll('#issueTbody tr.issue-row');
  let activeTr = null;
  rows.forEach(tr => {
    const isSel = tr.dataset.issueId === id;
    tr.classList.toggle('selected', isSel);
    if (isSel) activeTr = tr;
  });
  if (scrollIntoView && activeTr && activeTr.scrollIntoView) {
    activeTr.scrollIntoView({ block: 'nearest' });
  }
  renderDetail();
  const pr = document.getElementById('paneRight');
  if (pr) pr.scrollTop = 0;
}

function syncDetailStatusUI(it) {
  if (!it || SELECTED_ID !== it.issue_id) return;
  const curSt = it.status || '검토중';
  const stEl = document.getElementById('stSelect');
  if (stEl) stEl.value = curSt;
  document.querySelectorAll('#detailStatusPills .st-btn').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.st === curSt);
  });
  const asgEl = document.getElementById('assigneeBox');
  if (asgEl && document.activeElement !== asgEl) {
    asgEl.value = it.assignee || '';
  }
  const metaEl = document.getElementById('detailUpdatedMeta');
  if (metaEl && it.updated_by) {
    metaEl.textContent = `최근수정: ${it.updated_by} (${it.updated_at || ''})`;
  }
}

async function updateIssueField(id, patch, opts = {}) {
  const it = REPORT && REPORT.issues.find(x => x.issue_id === id);
  if (!it) return false;
  patch.issue_id = id;
  patch.updated_by = getReviewerName();
  try {
    const res = await apiFetch('/api/update_issue', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(patch)
    });
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '저장 실패';
      alert(data.error || '검수 내용 저장에 실패했습니다. 페이지를 새로고침 후 다시 시도해 주세요.');
      return false;
    }
    if (data.issue) {
      Object.assign(it, data.issue);
    } else {
      Object.assign(it, patch);
    }
    updateKPIs();
    renderIssueList();
    if (SELECTED_ID === id) {
      if (opts.lightweight) syncDetailStatusUI(it);
      else renderDetail();
    }
    document.getElementById('statusPill').textContent = opts.msg || '검수 내용 저장됨';
    return true;
  } catch (e) {
    document.getElementById('statusPill').textContent = '저장 오류';
    alert('검수 내용 저장 중 네트워크 오류: ' + e.message);
    return false;
  }
}

function toggleFastAdvance(checked) {
  FAST_ADVANCE = !!checked;
  localStorage.setItem('qto_fast_advance', FAST_ADVANCE ? '1' : '0');
  showToast(FAST_ADVANCE ? '⚡ 빠른 연속 검수 켜짐 (상태 클릭 시 다음 미검토 항목으로 자동 이동)' : '연속 검수 꺼짐');
}

function advanceToNextPending(currentId, prevIdx = -1) {
  if (!FILTERED_ISSUES || !FILTERED_ISSUES.length) return;
  const idx = FILTERED_ISSUES.findIndex(x => x.issue_id === currentId);
  const start = idx >= 0 ? (idx + 1) : Math.max(0, Math.min(prevIdx, FILTERED_ISSUES.length - 1));
  for (let offset = 0; offset < FILTERED_ISSUES.length; offset++) {
    const cand = FILTERED_ISSUES[(start + offset) % FILTERED_ISSUES.length];
    if (cand && cand.issue_id !== currentId && (cand.status || '검토중') === '검토중') {
      selectIssue(cand.issue_id, true);
      return;
    }
  }
}

async function setIssueStatus(id, newStatus, toggleBack = false, fromDetail = false) {
  if (!REPORT) return;
  const it = REPORT.issues.find(x => x.issue_id === id);
  if (!it) return;
  const prevIdx = FILTERED_ISSUES.findIndex(x => x.issue_id === id);
  const curSt = it.status || '검토중';
  const targetSt = (toggleBack && curSt === newStatus) ? '검토중' : newStatus;
  const patch = {
    status: targetSt,
    accepted: targetSt !== '제외',
  };
  if (SELECTED_ID === id) {
    const instEl = document.getElementById('instBox');
    const asgEl = document.getElementById('assigneeBox');
    const cmtEl = document.getElementById('commentBox');
    if (instEl) patch.instruction = instEl.value;
    if (asgEl) patch.assignee = asgEl.value.trim();
    if (cmtEl) patch.comment = cmtEl.value.trim();
  }
  await updateIssueField(id, patch, { lightweight: true, msg: `상태 변경됨: ${targetSt}` });
  if (fromDetail && FAST_ADVANCE && targetSt !== '검토중') {
    advanceToNextPending(id, prevIdx);
  }
}

function toggleIssueAccepted(id, checked) {
  const it = REPORT && REPORT.issues.find(x => x.issue_id === id);
  const patch = { accepted: checked };
  if (!checked) {
    patch.status = '제외';
  } else if (it && it.status === '제외') {
    patch.status = '검토중';
  }
  updateIssueField(id, patch, { lightweight: true });
}

function saveDetailEdits(id) {
  const statusVal = document.getElementById('stSelect').value;
  return updateIssueField(id, {
    instruction: document.getElementById('instBox').value,
    status: statusVal,
    accepted: statusVal !== '제외',
    assignee: document.getElementById('assigneeBox').value.trim(),
    comment: document.getElementById('commentBox').value.trim(),
  }, { lightweight: true, msg: '메모·지시문 저장됨' });
}

async function aiPolish(id) {
  document.getElementById('statusPill').textContent = 'AI 문구 다듬기 요청 중...';
  try {
    const res = await apiFetch('/api/ai_polish', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({issue_id: id})
    });
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = 'AI 설정 필요';
      if (confirm((data.error || 'AI 설정이 필요합니다.') + '\n\n지금 설정 창을 여시겠습니까?')) openSettings();
      return;
    }
    // Guard against overwriting a different issue if user switched selection while waiting
    if (SELECTED_ID === id && document.getElementById('instBox')) {
      document.getElementById('instBox').value = data.text;
      document.getElementById('statusPill').textContent = 'AI 문구 제안 완료 (저장 버튼을 누르세요)';
    } else {
      showToast('AI 문구 다듬기가 완료되었으나 다른 항목으로 이동되어 적용을 건너뛰었습니다.');
    }
  } catch (e) {
    document.getElementById('statusPill').textContent = 'AI 요청 오류';
    alert('AI 요청 오류: ' + e.message);
  }
}

const _SVG_STATE = {};
let _SVG_DRAG_HOST = null;
let SELECTED_CAD_IDX = null;

window.addEventListener('mousemove', e => {
  if (!_SVG_DRAG_HOST) return;
  const st = _SVG_STATE[_SVG_DRAG_HOST];
  if (!st || !st.drag) return;
  st.tx = e.clientX - st.sx;
  st.ty = e.clientY - st.sy;
  _applySvgTransform(_SVG_DRAG_HOST);
});

window.addEventListener('mouseup', () => {
  if (!_SVG_DRAG_HOST) return;
  const st = _SVG_STATE[_SVG_DRAG_HOST];
  if (st) st.drag = false;
  const vpEl = document.getElementById(_SVG_DRAG_HOST + '_vp');
  if (vpEl) vpEl.classList.remove('dragging');
  _SVG_DRAG_HOST = null;
});

window.addEventListener('keydown', e => {
  if (e.key === 'F1') {
    e.preventDefault();
    const helpModal = document.getElementById('f1HelpModal');
    const hoveredKey = getHoveredHelpKey();
    if (helpModal && helpModal.classList.contains('open') && (!hoveredKey || hoveredKey === _CURRENT_F1_KEY)) {
      closeF1Help();
    } else {
      showF1HelpForKey(hoveredKey || getDefaultHelpKeyForContext());
    }
    return;
  }
  if (e.key === 'Escape') {
    closeExportMenu();
    closeF1Help();
    closeHistoryModal();
    closeCadZoomModal();
    closeExcelZoomModal();
    closeDiffModal();
    closeResolvedModal();
    closeHelp();
    closeSettings();
    return;
  }

  // Never hijack keys while typing in an input/textarea/select or when a modal is open
  const ae = document.activeElement;
  if (ae && (['INPUT', 'TEXTAREA', 'SELECT'].includes(ae.tagName) || ae.isContentEditable)) return;
  if (document.querySelector('.modal-bg.open')) return;

  // Quick status shortcuts on Issues tab: 1(요청), 2(완료), 3(제외), 0(검토중)
  if (CURRENT_TAB === 'issues' && SELECTED_ID && !e.ctrlKey && !e.altKey && !e.metaKey) {
    const keyStMap = { '1': '수정요청', '2': '반영완료', '3': '제외', '0': '검토중' };
    if (keyStMap[e.key]) {
      e.preventDefault();
      setIssueStatus(SELECTED_ID, keyStMap[e.key], false, true);
      return;
    }
  }

  if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;

  const delta = e.key === 'ArrowDown' ? 1 : -1;
  if (CURRENT_TAB === 'issues' && FILTERED_ISSUES.length > 0) {
    e.preventDefault();
    let idx = FILTERED_ISSUES.findIndex(x => x.issue_id === SELECTED_ID);
    if (idx < 0) idx = delta > 0 ? 0 : FILTERED_ISSUES.length - 1;
    else idx = Math.max(0, Math.min(FILTERED_ISSUES.length - 1, idx + delta));
    const nextId = FILTERED_ISSUES[idx].issue_id;
    if (nextId !== SELECTED_ID || !document.querySelector('#issueTbody tr.issue-row.selected')) {
      selectIssue(nextId, true);
    }
  } else if (CURRENT_TAB === 'cad' && REPORT && REPORT.cad_material_tables && REPORT.cad_material_tables.length > 0) {
    e.preventDefault();
    const n = REPORT.cad_material_tables.length;
    let idx = (SELECTED_CAD_IDX === null || SELECTED_CAD_IDX === undefined) ? (delta > 0 ? 0 : n - 1) : (SELECTED_CAD_IDX + delta);
    idx = Math.max(0, Math.min(n - 1, idx));
    if (idx !== SELECTED_CAD_IDX) {
      previewCadRow(idx, true);
    }
  }
});

function _applySvgTransform(hostId) {
  const st = _SVG_STATE[hostId];
  const stage = document.getElementById(hostId);
  if (!st || !stage) return;
  stage.style.transform = `translate(${st.tx}px, ${st.ty}px) scale(${st.scale})`;
  const lbl = document.getElementById(hostId + '_lbl');
  if (lbl) lbl.textContent = Math.round(st.scale * 100) + '%';
}

function initSvgPanZoom(hostId) {
  const vp = document.getElementById(hostId + '_vp');
  if (!vp) return;
  _SVG_STATE[hostId] = { scale: 1, tx: 0, ty: 0, drag: false, sx: 0, sy: 0, rawSvg: '' };
  _applySvgTransform(hostId);
  if (vp.dataset.pzBound) return;
  vp.dataset.pzBound = '1';

  vp.addEventListener('wheel', e => {
    e.preventDefault();
    const st = _SVG_STATE[hostId];
    if (!st) return;
    const rect = vp.getBoundingClientRect();
    const mx = e.clientX - rect.left;
    const my = e.clientY - rect.top;
    const factor = e.deltaY < 0 ? 1.22 : 0.82;
    const newScale = Math.max(0.5, Math.min(8.0, st.scale * factor));
    const ratio = newScale / st.scale;
    st.tx = mx - (mx - st.tx) * ratio;
    st.ty = my - (my - st.ty) * ratio;
    st.scale = newScale;
    _applySvgTransform(hostId);
  }, { passive: false });

  vp.addEventListener('mousedown', e => {
    const st = _SVG_STATE[hostId];
    if (!st) return;
    st.drag = true;
    st.sx = e.clientX - st.tx;
    st.sy = e.clientY - st.ty;
    _SVG_DRAG_HOST = hostId;
    vp.classList.add('dragging');
  });
}

function zoomSvgHost(hostId, factor) {
  const st = _SVG_STATE[hostId];
  const vp = document.getElementById(hostId + '_vp');
  if (!st || !vp) return;
  const cx = vp.clientWidth / 2;
  const cy = vp.clientHeight / 2;
  const newScale = Math.max(0.5, Math.min(8.0, st.scale * factor));
  const ratio = newScale / st.scale;
  st.tx = cx - (cx - st.tx) * ratio;
  st.ty = cy - (cy - st.ty) * ratio;
  st.scale = newScale;
  _applySvgTransform(hostId);
}

function resetSvgHost(hostId) {
  const st = _SVG_STATE[hostId];
  if (!st) return;
  st.scale = 1; st.tx = 0; st.ty = 0;
  _applySvgTransform(hostId);
}

let _CAD_SVG_SEQ = {};
let _CAD_GEOM_SEQ = 0;
let _XL_PREV_SEQ = {};

function openCadZoomModal(sourceHostId, titleText) {
  const st = _SVG_STATE[sourceHostId];
  const raw = (st && st.rawSvg) ? st.rawSvg : '';
  if (!raw || raw.indexOf('<svg') < 0) return;
  document.getElementById('cadModalTitle').textContent = '📍 ' + (titleText || 'CAD 도면 크게 보기');
  document.getElementById('cadZoomModal').classList.add('open');
  initSvgPanZoom('cadModalHost');
  document.getElementById('cadModalHost').innerHTML = raw;
  _SVG_STATE['cadModalHost'].rawSvg = raw;
  resetSvgHost('cadModalHost');
}

function closeCadZoomModal() {
  document.getElementById('cadZoomModal').classList.remove('open');
}

async function loadCadSvgInto(containerId, params) {
  const el = document.getElementById(containerId);
  if (!el) return;
  const seq = (_CAD_SVG_SEQ[containerId] || 0) + 1;
  _CAD_SVG_SEQ[containerId] = seq;
  initSvgPanZoom(containerId);
  el.innerHTML = '<div style="padding:18px;text-align:center;color:#94a3b8;font-size:12px;">CAD 도면 SVG 렌더링 중...</div>';
  try {
    const res = await apiFetch('/api/cad_svg?' + new URLSearchParams(params).toString());
    const svgTxt = await res.text();
    if (_CAD_SVG_SEQ[containerId] !== seq) return;
    const curEl = document.getElementById(containerId);
    if (!curEl) return;
    curEl.innerHTML = res.ok ? svgTxt : '<div style="padding:14px;color:#fca5a5;font-size:12px;">CAD 도면 미리보기를 불러올 수 없습니다.</div>';
    if (res.ok && _SVG_STATE[containerId]) _SVG_STATE[containerId].rawSvg = svgTxt;
    resetSvgHost(containerId);
  } catch (e) {
    if (_CAD_SVG_SEQ[containerId] !== seq) return;
    const curEl = document.getElementById(containerId);
    if (curEl) curEl.innerHTML = `<div style="padding:14px;color:#fca5a5;font-size:12px;">CAD 로드 오류: ${esc(e.message)}</div>`;
  }
}

async function loadCadGeom(fileName) {
  const box = document.getElementById('cadGeomBox');
  if (!box) return;
  const seq = ++_CAD_GEOM_SEQ;
  box.style.display = 'block';
  box.innerHTML = '도면 치수·면적·블록 분석 중...';
  try {
    const res = await apiFetch('/api/cad_geometry?file=' + encodeURIComponent(fileName));
    const g = await res.json();
    if (seq !== _CAD_GEOM_SEQ) return;
    const curBox = document.getElementById('cadGeomBox');
    if (!curBox) return;
    if (!res.ok) { curBox.innerHTML = esc(g.error || '분석 불가'); return; }
    const dims = (g.dimensions_top || []).slice(0, 12).map(d => `<span class="badge b-info" style="margin:2px">${esc(d.value)} (${d.count})</span>`).join(' ');
    const areas = (g.area_annotations || []).slice(0, 8).map(a => `<span class="badge b-ok" style="margin:2px">${esc(a.text)}</span>`).join(' ');
    const blks = (g.block_counts || []).slice(0, 10).map(b => `<span class="badge b-warn" style="margin:2px">${esc(b.block)} ×${b.count}</span>`).join(' ');
    curBox.innerHTML = `
      <div><b>📐 주요 치수(${esc(g.dimension_source || 'DIM')}):</b> ${dims || '없음'}</div>
      <div style="margin-top:4px"><b>🗺 면적 표기:</b> ${areas || '없음'} | 닫힌 폴리라인: <b>${g.closed_poly_count || 0}</b>개</div>
      <div style="margin-top:4px"><b>🧱 주요 블록 개수:</b> ${blks || '없음'}</div>`;
  } catch (e) {
    if (seq !== _CAD_GEOM_SEQ) return;
    const curBox = document.getElementById('cadGeomBox');
    if (curBox) curBox.innerHTML = `도면 분석 오류: ${esc(e.message)}`;
  }
}

const _XL_PREVIEW_STATE = {};
let _XL_MODAL_ISSUE_ID = null;

function _renderExcelGridInto(hostId) {
  const st = _XL_PREVIEW_STATE[hostId];
  const host = document.getElementById(hostId);
  if (!st || !st.data || !host) return;
  const d = st.data;
  const showFormula = !!st.showFormula;

  const colHdrs = [];
  d.columns.forEach(c => {
    colHdrs.push(`<th class="${c.is_hidden ? 'xl-hid-hdr' : ''}">${esc(c.letter)}${c.is_hidden ? ' [숨김]' : ''}</th>`);
    if (d.col_gap_after && c.col === d.col_gap_after) {
      colHdrs.push('<th class="xl-gap">…</th>');
    }
  });

  const bodyRows = [];
  d.rows.forEach(r => {
    const rCls = (r.is_header ? 'xl-hdr-row ' : '') + (r.is_hidden_row ? 'xl-hid-row' : '');
    const tds = [`<td class="xl-rnum">${r.row}${r.is_hidden_row ? ' 숨김' : ''}</td>`];
    r.cells.forEach(cell => {
      const disp = (showFormula && cell.formula) ? cell.formula : cell.val;
      const tip = cell.formula
        ? `[${cell.addr}] 수식: ${cell.formula} | 값: ${cell.val}`
        : `[${cell.addr}] ${cell.val}`;
      let cls = [];
      if (cell.is_num && !(showFormula && cell.formula)) cls.push('xl-num');
      if (cell.is_hidden_col) cls.push('xl-hid-col');
      if (cell.is_error) cls.push('xl-err');
      if (cell.is_target) cls.push('xl-target');
      if (st.selectedAddr && st.selectedAddr === cell.addr) cls.push('xl-selected');
      tds.push(
        `<td class="${cls.join(' ')}" title="${esc(tip)}" onclick="selectExcelPreviewCell('${esc(hostId)}','${esc(cell.addr)}')">${esc(disp)}</td>`
      );
      if (d.col_gap_after && cell.col === d.col_gap_after) {
        tds.push('<td class="xl-gap">…</td>');
      }
    });
    bodyRows.push(`<tr class="${rCls}">${tds.join('')}</tr>`);
    if (d.row_gap_after && r.row === d.row_gap_after) {
      bodyRows.push(`<tr><td class="xl-gap" colspan="${colHdrs.length + 1}">⋮ (중간 행 생략)</td></tr>`);
    }
  });

  host.innerHTML = `<table class="xl-grid"><thead><tr><th style="width:42px;">행</th>${colHdrs.join('')}</tr></thead><tbody>${bodyRows.join('')}</tbody></table>`;

  // Update fx bar for focused/selected cell
  const focus = _findExcelCell(d, st.selectedAddr) || d.focus_cell;
  const addrEl = document.getElementById(hostId + '_addr');
  const exprEl = document.getElementById(hostId + '_expr');
  if (addrEl && exprEl && focus) {
    addrEl.textContent = focus.addr;
    exprEl.textContent = focus.formula
      ? `${focus.formula}   (계산값: ${focus.val || '-'})`
      : (focus.val || '(빈 셀)');
  }

  // Auto-scroll target cell into center view on initial render
  if (!st.scrolledOnce) {
    st.scrolledOnce = true;
    const tgt = host.querySelector('td.xl-target');
    if (tgt && tgt.scrollIntoView) {
      tgt.scrollIntoView({ block: 'center', inline: 'center' });
    }
  }
}

function _findExcelCell(data, addr) {
  if (!data || !addr) return null;
  for (const r of (data.rows || [])) {
    for (const c of (r.cells || [])) {
      if (c.addr === addr) return c;
    }
  }
  return null;
}

function selectExcelPreviewCell(hostId, addr) {
  const st = _XL_PREVIEW_STATE[hostId];
  if (!st) return;
  st.selectedAddr = addr;
  _renderExcelGridInto(hostId);
}

function toggleExcelFormulaMode(hostId) {
  const st = _XL_PREVIEW_STATE[hostId];
  if (!st) return;
  st.showFormula = !st.showFormula;
  const btnId = hostId === 'excelModalHost' ? 'excelModalModeBtn' : (hostId + '_modeBtn');
  const btn = document.getElementById(btnId);
  if (btn) btn.textContent = st.showFormula ? '🔢 값 보기' : 'ƒx 수식 보기';
  _renderExcelGridInto(hostId);
}

async function loadExcelPreviewInto(hostId, issueId, wide, side = '') {
  const host = document.getElementById(hostId);
  if (!host) return;
  const seq = (_XL_PREV_SEQ[hostId] || 0) + 1;
  _XL_PREV_SEQ[hostId] = seq;
  host.innerHTML = '<div style="padding:18px;text-align:center;color:#64748b;font-size:12px;">엑셀 시트 위치 불러오는 중...</div>';
  try {
    const qs = 'issue_id=' + encodeURIComponent(issueId) + '&wide=' + (wide ? '1' : '0') + (side ? '&side=' + encodeURIComponent(side) : '');
    const res = await apiFetch('/api/excel_preview?' + qs);
    const data = await res.json();
    if (_XL_PREV_SEQ[hostId] !== seq) return;
    const curHost = document.getElementById(hostId);
    if (!curHost) return;
    if (!res.ok) {
      curHost.innerHTML = `<div style="padding:14px;color:#64748b;font-size:12px;">${esc(data.error || '엑셀 미리보기를 표시할 수 없습니다.')}</div>`;
      return;
    }
    _XL_PREVIEW_STATE[hostId] = {
      data,
      showFormula: false,
      selectedAddr: data.focus_cell ? data.focus_cell.addr : null,
      scrolledOnce: false,
      issueId,
      side: side || '',
    };
    _renderExcelGridInto(hostId);
  } catch (e) {
    if (_XL_PREV_SEQ[hostId] !== seq) return;
    const curHost = document.getElementById(hostId);
    if (curHost) curHost.innerHTML = `<div style="padding:14px;color:#b91c1c;font-size:12px;">미리보기 로드 오류: ${esc(e.message)}</div>`;
  }
}

function switchExcelPreviewSide(issueId, side) {
  _XL_CUR_SIDE = side || '';
  const bBoq = document.getElementById('xlSideBoqBtn');
  const bQto = document.getElementById('xlSideQtoBtn');
  if (bBoq) { bBoq.style.background = _XL_CUR_SIDE === '' ? '#1f4e78' : '#fff'; bBoq.style.color = _XL_CUR_SIDE === '' ? '#fff' : '#1e293b'; }
  if (bQto) { bQto.style.background = _XL_CUR_SIDE === 'qto' ? '#0f766e' : '#fff'; bQto.style.color = _XL_CUR_SIDE === 'qto' ? '#fff' : '#1e293b'; }
  loadExcelPreviewInto('issueExcelHost', issueId, false, _XL_CUR_SIDE);
}

function openExcelZoomModal(issueId, titleText) {
  _XL_MODAL_ISSUE_ID = issueId;
  document.getElementById('excelModalTitle').textContent = '📊 ' + (titleText || '엑셀 시트 크게 보기');
  const modeBtn = document.getElementById('excelModalModeBtn');
  if (modeBtn) modeBtn.textContent = 'ƒx 수식 보기';
  const openBtn = document.getElementById('excelModalOpenBtn');
  if (openBtn) openBtn.style.display = (HEALTH && HEALTH.is_local_client) ? 'inline-block' : 'none';
  document.getElementById('excelZoomModal').classList.add('open');
  loadExcelPreviewInto('excelModalHost', issueId, true, _XL_CUR_SIDE);
}

function closeExcelZoomModal() {
  document.getElementById('excelZoomModal').classList.remove('open');
}

async function openIssueExcelFile(issueId, side = '') {
  const iid = issueId || _XL_MODAL_ISSUE_ID || SELECTED_ID;
  if (!iid) return;
  const effSide = side || _XL_CUR_SIDE || '';
  const res = await apiFetch('/api/open_external', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ open_issue_file: iid, side: effSide }),
  });
  if (!res.ok) {
    const d = await res.json().catch(() => ({}));
    alert(d.error || '원본 파일을 열 수 없습니다.');
  }
}

function renderDetail() {
  const pane = document.getElementById('paneRight');
  if (!REPORT || !SELECTED_ID) {
    pane.innerHTML = '<div class="empty">이슈를 선택하세요.</div>';
    return;
  }
  const it = REPORT.issues.find(x => x.issue_id === SELECTED_ID);
  if (!it) return;
  const hasCadMeta = it.meta && it.meta.dxf_path;
  const isCadRelated = hasCadMeta || it.source === 'CAD' || it.source === 'CAD-EXCEL';
  const isExcelRelated = (it.source === 'EXCEL' || it.source === 'CAD-EXCEL' || it.source === 'BOQ' || it.source === 'BOQ-QTO' || /\.(xlsx|xlsm|xls)$/i.test(it.file_name || ''));
  const curSt = it.status || '검토중';
  const dm = it.meta || {};
  _XL_CUR_SIDE = '';
  const hasDualQto = Boolean(dm.qto_file_path && dm.qto_file_path !== it.file_path);
  const costImpKrw = Number(dm.cost_impact_krw || 0);
  const costBannerHtml = costImpKrw
    ? `<div class="info-box warn" style="margin:8px 0 0;padding:6px 10px;font-size:12.5px;">💰 <b>예상 공사비 영향:</b> <b style="color:#b91c1c;">${costImpKrw > 0 ? '+' : ''}${costImpKrw.toLocaleString('ko-KR')}원</b>${dm.qto_file_name ? ` · 대응 수량산출서: <b>${esc(dm.qto_file_name)}</b> (${esc(dm.qto_sheet || '')}!${esc(dm.qto_location || '')})` : ''}</div>`
    : '';
  let diffDetailHtml = '';
  if (dm.diff_status) {
    const dCls = dm.diff_status === '미반영' ? 'warn' : (dm.diff_status === '신규' ? 'blue' : 'ok');
    const prevInfo = dm.prev_status ? ` · 1차 상태: <b>${esc(dm.prev_status)}</b>` : '';
    const prevVal = (dm.diff_status === '값변경' && dm.prev_value !== undefined && dm.prev_value !== '') ? ` · 1차 값: <b>${esc(dm.prev_value)}</b> → 현재: <b>${esc(it.current_value)}</b>` : '';
    const prevLoc = (dm.prev_location && dm.prev_location !== it.location) ? ` · 위치이동: ${esc(dm.prev_location)} → ${esc(it.location)}` : '';
    diffDetailHtml = `<div class="info-box ${dCls}" style="margin:8px 0 0;padding:6px 10px;font-size:12px;">🔄 재검토 비교: ${diffBadge(it)}${prevInfo}${prevVal}${prevLoc}</div>`;
  }

  pane.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;border-bottom:1px solid #dce2ec;padding-bottom:8px;">
      <div>${sevBadge(it.severity)} <b style="font-size:15px;margin-left:5px">${esc(it.category)}</b> <span style="color:#6b7280;font-size:11px">(${esc(it.issue_id)} · ${esc(getIssueDomain(it))})</span></div>
      <div id="detailUpdatedMeta" style="font-size:11px;color:#64748b;">${it.updated_by ? `최근수정: ${esc(it.updated_by)} (${esc(it.updated_at)})` : ''}</div>
    </div>
    ${diffDetailHtml}
    ${costBannerHtml}
    <div class="detail-quickbar">
      <input type="hidden" id="stSelect" value="${esc(curSt)}" />
      <div>
        <div class="status-pills" id="detailStatusPills" data-help="detail_status">
          <button type="button" class="st-btn st-pending ${curSt==='검토중'?'active':''}" data-st="검토중" onclick="setIssueStatus('${esc(it.issue_id)}','검토중',false,true)">⏳ 검토중</button>
          <button type="button" class="st-btn st-req ${curSt==='수정요청'?'active':''}" data-st="수정요청" onclick="setIssueStatus('${esc(it.issue_id)}','수정요청',false,true)">🔴 수정요청</button>
          <button type="button" class="st-btn st-done ${curSt==='반영완료'?'active':''}" data-st="반영완료" onclick="setIssueStatus('${esc(it.issue_id)}','반영완료',false,true)">✅ 반영완료</button>
          <button type="button" class="st-btn st-excl ${curSt==='제외'?'active':''}" data-st="제외" onclick="setIssueStatus('${esc(it.issue_id)}','제외',false,true)">❌ 제외</button>
        </div>
        <div class="kb-hint">단축키: ↑↓ 이동 · <b>1</b> 요청 · <b>2</b> 완료 · <b>3</b> 제외 · <b>0</b> 검토중 · <b>F1</b> 도움말</div>
      </div>
      <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
        <div style="display:flex;align-items:center;gap:4px;">
          <span style="font-size:11.5px;color:#64748b;font-weight:600;">담당:</span>
          <input id="assigneeBox" value="${esc(it.assignee || '')}" placeholder="담당자 이름" style="width:98px;padding:4px 7px;border:1px solid var(--border);border-radius:5px;font-size:12px;" onchange="saveDetailEdits('${esc(it.issue_id)}')" />
        </div>
        <label class="fast-chk" data-help="fast_advance" title="체크하면 요청/완료/제외 클릭 시 자동으로 다음 미검토 항목으로 넘어갑니다">
          <input type="checkbox" ${FAST_ADVANCE ? 'checked' : ''} onchange="toggleFastAdvance(this.checked)" /> ⚡ 연속검수
        </label>
      </div>
    </div>
    <div class="detail-grid">
      <div class="dt">대상 파일</div><div class="dd"><b>${esc(it.file_name)}</b></div>
      <div class="dt">시트 / 위치</div><div class="dd">${esc(it.sheet_or_drawing)} &nbsp;|&nbsp; <b>${esc(it.location)}</b></div>
      <div class="dt">공종 / 항목</div><div class="dd">${esc(it.item_name)}</div>
      <div class="dt">수량 비교</div><div class="dd">기존: <b>${esc(it.current_value)}</b> → 적정: <b style="color:#c0392b">${esc(it.expected_value)}</b> ${it.diff_value !== '' ? `(증감: ${esc(it.diff_value)} ${esc(it.unit)})` : esc(it.unit)}</div>
      <div class="dt">수식 / 근거식</div><div class="dd"><div class="formula-box">${esc(it.formula_or_expr || '-')}</div></div>
      <div class="dt">검토 근거</div><div class="dd" style="line-height:1.45">${esc(it.detail)}</div>
      <div class="dt">팀 협의 메모</div>
      <div class="dd"><textarea id="commentBox" style="min-height:46px;" placeholder="설계사/팀원 협의 내용, 확인 결과 메모...">${esc(it.comment || '')}</textarea></div>
      <div class="dt">수정지시 문구</div>
      <div class="dd">
        <textarea id="instBox">${esc(it.instruction)}</textarea>
        <div style="margin-top:6px;display:flex;gap:6px;flex-wrap:wrap;">
          <button class="btn btn-primary" onclick="saveDetailEdits('${esc(it.issue_id)}')">💾 메모·지시문 저장</button>
          <button class="btn btn-purple" data-help="ai_polish" onclick="aiPolish('${esc(it.issue_id)}')">✨ AI 문구 다듬기</button>
          <button class="btn btn-outline" data-help="ignore_btn" style="border-color:#64748b;color:#334155;" onclick="registerIgnorePattern('${esc(it.issue_id)}')" title="이 현장(또는 전체)에서 의도된 예외라면 저장해 두고 다음 재검토부터 자동으로 제외합니다">🙈 다음에도 제외</button>
          ${isCadRelated ? `<button class="btn btn-outline" data-help="cad_geom" onclick="loadCadGeom('${esc(it.file_name)}')">📐 도면 치수·블록 요약</button>` : ''}
        </div>
        <div id="cadGeomBox" class="geom-box" style="display:none"></div>
      </div>
    </div>
    ${isExcelRelated ? `<div class="xl-box" data-help="excel_preview">
      <div class="svg-ctrl">
        <b style="font-size:12px;color:#166534;">📊 엑셀 해당 위치 미리보기 <span style="font-weight:400;color:#64748b;">(문제 셀 빨간색 강조 · 셀 클릭 시 수식 표시)</span></b>
        <div class="svg-ctrl-btns">
          ${hasDualQto ? `<button id="xlSideBoqBtn" style="background:#1f4e78;color:#fff;" onclick="switchExcelPreviewSide('${esc(it.issue_id)}','')">📄 내역서</button><button id="xlSideQtoBtn" onclick="switchExcelPreviewSide('${esc(it.issue_id)}','qto')">📊 산출서</button>` : ''}
          <button id="issueExcelHost_modeBtn" onclick="toggleExcelFormulaMode('issueExcelHost')">ƒx 수식 보기</button>
          <button onclick="openExcelZoomModal('${esc(it.issue_id)}', '${esc(it.file_name)} | ${esc(it.sheet_or_drawing)} ! ${esc(it.location)}')">🔍 크게 보기</button>
          ${HEALTH && HEALTH.is_local_client ? `<button onclick="openIssueExcelFile('${esc(it.issue_id)}')">📂 엑셀 열기</button>` : ''}
        </div>
      </div>
      <div class="xl-fxbar" id="issueExcelHost_fx">
        <span class="xl-fxaddr" id="issueExcelHost_addr">-</span>
        <span class="xl-fxtag">fx</span>
        <span class="xl-fxexpr" id="issueExcelHost_expr">셀을 클릭하면 수식과 계산값이 표시됩니다.</span>
      </div>
      <div class="xl-grid-wrap" id="issueExcelHost"></div>
    </div>` : ''}
    ${hasCadMeta ? `<div class="svg-box" data-help="cad_svg">
      <div class="svg-ctrl">
        <b style="font-size:12px;color:#1f4e78;">📍 CAD 도면 미리보기 <span style="font-weight:400;color:#64748b;">(휠 확대/축소 · 드래그 이동)</span></b>
        <div class="svg-ctrl-btns">
          <button onclick="zoomSvgHost('issueSvgHost', 0.8)">➖</button>
          <button id="issueSvgHost_lbl" onclick="resetSvgHost('issueSvgHost')">100%</button>
          <button onclick="zoomSvgHost('issueSvgHost', 1.25)">➕</button>
          <button onclick="resetSvgHost('issueSvgHost')">↺</button>
          <button onclick="openCadZoomModal('issueSvgHost', '${esc(it.file_name)} | ${esc(it.location)}')">🔍 크게 보기</button>
        </div>
      </div>
      <div class="svg-viewport" id="issueSvgHost_vp" ondblclick="openCadZoomModal('issueSvgHost', '${esc(it.file_name)} | ${esc(it.location)}')">
        <div class="svg-stage" id="issueSvgHost"></div>
      </div>
    </div>` : ''}
  `;

  if (isExcelRelated) {
    loadExcelPreviewInto('issueExcelHost', it.issue_id, false);
  }
  if (hasCadMeta) {
    loadCadSvgInto('issueSvgHost', {issue_id: it.issue_id});
  }
}

function renderCadTables() {
  const tbody = document.getElementById('cadTbody');
  if (!REPORT || !REPORT.cad_material_tables.length) {
    tbody.innerHTML = '<tr><td colspan="11" class="empty">추출된 CAD 재료표가 없습니다.</td></tr>';
    return;
  }
  tbody.innerHTML = REPORT.cad_material_tables.map((t, idx) => {
    const ng = t.ks_unit_weight && t.cad_unit_weight && Math.abs(t.cad_unit_weight - t.ks_unit_weight) / t.ks_unit_weight > 0.03;
    const selCls = idx === SELECTED_CAD_IDX ? 'selected' : '';
    return `<tr class="cad-row ${selCls}" onclick="previewCadRow(${idx})">
      <td>${esc(t.drawing_file)}</td><td>${esc(t.drawing_title)}</td><td>${esc(t.material_type)}</td><td><b>${esc(t.spec)}</b></td>
      <td style="text-align:right">${t.total_length ?? '-'}</td>
      <td style="text-align:right;${ng ? 'color:#c0392b;font-weight:700' : ''}">${t.cad_unit_weight ?? '-'}</td>
      <td style="text-align:right">${t.ks_unit_weight ?? '-'}</td>
      <td style="text-align:right">${t.cad_weight ?? '-'} ${esc(t.unit)}</td>
      <td style="text-align:right">${t.ks_expected_weight ?? '-'} ${esc(t.unit)}</td>
      <td>${ng ? '<span class="badge b-err">단위중량오기</span>' : '<span class="badge b-ok">정상</span>'}</td>
      <td><button class="btn btn-outline" style="padding:3px 7px;font-size:11px;" onclick="event.stopPropagation();previewCadRow(${idx})">도면보기</button></td>
    </tr>`;
  }).join('');
}

function closeCadDrawer() {
  SELECTED_CAD_IDX = null;
  const drawer = document.getElementById('cadPreviewDrawer');
  drawer.classList.remove('open');
  renderCadTables();
}

function previewCadRow(idx, scrollIntoView = false) {
  SELECTED_CAD_IDX = idx;
  if (document.activeElement && ['SELECT', 'BUTTON'].includes(document.activeElement.tagName)) {
    document.activeElement.blur();
  }
  const rows = document.querySelectorAll('#cadTbody tr.cad-row');
  rows.forEach((tr, i) => {
    const isSel = i === idx;
    tr.classList.toggle('selected', isSel);
    if (scrollIntoView && isSel && tr.scrollIntoView) tr.scrollIntoView({ block: 'nearest' });
  });
  const tb = REPORT && REPORT.cad_material_tables ? REPORT.cad_material_tables[idx] : null;
  const title = tb ? `${tb.drawing_file} | ${tb.spec}` : 'CAD 재료표 위치';
  const drawer = document.getElementById('cadPreviewDrawer');
  drawer.classList.add('open');
  drawer.innerHTML = `
    <div class="svg-ctrl">
      <b style="font-size:12.5px;color:#1f4e78;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">📍 ${esc(title)}</b>
      <div class="svg-ctrl-btns">
        <button onclick="zoomSvgHost('cadDrawerSvg', 0.8)">➖</button>
        <button id="cadDrawerSvg_lbl" onclick="resetSvgHost('cadDrawerSvg')">100%</button>
        <button onclick="zoomSvgHost('cadDrawerSvg', 1.25)">➕</button>
        <button onclick="resetSvgHost('cadDrawerSvg')">↺</button>
        <button onclick="openCadZoomModal('cadDrawerSvg', '${esc(title)}')">🔍 크게</button>
        <button onclick="closeCadDrawer()" style="background:#f1f5f9;">✕</button>
      </div>
    </div>
    <div style="font-size:11px;color:#64748b;margin-bottom:6px;">마우스 휠: 확대/축소 · 드래그: 이동 · 더블클릭: 전체화면</div>
    <div class="svg-viewport" id="cadDrawerSvg_vp" ondblclick="openCadZoomModal('cadDrawerSvg', '${esc(title)}')">
      <div class="svg-stage" id="cadDrawerSvg"></div>
    </div>`;
  loadCadSvgInto('cadDrawerSvg', {table_idx: idx});
}

function triggerDownload(url, savedPathMsg) {
  const a = document.createElement('a');
  a.href = url;
  a.download = '';
  document.body.appendChild(a);
  a.click();
  a.remove();
  if (savedPathMsg) document.getElementById('statusPill').textContent = savedPathMsg;
}

function _getSelectedExportScope() {
  const el = document.getElementById('exportScope');
  return el ? el.value : 'accepted';
}

function _validateExportScope(scope) {
  if (scope === 'diff_active' && !DIFF_STATE) {
    alert('먼저 상단 [🔄 재검토 비교]를 실행한 뒤 [미반영+신규만] 출력을 사용해 주세요.');
    return false;
  }
  return true;
}

async function exportOrder() {
  if (!REPORT) return alert('먼저 검토를 실행하세요.');
  const scope = _getSelectedExportScope();
  if (!_validateExportScope(scope)) return;
  document.getElementById('statusPill').textContent = '수정지시서 생성 중...';
  try {
    const res = await apiFetch('/api/export_order', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ scope }),
    });
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '수정지시서 생성 실패';
      return alert(data.error || '수정지시서 생성 실패');
    }
    triggerDownload(data.download_url, '수정지시서 저장 완료');
    alert('수정지시서 저장 완료 (다운로드 시작):\n' + data.path);
  } catch (e) {
    document.getElementById('statusPill').textContent = '수정지시서 생성 오류';
    alert('수정지시서 생성 오류: ' + e.message);
  }
}

async function exportHtmlReport() {
  if (!REPORT) return alert('먼저 검토를 실행하세요.');
  const scope = _getSelectedExportScope();
  if (!_validateExportScope(scope)) return;
  document.getElementById('statusPill').textContent = '단일 HTML 공유 리포트 생성 중... (CAD SVG 포함)';
  try {
    const res = await apiFetch('/api/export_html', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ scope }),
    });
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '공유 리포트 생성 실패';
      return alert(data.error || '공유 리포트 생성 실패');
    }
    triggerDownload(data.download_url, '공유 리포트(.html) 생성 완료');
    alert('공유용 단일 HTML 리포트 저장 완료!\n이 파일 1개만 팀원에게 보내면 설치 없이 바로 열람할 수 있습니다:\n' + data.path);
  } catch (e) {
    document.getElementById('statusPill').textContent = '공유 리포트 생성 오류';
    alert('공유 리포트 생성 오류: ' + e.message);
  }
}

async function exportAnnotated() {
  if (!REPORT) return alert('먼저 검토를 실행하세요.');
  const scope = _getSelectedExportScope();
  if (!_validateExportScope(scope)) return;
  document.getElementById('statusPill').textContent = '원본보존 검토표시본 생성 중 (Excel COM)...';
  try {
    const res = await apiFetch('/api/export_annotated', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ scope }),
    });
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '검토표시본 생성 실패';
      return alert(data.error || '검토표시본 생성 실패');
    }
    if (data.download_url) {
      triggerDownload(data.download_url, `검토표시본 ${data.files.length}개 생성 완료`);
      alert(`원본보존 검토표시본 ${data.files.length}개 생성 완료!\n폴더: ` + data.out_dir);
    } else {
      document.getElementById('statusPill').textContent = '생성 대상 없음';
      alert('선택한 출력 범위에 해당하는 엑셀 이슈가 없습니다.');
    }
  } catch (e) {
    document.getElementById('statusPill').textContent = '검토표시본 생성 오류';
    alert('검토표시본 생성 오류: ' + e.message);
  }
}

/* ==================== Re-review Diff Comparison ==================== */
function openDiffModal() {
  if (!REPORT) return alert('먼저 현재(수정본) 검토를 실행하거나 불러오세요.');
  const sel = document.getElementById('diffHistorySelect');
  sel.innerHTML = '<option value="">-- 이전 검토 이력 선택 --</option>';
  (HISTORY_RUNS || []).forEach(r => {
    if (ACTIVE_RUN_ID && Number(r.id) === Number(ACTIVE_RUN_ID)) return;
    const opt = document.createElement('option');
    opt.value = r.id;
    opt.textContent = `#${r.id} [${r.date}] ${r.project_name} (${r.issue_count}건)`;
    sel.appendChild(opt);
  });
  const fEl = document.getElementById('diffJsonFile');
  if (fEl) fEl.value = '';
  document.getElementById('diffModal').classList.add('open');
}

function closeDiffModal() {
  const m = document.getElementById('diffModal');
  if (m) m.classList.remove('open');
}

async function runDiffComparison() {
  const fEl = document.getElementById('diffJsonFile');
  const sel = document.getElementById('diffHistorySelect');
  const inherit = document.getElementById('diffInheritChk').checked;
  const payload = { inherit_decisions: inherit };

  if (fEl && fEl.files && fEl.files[0]) {
    try {
      payload.baseline_report = JSON.parse(await fEl.files[0].text());
    } catch (e) {
      return alert('선택한 .qto.json 파일을 읽을 수 없습니다: ' + e.message);
    }
  } else if (sel && sel.value) {
    payload.baseline_run_id = Number(sel.value);
  } else {
    return alert('비교할 1차 검토 이력을 선택하거나 .qto.json 파일을 골라 주세요.');
  }

  document.getElementById('statusPill').textContent = '1차 vs 2차 재검토 비교 중...';
  try {
    const res = await apiFetch('/api/diff_report', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '재검토 비교 실패';
      return alert(data.error || '비교 실패');
    }

    DIFF_STATE = data.diff;
    DIFF_FILTER = '';
    closeDiffModal();
    applyReport(data.report, { silent: true });
    renderDiffBanner();
    const c = DIFF_STATE.counts || {};
    const msg = `🔄 비교 완료! 해결 ${c['해결됨']||0}건 · 미반영 ${c['미반영']||0}건 · 신규 ${c['신규']||0}건`;
    document.getElementById('statusPill').textContent = msg;
    showToast(msg, 4000);
  } catch (e) {
    document.getElementById('statusPill').textContent = '재검토 비교 오류';
    alert('재검토 비교 오류: ' + e.message);
  }
}

function setDiffFilter(df) {
  DIFF_FILTER = (DIFF_FILTER === df) ? '' : df;
  renderDiffBanner();
  renderIssueList();
}

async function clearDiffComparison() {
  if (!REPORT) return;
  const res = await apiFetch('/api/clear_diff', { method: 'POST' });
  const data = await res.json();
  DIFF_STATE = null;
  DIFF_FILTER = '';
  if (res.ok && data.report) applyReport(data.report, { silent: true });
  renderDiffBanner();
  renderIssueList();
  showToast('재검토 비교 표시를 해제했습니다.');
}

function renderDiffBanner() {
  const el = document.getElementById('diffBanner');
  if (!el) return;
  if (!DIFF_STATE) {
    el.classList.remove('show');
    el.innerHTML = '';
    return;
  }
  const c = DIFF_STATE.counts || {};
  const resCnt = c['해결됨'] || 0;
  const perCnt = c['미반영'] || 0;
  const chgCnt = c['값변경'] || 0;
  const newCnt = c['신규'] || 0;
  const excCnt = c['제외승계'] || 0;
  const activeCnt = perCnt + chgCnt + newCnt;
  const qtyParts = (DIFF_STATE.quantity_deltas || []).map(q => {
    const sign = q.delta > 0 ? '+' : '';
    const pct = q.pct !== null && q.pct !== undefined ? ` (${sign}${q.pct}%)` : '';
    return `<span style="background:#fff;border:1px solid #fde68a;border-radius:5px;padding:1px 6px;">${esc(q.label)}: ${fmtNum(q.before,1)}→<b>${fmtNum(q.after,1)}${esc(q.unit)}</b> <b style="color:${q.delta===0?'#64748b':'#b45309'}">${sign}${fmtNum(q.delta,1)}</b>${pct}</span>`;
  }).join(' ');
  el.classList.add('show');
  el.innerHTML = `
    <div class="diff-top">
      <div>
        <b>🔄 재검토 비교</b> <span style="color:#78350f;">(기준: ${esc(DIFF_STATE.baseline_project || '이전 검토')})</span>
        · <b style="color:#15803d;">✅ 해결 ${resCnt}건 (${DIFF_STATE.resolved_rate_pct || 0}%)</b>
      </div>
      <div style="display:flex;gap:4px;">
        ${(DIFF_STATE.resolved_issues && DIFF_STATE.resolved_issues.length) ? `<button type="button" class="grp-btn" onclick="openResolvedModal()">✅ 해결 목록(${DIFF_STATE.resolved_issues.length})</button>` : ''}
        <button type="button" class="grp-btn" onclick="clearDiffComparison()">✕ 닫기</button>
      </div>
    </div>
    <div class="diff-chips">
      <button type="button" class="diff-chip ${DIFF_FILTER===''?'active':''}" onclick="setDiffFilter('')">전체</button>
      <button type="button" class="diff-chip ${DIFF_FILTER==='active'?'active':''}" onclick="setDiffFilter('active')">🚨 미반영+신규 (${activeCnt})</button>
      <button type="button" class="diff-chip ${DIFF_FILTER==='미반영'?'active':''}" onclick="setDiffFilter('미반영')">🚨 미반영 (${perCnt})</button>
      ${chgCnt ? `<button type="button" class="diff-chip ${DIFF_FILTER==='값변경'?'active':''}" onclick="setDiffFilter('값변경')">🔁 값변경 (${chgCnt})</button>` : ''}
      <button type="button" class="diff-chip ${DIFF_FILTER==='신규'?'active':''}" onclick="setDiffFilter('신규')">🆕 신규 (${newCnt})</button>
      ${excCnt ? `<button type="button" class="diff-chip ${DIFF_FILTER==='제외승계'?'active':''}" onclick="setDiffFilter('제외승계')">⏭️ 제외승계 (${excCnt})</button>` : ''}
    </div>
    ${qtyParts ? `<div style="margin-top:5px;display:flex;gap:5px;flex-wrap:wrap;font-size:11px;">📊 물량 변화: ${qtyParts}</div>` : ''}
  `;
}

function openResolvedModal() {
  const host = document.getElementById('resolvedModalBody');
  const list = (DIFF_STATE && DIFF_STATE.resolved_issues) || [];
  if (!list.length) {
    host.innerHTML = '<div class="empty">해결된 항목이 없습니다.</div>';
  } else {
    host.innerHTML = `
      <div class="info-box ok">이전 검토에서 지적되었으나 이번 수정본에서 <b>정상 반영되어 사라진 항목 ${list.length}건</b>입니다.</div>
      <table>
        <thead><tr><th>등급</th><th>유형</th><th>파일 / 시트 / 위치</th><th>공종·항목</th><th>1차 상태</th><th>담당자</th></tr></thead>
        <tbody>
          ${list.map(r => `<tr>
            <td>${sevBadge(r.severity)}</td>
            <td><b>${esc(r.category)}</b></td>
            <td>${esc(r.file_name)}<div style="font-size:11px;color:#475569">${esc(r.sheet_or_drawing)} ! <b>${esc(r.location)}</b></div></td>
            <td>${esc(r.item_name)}</td>
            <td>${statusBadge(r.prev_status || '검토중')}</td>
            <td>${esc(r.assignee || '-')}</td>
          </tr>`).join('')}
        </tbody>
      </table>`;
  }
  document.getElementById('resolvedModal').classList.add('open');
}

function closeResolvedModal() {
  const m = document.getElementById('resolvedModal');
  if (m) m.classList.remove('open');
}

/* ==================== Ignore Pattern Memory ==================== */
async function registerIgnorePattern(issueId) {
  if (!REPORT) return;
  const it = REPORT.issues.find(x => x.issue_id === issueId);
  if (!it) return;
  const reason = prompt(
    `[🙈 반복 예외 패턴 등록]\n\n` +
    `• 유형: ${it.category}\n` +
    `• 대상: ${it.file_name} (${it.sheet_or_drawing})\n` +
    `• 항목: ${it.item_name || '-'}\n\n` +
    `이 패턴을 앞으로도 자동 제외할 사유를 입력하세요:`,
    '현장 특성상 정상 설계 항목 (오탐 예외)'
  );
  if (reason === null) return;
  const isGlobal = confirm(
    '이 예외 패턴을 어느 범위까지 적용할까요?\n\n' +
    '• [확인]: 모든 프로젝트에 공통 적용\n' +
    '• [취소]: 현재 프로젝트에만 적용 (권장)'
  );
  const res = await apiFetch('/api/add_ignore_pattern', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      issue_id: issueId,
      scope: isGlobal ? 'global' : 'project',
      reason: reason.trim() || '사용자 반복 예외 등록',
      created_by: getReviewerName(),
    }),
  });
  const data = await res.json();
  if (!res.ok) return alert(data.error || '예외 등록 실패');
  if (data.report) applyReport(data.report, { silent: true });
  showToast(`🙈 반복 예외 패턴 저장 완료 (현재 ${data.affected_count}건 자동 제외됨)`, 3500);
}

async function loadIgnorePatternsUI() {
  const host = document.getElementById('ignorePatternsHost');
  if (!host) return;
  host.innerHTML = '<div style="padding:12px;color:#64748b;font-size:12.5px;">예외 목록 불러오는 중...</div>';
  try {
    const res = await apiFetch('/api/ignore_patterns');
    const data = await res.json();
    const list = data.patterns || [];
    if (!list.length) {
      host.innerHTML = '<div class="empty" style="padding:24px;">저장된 반복 예외(오탐) 패턴이 없습니다.<br/><span style="font-size:11.5px;">이슈 상세 화면에서 [🙈 다음에도 제외]를 누르면 여기에 기록됩니다.</span></div>';
      return;
    }
    host.innerHTML = list.map(p => `
      <div class="pack-item">
        <div>
          <div>
            <span class="badge ${p.scope==='global'?'b-warn':'b-info'}">${p.scope==='global'?'전체 프로젝트':'프로젝트 전용'}</span>
            <b style="margin-left:4px;">${esc(p.category)}</b>
            ${p.project_name ? `<span style="font-size:11px;color:#64748b;"> · ${esc(p.project_name)}</span>` : ''}
          </div>
          <div style="font-size:11.5px;color:#334155;margin-top:3px;">
            대상: <b>${esc(p.file_name || '전체 파일')}</b>${p.sheet_or_drawing ? ` / ${esc(p.sheet_or_drawing)}` : ''}${p.item_name ? ` / ${esc(p.item_name)}` : ''}
          </div>
          <div style="font-size:11px;color:#64748b;margin-top:2px;">
            사유: ${esc(p.reason || '-')} ${p.created_by ? `(${esc(p.created_by)}, ${esc(p.created_at||'')})` : ''}
          </div>
        </div>
        <button class="btn-danger-sm" onclick="deleteIgnorePatternUI('${esc(p.id)}')">삭제</button>
      </div>`).join('');
  } catch (e) {
    host.innerHTML = `<div class="info-box warn">목록 불러오기 실패: ${esc(e.message)}</div>`;
  }
}

async function deleteIgnorePatternUI(pid) {
  if (!confirm('이 반복 예외 패턴을 삭제할까요?\n(다음 검토부터 해당 항목이 다시 검출됩니다.)')) return;
  const res = await apiFetch('/api/delete_ignore_pattern', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ pattern_id: pid }),
  });
  if (res.ok) {
    loadIgnorePatternsUI();
    showToast('예외 패턴을 삭제했습니다.');
  }
}

async function exportQtoJson() {
  if (!REPORT) return alert('먼저 검토를 실행하거나 이력을 불러오세요.');
  // Save any pending detail edits on the currently selected issue first
  if (SELECTED_ID && document.getElementById('stSelect') && document.getElementById('instBox')) {
    await saveDetailEdits(SELECTED_ID);
  }
  try {
    if (HEALTH && HEALTH.is_local_client) {
      document.getElementById('statusPill').textContent = '검토 저장 위치 선택 중...';
      const res = await apiFetch('/api/save_review_file', {method: 'POST'});
      const data = await res.json();
      if (!res.ok) {
        document.getElementById('statusPill').textContent = '저장 실패';
        return alert(data.error || '저장 실패');
      }
      if (data.cancelled) {
        document.getElementById('statusPill').textContent = '로컬 DB 자동 저장됨';
        return;
      }
      document.getElementById('statusPill').textContent = '검토 파일 저장 완료';
      alert('검토사항이 파일로 저장되었습니다!\n(언제든 [📂 불러오기 / 병합]으로 다시 열 수 있습니다)\n\n저장 위치: ' + data.path);
      return;
    }
    const res = await apiFetch('/api/export_qto_json', {method: 'POST'});
    const data = await res.json();
    if (!res.ok) {
      document.getElementById('statusPill').textContent = '저장 실패';
      return alert(data.error || '저장 실패');
    }
    triggerDownload(data.download_url, '검토 파일(.qto.json) 저장 완료');
    alert('검토사항 파일 저장 완료:\n' + data.path);
  } catch (e) {
    document.getElementById('statusPill').textContent = '저장 오류';
    alert('검토 파일 저장 오류: ' + e.message);
  }
}

async function mergeQtoJson(inputEl) {
  const file = inputEl.files && inputEl.files[0];
  if (!file) return;
  try {
    const txt = await file.text();
    let endpoint = '/api/merge_qto_json';
    if (REPORT) {
      const replaceMode = confirm(
        '현재 검토 화면이 열려 있습니다.\n\n' +
        '• [확인]: 선택한 파일로 새로 불러오기 (저장해 둔 검토 이어서 보기)\n' +
        '• [취소]: 현재 검토 화면에 팀원 메모·상태만 병합하기'
      );
      if (replaceMode) endpoint = '/api/load_qto_json';
    }
    const res = await apiFetch(endpoint, {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: txt
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '불러오기 실패');
    applyReport(data.report);
    const hRes = await apiFetch('/api/history');
    refreshHistoryDropdown((await hRes.json()).runs || []);
    alert(data.message);
  } catch (e) {
    alert('파일 불러오기 오류: ' + e.message);
  } finally {
    inputEl.value = '';
  }
}

const AI_MODEL_PRESETS = {
  gemini: [
    { value: '', label: '✨ 자동 추천 — 최신 사용 가능 모델 자동 선택 (권장)' },
    { value: 'gemini-2.5-flash', label: 'Gemini 2.5 Flash' },
    { value: 'gemini-2.5-pro', label: 'Gemini 2.5 Pro' },
    { value: '__custom__', label: '직접 모델명 입력...' },
  ],
  openai: [
    { value: '', label: '✨ 자동 추천 — 최신 사용 가능 모델 자동 선택 (권장)' },
    { value: 'gpt-4o-mini', label: 'GPT-4o mini' },
    { value: 'gpt-4o', label: 'GPT-4o' },
    { value: '__custom__', label: '직접 모델명 입력...' },
  ],
  ollama: [
    { value: '', label: '✨ 자동 추천 — 로컬 설치 모델 자동 선택 (권장)' },
    { value: 'qwen2.5:7b', label: 'qwen2.5:7b' },
    { value: 'llama3.1:8b', label: 'llama3.1:8b' },
    { value: '__custom__', label: '직접 모델명 입력...' },
  ],
};
let AI_LIVE_MODELS = { gemini: null, openai: null, ollama: null };

const PACK_TEMPLATES = {
  retaining: {
    name: '옹벽·암거 누락 체크',
    trigger: '옹벽, 역T형, L형옹벽, 암거',
    expected: '배수공, 유공관, 필터재, 신축이음, 뒷채움',
  },
  tunnel: {
    name: '터널(NATM) 누락 체크',
    trigger: '터널, NATM, 굴진',
    expected: '숏크리트, 록볼트, 강지보재, 방수시트, 반발재',
  },
  road: {
    name: '도로·포장 누락 체크',
    trigger: '아스콘, 아스팔트, 표층포장',
    expected: '보조기층, 기층, 프라임코트, 택코트',
  },
  pile: {
    name: '말뚝·기초 누락 체크',
    trigger: 'PHC말뚝, PHC파일, 강관말뚝, 현장타설말뚝',
    expected: '두부정리, 두부보강, 재하시험, 말뚝이음',
  },
};

function switchSettingsTab(tab) {
  document.getElementById('stabAi').classList.toggle('active', tab === 'ai');
  document.getElementById('stabRules').classList.toggle('active', tab === 'rules');
  document.getElementById('stabIgnores').classList.toggle('active', tab === 'ignores');
  document.getElementById('stabCache').classList.toggle('active', tab === 'cache');
  document.getElementById('settingsPaneAi').style.display = tab === 'ai' ? 'block' : 'none';
  document.getElementById('settingsPaneRules').style.display = tab === 'rules' ? 'block' : 'none';
  document.getElementById('settingsPaneIgnores').style.display = tab === 'ignores' ? 'block' : 'none';
  document.getElementById('settingsPaneCache').style.display = tab === 'cache' ? 'block' : 'none';
  if (tab === 'cache') loadCacheStatusUI();
  if (tab === 'ignores') loadIgnorePatternsUI();
}

let CACHE_STATUS = null;
async function loadCacheStatusUI() {
  const host = document.getElementById('cacheStatusHost');
  const resEl = document.getElementById('cacheClearResult');
  if (resEl) resEl.style.display = 'none';
  if (host) host.innerHTML = '<div style="padding:12px;color:#64748b;font-size:12.5px;">임시파일 용량 확인 중...</div>';
  try {
    const res = await apiFetch('/api/cache_status');
    const data = await res.json();
    CACHE_STATUS = data;
    renderCacheStatus(data);
  } catch (e) {
    if (host) host.innerHTML = `<div class="info-box warn">용량 조회 실패: ${esc(e.message)}</div>`;
  }
}

function renderCacheStatus(data) {
  const host = document.getElementById('cacheStatusHost');
  if (!host) return;
  const items = data.items || [];
  const rows = items.map(it => `
    <label style="display:flex;align-items:center;justify-content:space-between;padding:9px 11px;border:1px solid #e2e8f0;border-radius:7px;margin-bottom:7px;background:#fff;cursor:pointer;">
      <span style="display:flex;align-items:center;gap:8px;font-size:12.5px;">
        <input type="checkbox" class="cache-chk" value="${esc(it.key)}" checked />
        <b>${esc(it.label)}</b>
      </span>
      <span style="font-size:12.5px;color:#334155;"><b>${it.mb.toLocaleString('ko-KR', {minimumFractionDigits:1, maximumFractionDigits:1})} MB</b> <span style="color:#64748b;">(${it.files.toLocaleString('ko-KR')}개)</span></span>
    </label>`).join('');
  host.innerHTML = rows + `
    <div style="display:flex;justify-content:space-between;padding:8px 11px;background:#f1f5f9;border-radius:7px;font-size:13px;font-weight:700;color:var(--primary);">
      <span>정리 가능한 전체 임시파일 합계</span>
      <span>${(data.total_mb || 0).toLocaleString('ko-KR', {minimumFractionDigits:1, maximumFractionDigits:1})} MB (${(data.total_files || 0).toLocaleString('ko-KR')}개)</span>
    </div>`;
}

async function clearCacheUI() {
  const keys = Array.from(document.querySelectorAll('.cache-chk:checked')).map(el => el.value);
  if (!keys.length) return alert('정리할 항목을 하나 이상 선택해 주세요.');
  const totMb = CACHE_STATUS ? CACHE_STATUS.total_mb : 0;
  if (!confirm(`선택한 임시파일(변환 도면·임시 해제 파일)을 삭제하시겠습니까?\n(현재 전체 캐시 약 ${totMb} MB · 원본 파일과 검토 이력은 유지됩니다)`)) return;
  const btn = document.getElementById('btnClearCache');
  const resEl = document.getElementById('cacheClearResult');
  if (btn) { btn.disabled = true; btn.textContent = '🧹 정리 중...'; }
  try {
    const res = await apiFetch('/api/cache_clear', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ targets: keys }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '정리 실패');
    CACHE_STATUS = data.status;
    renderCacheStatus(data.status);
    if (resEl) {
      resEl.className = 'info-box ok';
      resEl.textContent = `✅ 정리 완료! 총 ${data.freed_mb} MB (${data.removed_files}개 파일) 확보되었습니다.` + (data.skipped_locked ? ` (사용 중인 ${data.skipped_locked}개 파일은 건너뜀)` : '');
      resEl.style.display = 'block';
    }
  } catch (e) {
    if (resEl) {
      resEl.className = 'info-box warn';
      resEl.textContent = '⚠️ ' + e.message;
      resEl.style.display = 'block';
    }
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = '🧹 선택한 임시파일 정리하기'; }
  }
}

function populateAiModelDropdown(prov, currentModel) {
  const sel = document.getElementById('aiModelPreset');
  const customInput = document.getElementById('aiModelCustom');
  const live = AI_LIVE_MODELS[prov];
  let list;
  if (live && live.length) {
    list = [
      { value: '', label: `✨ 자동 추천 — 최신 사용 가능 모델 자동 선택 (${live[0].id})` },
      ...live.map(m => ({ value: m.id, label: m.label || m.id })),
      { value: '__custom__', label: '직접 모델명 입력...' },
    ];
  } else {
    list = AI_MODEL_PRESETS[prov] || [];
  }
  sel.innerHTML = list.map(m => `<option value="${esc(m.value)}">${esc(m.label)}</option>`).join('');

  if (!currentModel) {
    sel.value = '';
    customInput.style.display = 'none';
    customInput.value = '';
    return;
  }
  const matched = list.find(m => m.value === currentModel);
  if (matched) {
    sel.value = currentModel;
    customInput.style.display = 'none';
    customInput.value = '';
  } else {
    sel.value = '__custom__';
    customInput.style.display = 'block';
    customInput.value = currentModel;
  }
}

async function fetchLiveAiModelsUI(silent = false) {
  const payload = collectAiForm();
  if (payload.provider === 'disabled') return;
  const btn = document.getElementById('btnFetchAiModels');
  const hint = document.getElementById('aiModelHint');
  if (btn && !silent) { btn.disabled = true; btn.textContent = '🔄 불러오는 중...'; }
  try {
    const res = await apiFetch('/api/ai_models', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok) {
      if (!silent) showAiResult(false, data.error || '모델 목록 조회 실패');
      return;
    }
    const models = data.models || [];
    if (models.length) {
      AI_LIVE_MODELS[payload.provider] = models;
      populateAiModelDropdown(payload.provider, payload.model || '');
      if (hint) {
        hint.innerHTML = `✅ 현재 API 키로 사용 가능한 <b>최신 모델 ${models.length}개</b>를 불러왔습니다. (최상단 추천: <b>${esc(models[0].id)}</b>)`;
      }
      if (!silent) showAiResult(true, `사용 가능한 최신 모델 ${models.length}개를 불러왔습니다. (최신 추천: ${models[0].id})`);
    } else if (!silent) {
      showAiResult(false, '사용 가능한 모델 목록을 불러오지 못했습니다. API Key 또는 서버 주소를 확인해 주세요.');
    }
  } catch (e) {
    if (!silent) showAiResult(false, e.message);
  } finally {
    if (btn && !silent) { btn.disabled = false; btn.textContent = '🔄 최신 모델 불러오기'; }
  }
}

function onAiProviderChange(resetModel) {
  const prov = document.getElementById('aiProvider').value;
  const isOff = prov === 'disabled';
  document.getElementById('aiOffNotice').style.display = isOff ? 'block' : 'none';
  document.getElementById('aiConfigFields').style.display = isOff ? 'none' : 'block';
  document.getElementById('btnAiTest').style.display = isOff ? 'none' : 'inline-block';
  document.getElementById('aiTestResult').style.display = 'none';

  if (isOff) return;

  const keyRow = document.getElementById('aiKeyRow');
  const keyHint = document.getElementById('aiKeyHint');
  const ollamaRow = document.getElementById('aiOllamaUrlRow');
  const advBox = document.getElementById('aiAdvancedBox');

  if (prov === 'gemini') {
    keyRow.style.display = 'block';
    ollamaRow.style.display = 'none';
    advBox.style.display = 'none';
    document.getElementById('aiKeyLabel').textContent = '2. Google Gemini API Key 붙여넣기';
    document.getElementById('aiKey').placeholder = 'AIza... 로 시작하는 API Key';
    keyHint.innerHTML = '무료 키 발급: 브라우저에서 <b>aistudio.google.com</b> 접속 → <b>Get API key</b> 클릭 후 복사해 붙여넣으세요.';
  } else if (prov === 'openai') {
    keyRow.style.display = 'block';
    ollamaRow.style.display = 'none';
    advBox.style.display = 'block';
    document.getElementById('aiKeyLabel').textContent = '2. OpenAI API Key 붙여넣기';
    document.getElementById('aiKey').placeholder = 'sk-... 로 시작하는 API Key';
    keyHint.innerHTML = '<b>platform.openai.com/api-keys</b>에서 발급받은 키를 붙여넣으세요.';
  } else if (prov === 'ollama') {
    keyRow.style.display = 'none';
    ollamaRow.style.display = 'block';
    advBox.style.display = 'none';
    if (!document.getElementById('aiOllamaUrl').value.trim()) {
      document.getElementById('aiOllamaUrl').value = 'http://127.0.0.1:11434';
    }
  }

  if (resetModel) {
    const keyEl = document.getElementById('aiKey');
    if (keyEl && keyEl.value.trim().startsWith('****')) {
      keyEl.value = '';
    }
    populateAiModelDropdown(prov, '');
  }
}

function onAiModelPresetChange() {
  const val = document.getElementById('aiModelPreset').value;
  const customInput = document.getElementById('aiModelCustom');
  customInput.style.display = val === '__custom__' ? 'block' : 'none';
  if (val === '__custom__') customInput.focus();
}

function collectAiForm() {
  const prov = document.getElementById('aiProvider').value;
  if (prov === 'disabled') {
    return { provider: 'disabled', model: '', api_key: '', base_url: '' };
  }
  const presetVal = document.getElementById('aiModelPreset').value;
  const model = (presetVal === '__custom__')
    ? document.getElementById('aiModelCustom').value.trim()
    : presetVal;
  const baseUrl = (prov === 'ollama')
    ? (document.getElementById('aiOllamaUrl').value.trim() || 'http://127.0.0.1:11434')
    : (prov === 'openai' ? document.getElementById('aiBaseUrl').value.trim() : '');
  const apiKey = (prov === 'ollama') ? '' : document.getElementById('aiKey').value.trim();
  return { provider: prov, model, api_key: apiKey, base_url: baseUrl };
}

function showAiResult(ok, msg) {
  const el = document.getElementById('aiTestResult');
  el.className = 'info-box ' + (ok ? 'ok' : 'warn');
  el.textContent = (ok ? '✅ ' : '⚠️ ') + msg;
  el.style.display = 'block';
}

async function openSettings(defaultTab = 'ai') {
  const [aiRes, preRes] = await Promise.all([apiFetch('/api/ai_settings'), apiFetch('/api/presets')]);
  const s = await aiRes.json();
  const pre = await preRes.json();
  PACKS_LIST = pre.packs || [];

  const prov = s.provider || 'disabled';
  document.getElementById('aiProvider').value = prov;
  document.getElementById('aiKey').value = s.api_key || '';
  document.getElementById('aiBaseUrl').value = (prov === 'openai') ? (s.base_url || '') : '';
  document.getElementById('aiOllamaUrl').value = (prov === 'ollama') ? (s.base_url || 'http://127.0.0.1:11434') : 'http://127.0.0.1:11434';
  onAiProviderChange(false);
  if (prov !== 'disabled') {
    populateAiModelDropdown(prov, s.model || '');
    if (s.configured) fetchLiveAiModelsUI(true);
  }
  document.getElementById('aiTestResult').style.display = 'none';

  renderPackManagerList(PACKS_LIST);
  updatePackPreview();
  switchSettingsTab(defaultTab);
  document.getElementById('settingsModal').classList.add('open');
}

function closeSettings() { document.getElementById('settingsModal').classList.remove('open'); }

async function testAiConnectionUI() {
  const payload = collectAiForm();
  showAiResult(true, '연결 확인 중입니다... (최대 15초)');
  const res = await apiFetch('/api/ai_test', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (!res.ok) return showAiResult(false, data.error || '연결 실패');
  if (data.models && data.models.length) {
    AI_LIVE_MODELS[payload.provider] = data.models;
    populateAiModelDropdown(payload.provider, payload.model || '');
  }
  showAiResult(true, data.message || '연결 성공!');
}

async function saveAiSettingsUI() {
  const payload = collectAiForm();
  const res = await apiFetch('/api/ai_settings', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (!res.ok) return showAiResult(false, data.error || '저장 실패');
  updateAiBadge(data);
  if (payload.provider === 'disabled') {
    showAiResult(true, 'AI 사용 안 함(오프라인 모드)으로 저장되었습니다.');
  } else {
    const modelDisp = payload.model ? payload.model : `자동 최신 선택 (기본: ${data.effective_model})`;
    showAiResult(true, `AI 설정 저장 완료! (사용 모델: ${modelDisp})`);
  }
}

function renderPackManagerList(packs) {
  const host = document.getElementById('packListHost');
  const visible = (packs || []).filter(p => p.pack_id !== 'common_ks');
  if (!visible.length) {
    host.innerHTML = '<div class="hint">등록된 추가 체크 규칙이 없습니다.</div>';
    return;
  }
  host.innerHTML = visible.map(p => {
    const chks = (p.checks || []).map(c =>
      `<div style="color:#475569;margin-top:2px;">• <b>${esc((c.triggers || []).slice(0, 3).join(', '))}</b> 나오면 → ${esc((c.expected || []).slice(0, 4).join(', '))} 확인</div>`
    ).join('');
    const badge = p.is_custom
      ? '<span class="badge b-ok">우리 팀 규칙</span>'
      : '<span class="badge b-info">기본 내장</span>';
    const delBtn = p.is_custom
      ? `<button class="btn-danger-sm" onclick="deletePackUI('${esc(p.pack_id)}', '${esc(p.pack_name)}')">🗑️ 삭제</button>`
      : '';
    return `<div class="pack-item">
      <div style="flex:1;">
        <div>${badge} <b>${esc(p.pack_name)}</b></div>
        ${chks}
      </div>
      <div>${delBtn}</div>
    </div>`;
  }).join('');
}

function applyPackTemplate(key) {
  const t = PACK_TEMPLATES[key];
  if (!t) return;
  document.getElementById('newPackName').value = t.name;
  document.getElementById('newPackTrigger').value = t.trigger;
  document.getElementById('newPackExpected').value = t.expected;
  updatePackPreview();
}

function updatePackPreview() {
  const box = document.getElementById('packPreviewBox');
  const trig = document.getElementById('newPackTrigger').value.split(',').map(x => x.trim()).filter(Boolean);
  const exp = document.getElementById('newPackExpected').value.split(',').map(x => x.trim()).filter(Boolean);
  if (!trig.length || !exp.length) {
    box.className = 'info-box warn';
    box.innerHTML = '👉 위 3칸을 입력하거나 <b>예시 버튼</b>을 누르면 규칙이 어떻게 동작하는지 여기에 한국어로 미리 보여줍니다.';
    return;
  }
  box.className = 'info-box ok';
  box.innerHTML = `👉 <b>동작 미리보기:</b> 산출서에 <b>"${esc(trig.join(', '))}"</b> 단어가 있는데 <b>"${esc(exp.join(' · '))}"</b> 항목이 하나도 없으면 <b>[참고알림]</b>으로 누락 확인을 띄워줍니다.`;
}

async function saveNewPackUI() {
  const pname = document.getElementById('newPackName').value.trim();
  const trig = document.getElementById('newPackTrigger').value.split(',').map(x => x.trim()).filter(Boolean);
  const exp = document.getElementById('newPackExpected').value.split(',').map(x => x.trim()).filter(Boolean);
  if (!pname || !trig.length || !exp.length) {
    return alert('① 규칙 이름, ② 찾을 단어, ③ 함께 확인할 항목 3칸을 모두 입력하거나 위 예시 버튼을 눌러주세요.');
  }
  const res = await apiFetch('/api/save_pack', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      pack_name: pname,
      companion_checks: [{
        trigger_keywords: trig, expected_keywords: exp,
        message: `${trig[0]} 공종 반영 시 ${exp.join('·')} 연계 수량 누락 여부 확인`,
      }]
    })
  });
  const data = await res.json();
  if (!res.ok) return alert(data.error);
  PACKS_LIST = data.packs || [];
  renderPackCheckboxes(PACKS_LIST);
  renderPackManagerList(PACKS_LIST);
  document.getElementById('newPackName').value = '';
  document.getElementById('newPackTrigger').value = '';
  document.getElementById('newPackExpected').value = '';
  updatePackPreview();
  alert(`'${pname}' 체크 규칙이 추가되었습니다! 상단 체크박스에 자동 반영되었습니다.`);
}

async function deletePackUI(packId, packName) {
  if (!confirm(`'${packName}' 규칙을 삭제할까요?`)) return;
  const res = await apiFetch('/api/delete_pack', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ pack_id: packId }),
  });
  const data = await res.json();
  if (!res.ok) return alert(data.error || '삭제 실패');
  PACKS_LIST = data.packs || [];
  renderPackCheckboxes(PACKS_LIST);
  renderPackManagerList(PACKS_LIST);
}

/* ==================== BOQ <-> QTO Dedicated Mode (B-1) ==================== */
function _formatPathListDisplay(paths) {
  if (!paths || !paths.length) return '';
  if (paths.length === 1) return paths[0];
  const first = paths[0].split(/[\\/]/).pop() || paths[0];
  return `${first} 외 ${paths.length - 1}개`;
}

async function pickBoqFiles(kind) {
  const title = kind === 'boq' ? '내역서 엑셀 파일 선택 (복수 선택 가능)' : '수량산출서 엑셀 파일 선택 (복수 선택 가능)';
  document.getElementById('statusPill').textContent = '파일 선택 창 대기 중...';
  try {
    const res = await apiFetch('/api/pick_excel_files', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ title }),
    });
    const data = await res.json();
    const paths = data.paths || [];
    if (!paths.length) {
      document.getElementById('statusPill').textContent = '취소됨';
      return;
    }
    BOQ_AUTO_DIR = '';
    if (kind === 'boq') {
      BOQ_SEL_PATHS = paths;
      document.getElementById('boqPathsInput').value = _formatPathListDisplay(paths);
    } else {
      QTO_SEL_PATHS = paths;
      document.getElementById('qtoPathsInput').value = _formatPathListDisplay(paths);
    }
    document.getElementById('statusPill').textContent = `${kind === 'boq' ? '내역서' : '수량산출서'} ${paths.length}개 선택됨`;
  } catch (e) {
    alert('파일 선택 오류: ' + e.message);
  }
}

async function pickBoqFolder(kind) {
  document.getElementById('statusPill').textContent = '폴더 선택 창 대기 중...';
  try {
    const res = await apiFetch('/api/pick_folder', { method: 'POST' });
    const data = await res.json();
    if (!data.path) {
      document.getElementById('statusPill').textContent = '취소됨';
      return;
    }
    BOQ_AUTO_DIR = '';
    if (kind === 'boq') {
      BOQ_SEL_PATHS = [data.path];
      document.getElementById('boqPathsInput').value = data.path;
    } else {
      QTO_SEL_PATHS = [data.path];
      document.getElementById('qtoPathsInput').value = data.path;
    }
    document.getElementById('statusPill').textContent = `${kind === 'boq' ? '내역서' : '수량산출서'} 폴더 선택됨`;
  } catch (e) {
    alert('폴더 선택 오류: ' + e.message);
  }
}

async function pickBoqAutoFolder() {
  document.getElementById('statusPill').textContent = '통합 폴더 선택 대기 중...';
  try {
    const pRes = await apiFetch('/api/pick_folder', { method: 'POST' });
    const pData = await pRes.json();
    if (!pData.path) {
      document.getElementById('statusPill').textContent = '취소됨';
      return;
    }
    document.getElementById('statusPill').textContent = '내역서·수량산출서 자동 분류 중...';
    const cRes = await apiFetch('/api/boq_classify', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ folder: pData.path }),
    });
    const cData = await cRes.json();
    if (!cRes.ok) return alert(cData.error || '자동 분류 실패');
    BOQ_AUTO_DIR = pData.path;
    BOQ_SEL_PATHS = cData.boq_files || [];
    QTO_SEL_PATHS = cData.qto_files || [];
    document.getElementById('boqPathsInput').value = _formatPathListDisplay(BOQ_SEL_PATHS);
    document.getElementById('qtoPathsInput').value = _formatPathListDisplay(QTO_SEL_PATHS);
    showToast(`📁 자동 분류 완료: 내역서 ${BOQ_SEL_PATHS.length}개 · 수량산출서 ${QTO_SEL_PATHS.length}개`);
    document.getElementById('statusPill').textContent = `자동 분류됨 (내역 ${BOQ_SEL_PATHS.length} / 산출 ${QTO_SEL_PATHS.length})`;
  } catch (e) {
    alert('자동 분류 오류: ' + e.message);
  }
}

async function runBoqReview() {
  const bTxt = (document.getElementById('boqPathsInput')?.value || '').trim();
  const qTxt = (document.getElementById('qtoPathsInput')?.value || '').trim();
  const boqPaths = BOQ_SEL_PATHS.length ? BOQ_SEL_PATHS : (bTxt ? [bTxt] : []);
  const qtoPaths = QTO_SEL_PATHS.length ? QTO_SEL_PATHS : (qTxt ? [qTxt] : []);
  if (!boqPaths.length && !BOQ_AUTO_DIR) {
    return alert('먼저 [📄 파일 / 📂 폴더]로 내역서를 선택하거나 [📁 통합폴더 자동분류]를 눌러주세요.');
  }
  const btn = document.getElementById('runBoqBtn');
  if (btn) btn.disabled = true;
  resetWorkbenchForNewRun('내역서와 수량산출서를 처음부터 대조·검산 중입니다... (이전 검토 결과 완전 초기화됨)');
  const myRunGen = _RUN_GEN;
  startTopProgress('1/4 단계 · 내역서↔수량 검토 시작 중...', _formatPathListDisplay(boqPaths) || BOQ_AUTO_DIR);
  document.getElementById('statusPill').textContent = '내역서↔수량 검토 중...';
  try {
    const res = await apiFetch('/api/run_boq', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({
        boq_paths: boqPaths,
        qto_paths: qtoPaths,
        auto_dir: boqPaths.length ? '' : BOQ_AUTO_DIR,
        print_area_only: document.getElementById('boqPrintAreaOnly').checked,
      }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '내역서 검토 실패');
    if (myRunGen !== _RUN_GEN) return;
    applyReport(data);
    finishTopProgress(true, '내역서↔수량 검토 완료!', `내역 ${(data.stats||{}).boq_file_count||0}개 · 산출 ${(data.stats||{}).qto_file_count||0}개 · 이슈 ${data.issues.length}건`);
    await fetchModeHistory('boq_qto');
  } catch (e) {
    finishTopProgress(false, '내역서 검토 중 오류 발생', e.message);
    alert('오류: ' + e.message);
    document.getElementById('statusPill').textContent = '오류 발생';
  } finally {
    if (btn) btn.disabled = false;
  }
}

function setBoqDiffFilter(f) {
  BOQ_DIFF_FILTER = f;
  renderBoqDiffTab();
}

function renderBoqDiffTab() {
  const pane = document.getElementById('paneBoqDiff');
  if (!pane) return;
  const ba = (REPORT && REPORT.boq_analysis) ? REPORT.boq_analysis : null;
  if (!ba || !ba.comparisons) {
    pane.innerHTML = '<div class="empty">내역서와 수량산출서를 선택하고 [▶ 내역↔수량 검토 실행]을 누르면 항목별 대조표가 표시됩니다.</div>';
    return;
  }
  const comps = ba.comparisons || [];
  const t = ba.totals || {};
  const fk = v => (v === null || v === undefined || v === '') ? '-' : Number(v).toLocaleString('ko-KR');
  const fq = v => (v === null || v === undefined || v === '') ? '-' : Number(v).toLocaleString('ko-KR', { maximumFractionDigits: 3 });

  const filtered = comps.filter(c => {
    if (!BOQ_DIFF_FILTER) return true;
    if (BOQ_DIFF_FILTER === 'err') return ['수량불일치', '단위불일치'].includes(c.status);
    if (BOQ_DIFF_FILTER === 'miss') return c.status === '내역누락';
    if (BOQ_DIFF_FILTER === 'unv') return c.status === '근거미확인';
    if (BOQ_DIFF_FILTER === 'ok') return ['일치', '일치(단위환산)'].includes(c.status);
    return true;
  });

  const pillCls = st => {
    if (['수량불일치', '단위불일치', '내역누락'].includes(st)) return 'bp-err';
    if (st === '근거미확인') return 'bp-warn';
    if (['일치', '일치(단위환산)'].includes(st)) return 'bp-ok';
    return 'bp-muted';
  };

  pane.innerHTML = `
    <div class="qty-toolbar" style="justify-content:space-between;">
      <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
        <button type="button" class="st-chip ${BOQ_DIFF_FILTER===''?'active':''}" onclick="setBoqDiffFilter('')">전체 <span class="cnt">${comps.length}</span></button>
        <button type="button" class="st-chip ${BOQ_DIFF_FILTER==='err'?'active':''}" onclick="setBoqDiffFilter('err')">🔴 불일치·단위오류 <span class="cnt">${(t.mismatch_count||0)+(t.unit_mismatch_count||0)}</span></button>
        <button type="button" class="st-chip ${BOQ_DIFF_FILTER==='miss'?'active':''}" onclick="setBoqDiffFilter('miss')">🚨 내역누락 <span class="cnt">${t.boq_missing_count||0}</span></button>
        <button type="button" class="st-chip ${BOQ_DIFF_FILTER==='unv'?'active':''}" onclick="setBoqDiffFilter('unv')">🟡 근거미확인 <span class="cnt">${t.unverified_count||0}</span></button>
        <button type="button" class="st-chip ${BOQ_DIFF_FILTER==='ok'?'active':''}" onclick="setBoqDiffFilter('ok')">✅ 일치 <span class="cnt">${t.matched_ok_count||0}</span></button>
      </div>
      <span style="font-size:11.5px;color:#475569;">내역서: <b>${esc((ba.files&&ba.files.boq_files||[]).join(', '))}</b> · 산출서: <b>${esc((ba.files&&ba.files.qto_files||[]).join(', ')||'미선택')}</b></span>
    </div>
    <div class="qty-tbl-wrap">
      <table class="qty-tbl">
        <thead>
          <tr>
            <th>공종</th>
            <th style="text-align:left;">품명 / 규격</th>
            <th>단위</th>
            <th>산출서 수량</th>
            <th>내역서 수량</th>
            <th>수량 차이</th>
            <th>내역 단가(원)</th>
            <th>금액 영향(원)</th>
            <th>판정</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length ? filtered.map(c => `
            <tr title="내역: ${esc(c.boq_ref)} / 산출: ${esc(c.qto_ref)}">
              <td>${esc(c.trade)}</td>
              <td style="text-align:left;"><b>${esc(c.item_name)}</b><div style="font-size:10.5px;color:#64748b;">내역: ${esc(c.boq_ref)} | 산출: ${esc(c.qto_ref)}</div></td>
              <td style="text-align:center;">${esc(c.boq_unit !== '-' ? c.boq_unit : c.qto_unit)}</td>
              <td>${fq(c.qto_qty)}</td>
              <td>${fq(c.boq_qty)}</td>
              <td style="font-weight:700;color:${c.diff_qty && Math.abs(c.diff_qty)>1e-6 ? '#b91c1c' : '#334155'};">${c.diff_qty !== null && c.diff_qty !== undefined ? (c.diff_qty > 0 ? '+' : '') + fq(c.diff_qty) : '-'}</td>
              <td>${c.unit_price ? fk(c.unit_price) : '-'}</td>
              <td style="font-weight:700;color:${c.cost_impact_krw ? '#b91c1c' : '#166534'};">${c.cost_impact_krw ? (c.cost_impact_krw > 0 ? '+' : '') + fk(c.cost_impact_krw) : '-'}</td>
              <td><span class="boq-pill ${pillCls(c.status)}">${esc(c.status)}</span></td>
            </tr>`).join('') : '<tr><td colspan="9" class="empty">해당 조건의 대조 항목이 없습니다.</td></tr>'}
        </tbody>
      </table>
    </div>`;
}

function renderBoqCostTab() {
  const pane = document.getElementById('paneBoqCost');
  if (!pane) return;
  const ba = (REPORT && REPORT.boq_analysis) ? REPORT.boq_analysis : null;
  if (!ba) {
    pane.innerHTML = '<div class="empty">내역서↔수량 검토 완료 후 공종별 공사비·단가 요약이 표시됩니다.</div>';
    return;
  }
  const t = ba.totals || {};
  const trs = ba.trade_summary || [];
  const conflicts = ba.price_conflicts || [];
  const fk = v => Number(v || 0).toLocaleString('ko-KR');

  pane.innerHTML = `
    <div class="qty-kpis">
      <div class="qty-kpi">
        <div class="ql">총 내역 합계금액</div>
        <div class="qv">${fk(t.total_boq_amount)} <span style="font-size:12px;">원</span></div>
        <div class="qs">검토 내역 항목 ${t.boq_item_count || 0}건</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">수량오류 순 금액영향</div>
        <div class="qv" style="color:${t.net_cost_impact_krw ? '#b91c1c' : '#166534'};">${(t.net_cost_impact_krw || 0) > 0 ? '+' : ''}${fk(t.net_cost_impact_krw)} <span style="font-size:12px;">원</span></div>
        <div class="qs">절대 변동합: ${fk(t.abs_cost_impact_krw)}원</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">내역 ↔ 수량 정합 현황</div>
        <div class="qv">${t.matched_ok_count || 0} <span style="font-size:12px;color:#166534;">일치</span> / ${(t.mismatch_count || 0) + (t.unit_mismatch_count || 0)} <span style="font-size:12px;color:#b91c1c;">불일치</span></div>
        <div class="qs">내역누락 ${t.boq_missing_count || 0}건 · 근거미확인 ${t.unverified_count || 0}건</div>
      </div>
      <div class="qty-kpi">
        <div class="ql">동일 품목 단가 이원화</div>
        <div class="qv" style="color:${conflicts.length ? '#9c6500' : '#166534'};">${conflicts.length}건</div>
        <div class="qs">일위대가 참조 단가 ${t.unit_price_ref_count || 0}건 대조</div>
      </div>
    </div>

    <div>
      <div class="qty-sec-title"><span>💰 공종별 내역 금액 및 수량오류 금액 영향</span></div>
      <div class="qty-tbl-wrap">
        <table class="qty-tbl">
          <thead>
            <tr><th>공종</th><th>내역 항목 수</th><th>내역 합계금액 (원)</th><th>불일치 건수</th><th>예상 금액영향 (원)</th></tr>
          </thead>
          <tbody>
            ${trs.map(x => `<tr>
              <td><b>${esc(x.trade)}</b></td>
              <td>${x.item_count}</td>
              <td>${fk(x.boq_amount)}</td>
              <td style="color:${x.mismatch_count ? '#b91c1c' : '#166534'};font-weight:700;">${x.mismatch_count}</td>
              <td style="color:${x.cost_impact_krw ? '#b91c1c' : '#166534'};font-weight:700;">${x.cost_impact_krw > 0 ? '+' : ''}${fk(x.cost_impact_krw)}</td>
            </tr>`).join('')}
          </tbody>
        </table>
      </div>
    </div>

    <div>
      <div class="qty-sec-title"><span>⚖️ 동일 품목·규격 단가 이원화(불일치) 현황</span></div>
      ${conflicts.length ? `<div class="qty-tbl-wrap"><table class="qty-tbl">
        <thead><tr><th style="text-align:left;">품명 / 규격</th><th>단위</th><th>적용 개소</th><th>최저 단가(원)</th><th>최고 단가(원)</th><th>단가 차이(원)</th><th style="text-align:left;">위치 비교</th></tr></thead>
        <tbody>${conflicts.map(c => `<tr>
          <td style="text-align:left;"><b>${esc(c.item_name)}</b></td>
          <td style="text-align:center;">${esc(c.unit)}</td>
          <td>${c.count}곳</td>
          <td>${fk(c.min_price)}</td>
          <td style="color:#b91c1c;font-weight:700;">${fk(c.max_price)}</td>
          <td style="color:#b91c1c;font-weight:700;">+${fk(c.diff_price)}</td>
          <td style="text-align:left;font-size:11px;color:#475569;">${esc(c.min_ref)} vs ${esc(c.max_ref)}</td>
        </tr>`).join('')}</tbody>
      </table></div>` : '<div class="qty-anom-card ok"><b>✅ 동일 품목·규격에 단가가 다르게 적용된 항목이 없습니다.</b></div>'}
    </div>`;
}

/* ==================== Context-Sensitive Hover + F1 Feature Help ==================== */
const F1_HELP_CATALOG = {
  mode_switch: {
    title: '⇄ 검토 모드 전환 (수량↔도면 / 내역서↔수량)',
    summary: '두 가지 검토 모드를 완전히 분리해 전환합니다. 모드를 바꾸면 화면·이력·분석 엔진·결과 파일이 깔끔하게 분리되어 서로 섞이지 않습니다.',
    how: '• [📐 수량↔도면 모드]: 엑셀 수량산출서 수식·규격·물량 분석 및 CAD 도면 KS 검산\n• [💰 내역서↔수량 모드]: 내역서 금액·단가 검산 및 수량산출서 대비 물량 불일치·공사비 영향(원) 산출',
    tip: '모드 전환 시 이전 검토 화면과 세션은 자동으로 안전하게 초기화됩니다.'
  },
  boq_input: {
    title: '📄 내역서 파일 / 폴더 선택',
    summary: '검토할 설계내역서·공사내역서·일위대가·단가산출서 엑셀 파일(또는 내역서 폴더)을 지정합니다.',
    how: '• [📄 파일]: 내역서 엑셀 1개 또는 여러 개를 직접 선택합니다.\n• [📂 폴더]: 내역서가 들어 있는 폴더 전체를 선택합니다.',
    tip: '같은 엑셀 안에 일위대가·단가산출서 시트가 함께 들어 있으면 자동으로 단가 교차 검산까지 수행합니다.'
  },
  qto_input: {
    title: '📊 수량산출서 파일 / 폴더 선택',
    summary: '내역서와 수량을 대조할 수량산출서(집계표) 엑셀 파일 또는 폴더를 지정합니다.',
    how: '• [📊 파일]: 수량산출서 엑셀 1개 이상을 직접 선택합니다.\n• [📂 폴더]: 수량산출서 폴더 전체를 선택합니다.',
    tip: '수량산출서를 비워 두고 내역서만 선택해도 내역서 자체 금액 산술·단가 누락·단가 이원화 검산을 실행할 수 있습니다.'
  },
  boq_auto_dir: {
    title: '📁 통합폴더 자동분류',
    summary: '내역서와 수량산출서가 한 폴더 안에 섞여 있을 때 파일명과 시트 헤더(단가·금액 열)를 분석해 내역서와 수량산출서를 자동으로 분류해 줍니다.',
    how: '폴더 1개만 선택하면 상단 내역서/수량산출서 칸이 자동으로 채워집니다. 확인 후 바로 [▶ 내역↔수량 검토 실행]을 누르세요.',
    tip: '자동 분류 결과를 바꾸고 싶으면 옆 [📄 파일] 버튼으로 원하는 파일만 다시 지정할 수 있습니다.'
  },
  run_boq_btn: {
    title: '▶ 내역↔수량 검토 실행',
    summary: '선택한 내역서와 수량산출서를 처음부터 새로 대조해 금액 산술 오류, 단가 누락, 수량 불일치·단위 오류, 예상 공사비 영향(원), 단가 이원화를 일괄 검출합니다.',
    how: '실행 즉시 이전 검토 결과와 캐시는 완전히 초기화되므로 수정된 엑셀로 바꾼 뒤 재실행해도 이전 오류가 남지 않습니다.',
    tip: '검토 완료 후 [📊 내역서 ↔ 수량 대조표]와 [💰 공사비·단가 요약] 탭에서 전체 현황을 확인하세요.'
  },
  kpi_cost: {
    title: '💰 예상 금액영향 (원)',
    summary: '내역서와 수량산출서 간 수량 불일치·단위 오류로 인해 발생하는 공사비 순 변동 금액(차이수량 × 내역단가) 합계입니다.',
    how: '양수(+)는 내역서가 산출서보다 과다 계상된 금액, 음수(-)는 과소 계상된 금액을 의미합니다.',
    tip: '세부 공종별 내역은 [💰 공사비·단가 요약] 탭에서 확인할 수 있습니다.'
  },
  tab_boq_diff: {
    title: '📊 내역서 ↔ 수량 대조표 탭',
    summary: '내역서 항목과 수량산출서 항목을 1:1 매칭해 산출수량·내역수량·차이·내역단가·금액영향(원)·판정을 한 표로 보여줍니다.',
    how: '상단 필터 칩([불일치·단위오류], [내역누락], [근거미확인], [일치])으로 원하는 항목만 빠르게 모아 볼 수 있습니다.',
    tip: '수정지시서(.xlsx)와 공유 리포트(.html)에도 이 대조표가 그대로 포함됩니다.'
  },
  tab_boq_cost: {
    title: '💰 공사비 · 단가 요약 탭',
    summary: '공종별 내역 합계금액, 수량 오류로 인한 예상 금액영향, 그리고 동일 품목·규격에 단가가 다르게 적용된 이원화 목록을 한눈에 보여줍니다.',
    how: '금액 영향이 큰 공종부터 우선 검토하고, 단가 이원화 표에서 최저/최고 적용 위치를 바로 비교하세요.',
    tip: '원본 파일은 읽기 전용으로만 열람하며 절대 수정하지 않습니다.'
  },
  f1_guide: {
    title: '💡 기능별 빠른 도움말 (마우스 올리고 F1)',
    summary: '궁금한 버튼·입력창·탭·필터 위에 마우스 커서를 올려 둔 상태에서 키보드 F1 키를 누르면 그 기능의 상세 설명이 바로 열립니다.',
    how: '1) 아무 버튼이나 영역 위에 마우스를 올리면 오른쪽 아래에 [💡 F1 · 기능명 설명 보기] 안내가 살짝 뜹니다.\n2) 그 상태에서 키보드 F1 키를 누르면 이 설명 창이 열립니다.\n3) 닫을 때는 F1 또는 ESC 키를 누르세요.',
    tip: '전체 흐름과 자주 묻는 질문은 오른쪽 아래 [📖 전체 사용법] 또는 상단 [❓ 사용법]에서 보실 수 있습니다.'
  },
  reviewer_name: {
    title: '👤 내 이름(선택)',
    summary: '팀 협업 시 누가 상태를 바꾸고 메모를 남겼는지 기록하는 본인 이름 칸입니다.',
    how: '이름을 한 번 입력해 두면 이 PC에 기억되며, 수정지시서와 [👤 내 담당만] 필터에 자동으로 연동됩니다.',
    tip: '혼자 검토하실 때는 비워 두셔도 모든 기능이 정상 작동합니다.'
  },
  help_btn: {
    title: '❓ 전체 사용법',
    summary: '프로그램 3단계 시작 방법, 결과 파일 종류(수정지시서·공유리포트·검토표시본) 차이, 자주 묻는 질문을 한눈에 볼 수 있습니다.',
    how: '처음이거나 버튼별 역할이 헷갈릴 때 눌러 보세요.',
    tip: '특정 버튼 하나만 빠르게 알고 싶다면 그 버튼에 마우스를 올리고 F1을 누르는 편이 더 빠릅니다.'
  },
  settings_btn: {
    title: '⚙️ 선택 설정 (AI · 맞춤 규칙 · 반복 예외 · 용량 정리)',
    summary: 'AI 심층 진단 연결, 우리 팀 맞춤 누락 체크 규칙 추가, 반복 오탐 자동 제외 목록 관리, 임시 변환 캐시 정리를 수행합니다.',
    how: '필요할 때만 열어서 설정하세요. 기본 엑셀·CAD·물량 검토는 설정을 전혀 건드리지 않아도 오프라인으로 100% 작동합니다.',
    tip: '[🧹 용량 정리] 탭은 변환 캐시만 지우며 원본 파일·검토 이력·output 결과물은 건드리지 않습니다.'
  },
  project_dir: {
    title: '📂 검토 폴더 경로',
    summary: '검토할 프로젝트 폴더의 위치입니다. 하위 폴더에 있는 엑셀(.xlsx/.xlsm/.xls)과 CAD 도면(.dwg/.dxf)을 자동으로 모두 찾습니다.',
    how: '오른쪽 [📂 찾아보기] 버튼으로 폴더를 고르거나 탐색기 주소를 직접 붙여넣은 뒤 [▶ 검토 실행]을 누르세요.',
    tip: '리비전 파일(_v1, _v2, _rev2 등)이 같이 있으면 자동으로 최신 버전만 선별해 검토합니다.'
  },
  browse_btn: {
    title: '📂 찾아보기 (폴더 선택)',
    summary: '내 PC에서 수량산출서와 도면이 들어 있는 프로젝트 폴더를 선택합니다.',
    how: '폴더를 고른 뒤 [▶ 검토 실행]을 누르세요. 수정한 엑셀로 파일을 교체한 뒤 다시 실행하면 이전 검토 화면과 캐시는 완전히 초기화되어 최신 파일만 검토됩니다.',
    tip: '원본 파일은 읽기 전용으로만 열람하며 절대 수정하지 않습니다.'
  },
  zip_btn: {
    title: '📦 ZIP 검토',
    summary: '수량산출서와 도면이 압축된 .zip 파일을 압축 풀기 과정 없이 바로 선택해 검토합니다.',
    how: 'ZIP 파일을 고르면 임시 폴더에 안전하게 풀고 즉시 검토를 시작합니다. 사내 협업으로 접속한 팀원 PC에서도 ZIP으로 바로 검토할 수 있습니다.',
    tip: '새 ZIP을 올리면 이전 검토 화면과는 완전히 격리되어 새로 시작됩니다.'
  },
  pack_group: {
    title: '📋 공종 기준 팩 선택',
    summary: '기본 KS 철근·형강·수식 검토 외에 전력구·교량·팀 맞춤 누락 체크 규칙을 추가로 적용할지 선택합니다.',
    how: '해당 프로젝트 공종에 맞는 항목을 체크한 상태로 [▶ 검토 실행]을 누르세요.',
    tip: '[⚙️ 설정 → 우리 팀 맞춤 체크 규칙]에서 현장 전용 규칙을 한국어로 쉽게 추가할 수 있습니다.'
  },
  include_cad: {
    title: '📐 CAD 포함 체크박스',
    summary: 'DWG/DXF 도면의 철근·형강 재료표 KS 단위중량 검산, 도면↔엑셀 이기 오류 대조, 도면 SVG 위치 표시를 함께 실행합니다.',
    how: '엑셀 수량산출서만 빠르게 다시 확인할 때는 체크를 해제하면 수 초 만에 초고속 검토가 끝납니다.',
    tip: 'DWG 파일은 최초 1회만 자동 변환(캐시)되며, 파일이 바뀌지 않으면 다음부터는 즉시 재사용합니다.'
  },
  print_area_only: {
    title: '🖨️ 인쇄영역한정 체크박스',
    summary: '숨김 시트·숨김 행·숨김 열과 엑셀 인쇄영역 바깥의 임시 작업 메모를 검토 대상에서 제외해 오탐을 줄입니다.',
    how: '평소에는 켜 두는 것을 권장합니다. 단, 숨김 행·열이 SUM 합계에 몰래 포함된 오류는 켜진 상태에서도 정확히 잡아냅니다.',
    tip: '인쇄영역 바깥 셀까지 전부 검사해야 하는 특수 양식일 때만 꺼서 사용하세요.'
  },
  run_btn: {
    title: '▶ 검토 실행',
    summary: '선택한 폴더의 엑셀 수식·규격·물량과 CAD 도면을 처음부터 완전히 새로 검토합니다.',
    how: '클릭 즉시 이전 검토 결과·메모리 캐시·미리보기 캐시가 모두 초기화되므로, 수정된 엑셀로 바꾼 뒤 재검토할 때 이전 결과 찌꺼기가 절대 남지 않습니다.',
    tip: '1차 검토와 수정본을 비교하고 싶다면 새 검토 완료 후 [🔄 재검토 비교] 버튼을 누르세요.'
  },
  kpi_files: {
    title: '📄 검토된 엑셀 / CAD 파일 수',
    summary: '이번 검토에서 실제로 분석된 엑셀 파일 개수와 CAD 도면 개수입니다.',
    how: '백업·구버전(_old, 이전 리비전) 파일은 중복 검토를 막기 위해 자동 제외됩니다.',
    tip: '특정 파일이 빠졌다면 파일명에 old/backup/구버전 등이 들어 있는지 확인해 보세요.'
  },
  kpi_err: {
    title: '🔴 확정오류 카드 (클릭 필터)',
    summary: '수식 에러(#REF!/#VALUE!), 숨김행 합산, KS 단위중량 오기, 산출식 불일치 등 즉시 수정이 필요한 오류 건수입니다.',
    how: '이 카드를 클릭하면 좌측 목록에서 [확정오류]만 모아 볼 수 있고, 한 번 더 클릭하면 필터가 해제됩니다.',
    tip: '검토 시간이 촉박할 때는 빨간색 확정오류부터 우선 처리하세요.'
  },
  kpi_warn: {
    title: '🟡 검토필요 카드 (클릭 필터)',
    summary: 'SUM 범위 누락 의심, 수식열 직접 숫자 입력, 단위 혼용, 도면↔엑셀 차이 등 담당자 확인이 필요한 항목 건수입니다.',
    how: '카드를 클릭하면 [검토필요] 항목만 필터링됩니다. 확인 후 의도된 설계라면 [❌ 제외]로 처리하세요.',
    tip: '반복되는 의도적 예외는 상세 화면의 [🙈 다음에도 제외]로 등록할 수 있습니다.'
  },
  kpi_acc: {
    title: '✅ 채택 / 반영완료 현황',
    summary: '수정지시서에 포함될 [채택] 항목 수와 설계 수정이 끝난 [반영완료] 항목 수를 보여줍니다.',
    how: '좌측 목록 체크박스나 상세 화면 상태 버튼으로 항목을 분류하면 실시간으로 집계됩니다.',
    tip: '[❌ 제외] 처리한 항목은 자동으로 채택이 해제되어 수정지시서에서 빠집니다.'
  },
  history_select: {
    title: '🕒 검토 이력 바로 열기',
    summary: '이전 검토 결과들은 자동으로 저장되어, 다시 검토를 돌리지 않고도 클릭 한 번으로 즉시 불러와 이어서 작업할 수 있습니다.',
    how: '드롭다운에서 이전 검토 건을 고르면 당시 상태·담당자·메모까지 그대로 열립니다.',
    tip: '오래된 이력을 지우거나 화면을 비우려면 바로 옆 [🗑️ 이력 관리] 버튼을 누르세요.'
  },
  history_mgr: {
    title: '🗑️ 이력 관리 (이전 검토 삭제 · 화면 비우기)',
    summary: '저장된 이전 검토 이력을 개별 삭제하거나 한 번에 전체 삭제하고, 현재 열려 있는 검토 화면을 깨끗하게 비울 수 있습니다.',
    how: '• [🧹 현재 화면 비우기]: 화면의 이전 검토 결과만 즉시 초기화합니다.\n• [🗑️ 저장된 이전 이력 전체 삭제]: 프로그램 내부에 저장된 이전 검토 이력을 모두 삭제합니다.\n• 개별 행의 [🗑️ 삭제]: 원하는 이전 검토 1건만 골라 삭제합니다.',
    tip: '원본 엑셀·CAD 파일과 output 폴더에 내보낸 수정지시서/리포트는 절대 삭제되지 않습니다.'
  },
  export_order: {
    title: '📥 수정지시서 (.xlsx) 저장',
    summary: '검수한 항목을 깔끔한 A4 인쇄용 엑셀 수정지시서(요약·상세·CAD 검산·물량 분석 포함)로 생성해 저장합니다.',
    how: '기본값은 [채택 전체]이며, [📤 내보내기 ▾]에서 [🔴 수정요청만]이나 [🚨 재검토 미반영+신규만]으로 범위를 좁혀 출력할 수도 있습니다.',
    tip: '저장된 파일은 output 폴더에 생성되며 브라우저에서도 자동 다운로드됩니다.'
  },
  export_menu: {
    title: '📤 내보내기 메뉴 & 출력 범위 선택',
    summary: '출력 대상 범위(채택 전체 / 수정요청만 / 미처리만 / 재검토 미반영+신규 / 전체)를 정하고 수정지시서·공유 HTML·원본보존 검토표시본을 생성합니다.',
    how: '1) 상단 드롭다운에서 출력할 범위를 선택하세요.\n2) 원하는 파일 형식 버튼을 누르면 output 폴더에 자동 저장됩니다.',
    tip: '팀원·설계사에게 가장 빠르게 보내려면 [🌐 공유 리포트 (.html)]를 추천합니다.'
  },
  export_html: {
    title: '🌐 공유 리포트 (.html)',
    summary: '오류 목록, 엑셀 근거, CAD 도면 빨간색 위치 표시, 공종별 물량 요약까지 하나의 HTML 파일로 묶어 저장합니다.',
    how: '생성된 .html 파일 1개만 메신저나 이메일로 보내면, 받는 사람 PC에 프로그램이 없어도 더블클릭만으로 그대로 열람할 수 있습니다.',
    tip: '인터넷이 끊긴 폐쇄망 환경에서도 100% 열립니다.'
  },
  export_annotated: {
    title: '📥 원본보존 검토표시본 (Excel)',
    summary: '원본 엑셀의 서식·수식·그림(WMF)을 그대로 유지한 복사본을 만들고, 오류가 있는 셀에 노란/빨간 색칠과 검토 메모를 자동으로 달아줍니다.',
    how: '원본 파일은 절대 수정하지 않고 output/검토표시본_... 폴더에 복사본과 ZIP을 새로 생성합니다.',
    tip: '이 기능은 PC에 Microsoft Excel이 설치되어 있어야 동작합니다.'
  },
  open_out: {
    title: '📂 결과폴더 열기 (output)',
    summary: '생성된 수정지시서(.xlsx), 공유 리포트(.html), 검토표시본이 저장되는 output 폴더를 윈도우 탐색기로 바로 엽니다.',
    how: '내보내기 후 저장 위치를 찾기 어려울 때 클릭하세요.',
    tip: '내보낸 파일들은 프로그램 이력을 삭제해도 output 폴더에 그대로 안전하게 남아 있습니다.'
  },
  tab_issues: {
    title: '📋 검토 이슈 목록 & 팀 검수 탭',
    summary: '엑셀 수식·규격·도면 대조에서 검출된 모든 이슈를 좌측 목록에서 고르고, 우측에서 엑셀 셀 미리보기·CAD 도면·메모·상태를 관리하는 메인 화면입니다.',
    how: '키보드 ↑↓ 화살표로 항목을 빠르게 넘기고, 숫자키 1(수정요청)·2(반영완료)·3(제외)·0(검토중)으로 즉시 체크할 수 있습니다.',
    tip: '처음 검토할 때는 [🎯 핵심만 보기]와 [📦 동일 원인 묶기]를 활용하면 작업 속도가 3배 이상 빨라집니다.'
  },
  tab_qty: {
    title: '📊 공종별 물량·타당성 탭',
    summary: '콘크리트·철근·거푸집·토공·강재 등 주요 자재를 공종별로 자동 집계하고, 철근비·거푸집비·토공 수지·총괄표 불일치 같은 이상치를 진단합니다.',
    how: '프로젝트 연장(m)을 입력하면 m당 단가/물량 원단위까지 즉시 계산되며, AI 설정 시 [🤖 AI 시니어 감리 심층 진단]도 실행할 수 있습니다.',
    tip: '각 공종 행에 마우스를 올리면 집계에 사용된 시트명과 상세 진단 이유를 확인할 수 있습니다.'
  },
  tab_cad: {
    title: '📐 CAD 재료표 KS 검산 탭',
    summary: '도면 내 철근표·강재 재료표에서 추출한 직경/규격별 단위중량과 총중량을 KS 표준(KS D 3504, KS D 3502 등)과 자동 대조합니다.',
    how: '표의 아무 행을 클릭하면 오른쪽 서랍에 해당 CAD 도면 위치가 빨간색 강조로 바로 열리며, 휠 확대·드래그 이동·더블클릭 전체화면이 가능합니다.',
    tip: '↑↓ 키보드 화살표로 재료표 행을 넘기며 도면을 연속 확인할 수 있습니다.'
  },
  diff_btn: {
    title: '🔄 재검토 비교 (1차 검토 vs 현재 수정본)',
    summary: '설계사가 수정해 온 2차 수량산출서를 새로 검토한 뒤, 이전(1차) 검토와 자동 대조해 해결됨 / 미반영 / 신규 발생 / 기존 제외 승계를 판정합니다.',
    how: '1) 수정본 폴더를 [▶ 검토 실행]으로 완전히 새로 검토합니다.\n2) 이 버튼을 눌러 비교할 1차 검토 이력(또는 .qto.json 파일)을 선택하세요.',
    tip: '파일명의 _v2, 날짜 변경이나 행 번호가 몇 줄 밀린 경우에도 자동으로 매칭합니다.'
  },
  save_qto: {
    title: '💾 검토 저장 (.qto.json)',
    summary: '현재 검토 결과와 체크 상태·담당자·팀 메모·수정지시 문구를 파일 1개로 저장합니다.',
    how: '다른 PC로 옮겨 이어서 작업하거나, 팀원에게 전달해 각자 검수한 뒤 다시 [📂 불러오기 / 병합]으로 합칠 때 사용합니다.',
    tip: '일반 로컬 작업은 프로그램 내부 이력에도 자동 저장됩니다.'
  },
  load_merge: {
    title: '📂 불러오기 / 병합 (.qto.json)',
    summary: '저장해 둔 .qto.json 파일을 열거나, 현재 열려 있는 검토 결과에 팀원이 작업한 상태·메모를 하나로 병합합니다.',
    how: '현재 화면이 비어 있으면 바로 불러오고, 이미 검토가 열려 있으면 [새로 열기] 또는 [팀원 검수 내용 병합] 중 선택할 수 있습니다.',
    tip: '병합 시 팀원끼리 서로 다른 항목에 남긴 메모가 유실되지 않고 안전하게 합쳐집니다.'
  },
  collab_link: {
    title: '🔗 사내 실시간 협업 링크',
    summary: '같은 사내망(LAN) 팀원에게 주소만 보내면 설치 없이 웹 브라우저로 바로 접속해 함께 검수할 수 있는 협업 링크를 복사합니다.',
    how: '버튼을 누르면 협업 서버가 켜지고 주소가 클립보드에 복사됩니다. 이 프로그램을 닫으면 협업 서버도 자동 종료됩니다.',
    tip: '팀원은 내 PC 폴더 경로에 접근할 수 없도록 보안 처리되어 있으며, 공유된 검토 건만 함께 검수합니다.'
  },
  sync_btn: {
    title: '🔄 동기화 / ⏱ 자동 동기화',
    summary: '협업 링크로 함께 검수 중인 팀원이 변경한 상태·담당자·메모를 최신 내용으로 불러옵니다.',
    how: '[🔄 동기화]는 지금 즉시 갱신하고, 옆의 [⏱ 자동]을 켜두면 15초마다 팀원 변경사항을 자동으로 반영합니다.',
    tip: '새로 [▶ 검토 실행]을 시작하면 이전 협업 자동동기화는 안전하게 자동 해제됩니다.'
  },
  view_mode: {
    title: '📄 목록 / 📦 동일 원인 묶기 / 📁 파일별 묶기',
    summary: '이슈 목록을 보는 방식을 전환합니다.',
    how: '• [📄 목록]: 심각도와 증감량 순으로 한 줄씩 봅니다.\n• [📦 동일 원인 묶기]: 같은 오류 원인끼리 묶어 [일괄요청·일괄완료·일괄제외]를 한 번에 처리합니다.\n• [📁 파일별 묶기]: 파일 단위로 묶어 담당자를 일괄 배정할 때 편리합니다.',
    tip: '묶음 헤더를 클릭하면 접고 펼칠 수 있습니다.'
  },
  core_mode: {
    title: '🎯 핵심만 보기 / 🔍 전체(정밀) 보기',
    summary: '처음 검토할 때 물량·금액에 직접 영향을 주는 핵심 오류만 먼저 보여주고, 단순 소수점/반올림 참고 알림은 잠시 숨겨줍니다.',
    how: '핵심 항목을 먼저 끝낸 뒤 버튼을 한 번 더 눌러 [전체(정밀) 보기]로 세부 항목까지 마저 확인하세요.',
    tip: '숨겨진 세부 건수가 버튼 괄호 안에 표시되므로 누락될 걱정이 없습니다.'
  },
  mini_prog: {
    title: '📈 처리 진행률',
    summary: '현재 표시 중인 이슈 중 [반영완료] 또는 [제외]로 결론이 난 비율을 보여줍니다.',
    how: '검토가 끝날수록 초록색 막대가 100%로 채워집니다.',
    tip: '상단 상태 칩 [⏳ 검토중]을 누르면 아직 판단하지 않은 항목만 골라 볼 수 있습니다.'
  },
  domain_filter: {
    title: '🏷️ 업무 영역 필터',
    summary: '수식·집계 / 규격·단위·중량 / 도면↔엑셀 / 물량·총괄표 / 반올림·참고 등 영역별로 이슈를 모아 봅니다.',
    how: '담당 파트에 맞는 영역만 골라 집중 검수할 때 유용합니다.',
    tip: '상단 검색창·상태 칩과 조합해서 사용할 수 있습니다.'
  },
  search_box: {
    title: '🔎 통합 검색창',
    summary: '파일명, 시트명, 셀 위치, 오류 유형, 공종명, 담당자, 팀 메모 내용을 실시간으로 검색합니다.',
    how: '예: "교대", "D25", "홍길동", "#REF" 등을 입력하면 일치하는 항목만 즉시 걸러집니다.',
    tip: '검색을 풀려면 입력 내용을 지우세요.'
  },
  status_filter: {
    title: '📌 상태별 빠른 필터 칩',
    summary: '전체 / 검토중 / 수정요청 / 반영완료 / 제외 상태별로 항목을 한 번에 걸러 봅니다.',
    how: '각 칩 옆의 숫자로 남은 건수를 바로 확인하고 클릭해 전환하세요.',
    tip: '목록 각 행의 [요청 / ✓완료 / 제외] 버튼으로도 즉시 상태를 바꿀 수 있습니다.'
  },
  mine_filter: {
    title: '👤 내 담당만 보기',
    summary: '우측 상단 [👤 내 이름(선택)]에 입력한 본인 이름으로 배정된 항목만 모아 봅니다.',
    how: '팀 단위로 파일·공종을 나눠 검수할 때 내 몫만 집중 처리할 수 있습니다.',
    tip: '먼저 오른쪽 위 [👤 내 이름(선택)] 칸에 본인 이름을 입력해 두세요.'
  },
  detail_status: {
    title: '✅ 이슈 상태 빠른 체크 (단축키 1/2/3/0)',
    summary: '선택한 이슈를 검토중 / 수정요청 / 반영완료 / 제외 중 하나로 지정합니다.',
    how: '• 🔴 수정요청 (키 1): 설계사에 수정 요청할 항목 (수정지시서 포함)\n• ✅ 반영완료 (키 2): 수정 반영이 확인된 항목\n• ❌ 제외 (키 3): 의도된 설계 또는 오탐 (수정지시서 자동 제외)\n• ⏳ 검토중 (키 0): 아직 확인 중',
    tip: '오른쪽 [⚡ 연속검수]를 켜면 상태를 누르자마자 다음 미검토 항목으로 자동 이동합니다.'
  },
  fast_advance: {
    title: '⚡ 빠른 연속 검수',
    summary: '상태 버튼(수정요청·반영완료·제외)이나 숫자 단축키를 누르면 자동으로 다음 [검토중] 항목으로 바로 넘어가는 기능입니다.',
    how: '이슈가 수십 건 이상일 때 체크해 두면 마우스 이동 없이 빠르게 연속 검수할 수 있습니다.',
    tip: '설정 상태는 이 PC에 자동 기억됩니다.'
  },
  ai_polish: {
    title: '✨ AI 문구 다듬기',
    summary: '자동 생성된 수정지시 문구를 설계사/발주처에 바로 제출할 수 있는 공손하고 명확한 공문체로 다듬어 줍니다.',
    how: '문구가 마음에 들면 [💾 메모·지시문 저장]을 눌러 반영하세요.',
    tip: '[⚙️ 설정 → AI 심층 진단]에서 Gemini/OpenAI/Ollama를 연결한 경우에만 동작하며, 기본 검토에는 필수가 아닙니다.'
  },
  ignore_btn: {
    title: '🙈 다음에도 제외 (반복 예외 기억)',
    summary: '이 현장 특성상 의도된 표기이거나 반복 오탐인 항목을 예외 패턴으로 저장해, 다음 재검토부터 자동으로 [제외] 처리합니다.',
    how: '현재 프로젝트에만 적용할지, 모든 프로젝트에 적용할지 선택하고 간단한 사유를 남기면 됩니다.',
    tip: '등록한 예외는 [⚙️ 설정 → 🙈 반복 예외(오탐) 관리]에서 언제든 확인·삭제할 수 있습니다.'
  },
  cad_geom: {
    title: '📐 도면 치수·블록 요약',
    summary: '해당 CAD 도면에 적힌 주요 치수, 면적 표기, 닫힌 폴리라인 수, 블록(심볼) 개수를 추출해 보여줍니다.',
    how: '도면에서 수량 산출 근거 치수나 개소 수를 빠르게 교차 확인할 때 클릭하세요.',
    tip: '도면을 캐드 프로그램으로 열지 않고도 핵심 수치 요약을 바로 볼 수 있습니다.'
  },
  excel_preview: {
    title: '📊 엑셀 해당 위치 미리보기',
    summary: '오류가 검출된 엑셀 시트의 해당 셀 주변을 빨간색 강조로 바로 보여줍니다.',
    how: '• 아무 셀이나 클릭하면 위 수식 입력줄(fx)에 수식과 계산값이 뜹니다.\n• [ƒx 수식 보기]: 시트 전체를 수식 모드로 전환합니다.\n• [🔍 크게 보기]: 넓은 전체화면으로 봅니다.\n• [📂 엑셀 열기]: 내 PC의 실제 원본 엑셀 파일을 엽니다.',
    tip: '수정된 엑셀로 파일을 바꾼 뒤 [▶ 검토 실행]을 다시 누르면 미리보기 캐시도 즉시 새로고침됩니다.'
  },
  cad_svg: {
    title: '📍 CAD 도면 미리보기',
    summary: '오류가 발견된 CAD 도면의 정확한 좌표 위치와 해당 행을 빨간색으로 강조해 보여줍니다.',
    how: '• 마우스 휠: 확대/축소\n• 마우스 드래그: 도면 이동\n• 더블클릭 또는 [🔍 크게 보기]: 전체화면으로 확대',
    tip: 'AutoCAD가 설치되어 있지 않은 PC에서도 도면 오류 위치를 바로 확인할 수 있습니다.'
  },
  qty_len: {
    title: '📏 프로젝트 연장 · 규모 입력',
    summary: '노선 연장(m)과 구조물 규모 메모를 입력하면 전체 및 공종별 m당 콘크리트·철근·토공 원단위를 즉시 계산하고 연장 대비 이상치를 진단합니다.',
    how: '연장(예: 250)을 입력하고 [📐 연장·규모 반영]을 누르세요. 입력값은 저장되어 수정지시서와 AI 심층 진단에도 함께 반영됩니다.',
    tip: '도면이나 산출서에 연장이 적혀 있으면 자동으로 추정해 채워주며, 직접 수정할 수 있습니다.'
  },
  ai_deep: {
    title: '🤖 AI 시니어 감리 심층 진단',
    summary: '공종별 세부 품목(BOM), CAD 도면 주기(강도·강종·강재), 검출 오류 통계를 종합해 AI가 시니어 감리 관점의 4대 심층 소견을 작성합니다.',
    how: '실행 결과는 자동 저장되며, [📥 수정지시서(.xlsx)]와 [🌐 공유 리포트(.html)]에도 함께 포함됩니다.',
    tip: '완전 선택 기능입니다. [⚙️ 설정 → AI 심층 진단]에서 API 키를 입력하면 바로 사용할 수 있습니다.'
  }
};

let _HOVER_HELP_KEY = null;
let _CURRENT_F1_KEY = null;
let _F1_CUE_TIMER = null;
let _LAST_MOUSE_X = 0;
let _LAST_MOUSE_Y = 0;

function getHoveredHelpKey() {
  if (_HOVER_HELP_KEY) return _HOVER_HELP_KEY;
  try {
    const el = document.elementFromPoint(_LAST_MOUSE_X, _LAST_MOUSE_Y);
    const holder = el && el.closest ? el.closest('[data-help]') : null;
    return holder ? holder.getAttribute('data-help') : null;
  } catch (e) {
    return null;
  }
}

function getDefaultHelpKeyForContext() {
  if (!REPORT) return 'f1_guide';
  if (CURRENT_TAB === 'qty') return 'tab_qty';
  if (CURRENT_TAB === 'cad') return 'tab_cad';
  if (CURRENT_TAB === 'boqDiff') return 'tab_boq_diff';
  if (CURRENT_TAB === 'boqCost') return 'tab_boq_cost';
  return 'tab_issues';
}

function _hideF1FloatCue() {
  if (_F1_CUE_TIMER) { clearTimeout(_F1_CUE_TIMER); _F1_CUE_TIMER = null; }
  const cue = document.getElementById('f1FloatCue');
  if (cue) cue.classList.remove('show');
}

function _showF1FloatCue(key) {
  const info = F1_HELP_CATALOG[key];
  const cue = document.getElementById('f1FloatCue');
  const txt = document.getElementById('f1FloatText');
  if (!info || !cue || !txt) return;
  if (document.querySelector('.modal-bg.open')) {
    cue.classList.remove('show');
    return;
  }
  const shortTitle = info.title.replace(/^[^\s]+\s*/, '');
  txt.textContent = `${shortTitle} 설명 보기`;
  if (_F1_CUE_TIMER) clearTimeout(_F1_CUE_TIMER);
  _F1_CUE_TIMER = setTimeout(() => {
    if (_HOVER_HELP_KEY === key && !document.querySelector('.modal-bg.open')) {
      cue.classList.add('show');
    }
  }, 180);
}

document.addEventListener('mousemove', e => {
  _LAST_MOUSE_X = e.clientX;
  _LAST_MOUSE_Y = e.clientY;
}, { passive: true });

document.addEventListener('mouseover', e => {
  const holder = e.target && e.target.closest ? e.target.closest('[data-help]') : null;
  const key = holder ? holder.getAttribute('data-help') : null;
  if (key === _HOVER_HELP_KEY) return;
  _HOVER_HELP_KEY = key;
  if (key && F1_HELP_CATALOG[key]) {
    _showF1FloatCue(key);
  } else {
    _hideF1FloatCue();
  }
});

document.addEventListener('mouseout', e => {
  if (!e.relatedTarget) {
    _HOVER_HELP_KEY = null;
    _hideF1FloatCue();
  }
});

function showF1HelpForKey(key) {
  const info = F1_HELP_CATALOG[key] || F1_HELP_CATALOG.f1_guide;
  _CURRENT_F1_KEY = F1_HELP_CATALOG[key] ? key : 'f1_guide';
  _hideF1FloatCue();
  const titleEl = document.getElementById('f1HelpTitle');
  const bodyEl = document.getElementById('f1HelpBody');
  const modalEl = document.getElementById('f1HelpModal');
  if (!titleEl || !bodyEl || !modalEl) return;
  titleEl.textContent = info.title;
  const howLines = String(info.how || '').split('\n').map(l => `<div>${esc(l)}</div>`).join('');
  bodyEl.innerHTML = `
    <div style="font-size:13px;font-weight:600;color:#0f172a;line-height:1.6;">${esc(info.summary)}</div>
    ${info.how ? `<div class="f1-help-sec"><b>📌 이렇게 사용하세요</b>${howLines}</div>` : ''}
    ${info.tip ? `<div class="f1-help-sec" style="background:#eff6ff;border-color:#bfdbfe;"><b style="color:#1d4ed8;">💡 알아두면 좋은 점</b><div>${esc(info.tip)}</div></div>` : ''}
  `;
  modalEl.classList.add('open');
}

function closeF1Help() {
  const modalEl = document.getElementById('f1HelpModal');
  if (modalEl) modalEl.classList.remove('open');
  _CURRENT_F1_KEY = null;
}

init();
</script>
</body>
</html>
"""


class WorkbenchHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        return

    def _sid(self) -> str:
        return self.headers.get("X-Session-Id") or "default"

    def _get_report(self) -> Optional[ReviewReport]:
        with _LOCK:
            rec = _SESSIONS.get(self._sid())
            if not rec:
                return None
            rid = rec.get("run_id")
            if rid and rid in _SHARED_RUNS:
                return _SHARED_RUNS[rid]
            return rec.get("report")

    def _set_report(self, rep: ReviewReport) -> None:
        rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
        with _LOCK:
            if rid:
                _SHARED_RUNS[int(rid)] = rep
            _SESSIONS[self._sid()] = {"report": rep, "run_id": int(rid) if rid else None, "updated": time.time()}
        _cleanup_old_sessions()

    def _clear_session_report(self) -> None:
        with _LOCK:
            _SESSIONS.pop(self._sid(), None)

    def _send_json(self, obj: Any, status: int = 200):
        raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def _send_text(self, text: str, content_type: str = "text/plain; charset=utf-8", status: int = 200):
        raw = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(parsed.query)

        if parsed.path == "/":
            self._send_text(HTML_PAGE, "text/html; charset=utf-8")

        elif parsed.path == "/api/health":
            client_ip = self.client_address[0] if self.client_address else ""
            is_local = client_ip in ("127.0.0.1", "::1", "localhost")
            self._send_json({
                "ok": True,
                "version": get_current_version(),
                "oda_available": bool(find_oda_converter()),
                "excel_com_available": _check_excel_com_available(),
                "ai": mask_ai_settings(load_ai_settings()),
                "startup_update": get_startup_update_status(),
                "is_local_client": is_local,
                "lan_ip": _get_local_lan_ip(),
            })

        elif parsed.path == "/api/progress":
            self._send_json(_get_progress(self._sid()))

        elif parsed.path == "/api/startup_update":
            self._send_json(wait_for_startup_update_status(timeout=5.0))

        elif parsed.path == "/api/presets":
            projects = []
            if os.path.isdir(WORKSPACE_ROOT):
                for fn in sorted(os.listdir(WORKSPACE_ROOT)):
                    full = os.path.join(WORKSPACE_ROOT, fn)
                    if os.path.isdir(full) and fn.lower().startswith("sample"):
                        projects.append({"name": fn, "path": full})
            self._send_json({"projects": projects, "packs": list_available_rule_packs()})

        elif parsed.path == "/api/ai_settings":
            self._send_json(mask_ai_settings(load_ai_settings()))

        elif parsed.path == "/api/cache_status":
            self._send_json(_get_cache_status())

        elif parsed.path == "/api/history":
            req_mode = qs.get("mode", [""])[0].strip()
            runs = []
            if os.path.exists(HISTORY_DB):
                conn = None
                try:
                    conn = sqlite3.connect(HISTORY_DB)
                    _ensure_runs_table(conn)
                    if req_mode in ("qto_cad", "boq_qto"):
                        rows = conn.execute(
                            "SELECT id, created_at, project_name, issue_count, COALESCE(review_mode, 'qto_cad') FROM runs WHERE COALESCE(review_mode, 'qto_cad') = ? ORDER BY id DESC LIMIT 25",
                            (req_mode,),
                        ).fetchall()
                    else:
                        rows = conn.execute(
                            "SELECT id, created_at, project_name, issue_count, COALESCE(review_mode, 'qto_cad') FROM runs ORDER BY id DESC LIMIT 25"
                        ).fetchall()
                    for rid, ts, pname, icnt, rmode in rows:
                        runs.append({
                            "id": rid,
                            "date": time.strftime("%m-%d %H:%M", time.localtime(ts)),
                            "project_name": pname,
                            "issue_count": icnt,
                            "review_mode": rmode or "qto_cad",
                        })
                except Exception:
                    pass
                finally:
                    if conn is not None:
                        conn.close()
            self._send_json({"runs": runs})

        elif parsed.path == "/api/ignore_patterns":
            self._send_json({"patterns": load_ignore_patterns(CACHE_ROOT)})

        elif parsed.path == "/api/history_load":
            rid_s = qs.get("id", [""])[0]
            if not rid_s.isdigit():
                return self._send_json({"error": "유효하지 않은 이력 ID입니다."}, 400)
            rid = int(rid_s)
            with _LOCK:
                cached = _SHARED_RUNS.get(rid)
            if cached is not None:
                self._set_report(cached)
                return self._send_json(cached.to_dict())
            try:
                raw = load_report_sqlite(rid, HISTORY_DB)
                if not raw:
                    return self._send_json({"error": "이력을 찾을 수 없습니다."}, 404)
                rep = _report_from_dict(raw)
                rep.stats["run_id"] = rid
            except Exception as exc:
                return self._send_json({"error": f"이력 데이터 손상: {exc}"}, 500)
            with _LOCK:
                existing = _SHARED_RUNS.get(rid)
                if existing is not None:
                    rep = existing
                else:
                    _SHARED_RUNS[rid] = rep
            self._set_report(rep)
            self._send_json(rep.to_dict())

        elif parsed.path == "/api/cad_svg":
            rep = self._get_report()
            if not rep:
                return self._send_text("<svg></svg>", "image/svg+xml", 404)
            issue_id = qs.get("issue_id", [""])[0]
            table_idx = qs.get("table_idx", [""])[0]
            dxf_map = rep.stats.get("dxf_map", {})
            dxf_map_by_path = rep.stats.get("dxf_map_by_path", {})

            try:
                if issue_id:
                    it = next((x for x in rep.issues if x.issue_id == issue_id), None)
                    if not it or not it.meta.get("dxf_path"):
                        return self._send_text("<svg width='400' height='60'><text x='12' y='34'>CAD 좌표 정보 없음</text></svg>", "image/svg+xml")
                    m = it.meta
                    svg = render_dxf_region_svg(
                        m["dxf_path"],
                        center_x=float(m["cx"]),
                        center_y=float(m["cy"]),
                        half_w=float(m.get("half_w", 9000.0)),
                        half_h=float(m.get("half_h", 4500.0)),
                        highlight_y=float(m["row_y"]) if m.get("row_y") is not None else None,
                        highlight_label=f"{it.file_name} | {it.location}",
                    )
                    return self._send_text(svg, "image/svg+xml; charset=utf-8")

                if table_idx.isdigit():
                    idx = int(table_idx)
                    if 0 <= idx < len(rep.cad_material_tables):
                        tb = rep.cad_material_tables[idx]
                        dxf_p = dxf_map_by_path.get(tb.drawing_path) or dxf_map.get(tb.drawing_file, "")
                        svg = render_dxf_region_svg(
                            dxf_p,
                            center_x=float(tb.x_coord) - 1800.0,
                            center_y=float(tb.y_coord),
                            half_w=7500.0,
                            half_h=3800.0,
                            highlight_y=float(tb.y_coord),
                            highlight_label=f"{tb.drawing_file} | {tb.spec}",
                        )
                        return self._send_text(svg, "image/svg+xml; charset=utf-8")
            except Exception as exc:
                return self._send_text(
                    f"<svg width='480' height='80' xmlns='http://www.w3.org/2000/svg'><text x='12' y='44' fill='#ef4444'>CAD SVG 렌더링 오류: {html.escape(str(exc)[:80])}</text></svg>",
                    "image/svg+xml; charset=utf-8",
                    500,
                )
            self._send_text("<svg></svg>", "image/svg+xml", 404)

        elif parsed.path == "/api/excel_preview":
            rep = self._get_report()
            issue_id = qs.get("issue_id", [""])[0]
            wide = qs.get("wide", ["0"])[0] == "1"
            side = qs.get("side", [""])[0].strip().lower()
            if not rep or not issue_id:
                return self._send_json({"error": "활성 검토 결과 또는 이슈가 없습니다."}, 404)
            it = next((x for x in rep.issues if x.issue_id == issue_id), None)
            if not it:
                return self._send_json({"error": "이슈를 찾을 수 없습니다."}, 404)
            if side == "qto" and isinstance(it.meta, dict) and it.meta.get("qto_file_path"):
                qto_stub = AuditIssue(
                    issue_id=it.issue_id, severity=it.severity, source=it.source, category=it.category,
                    file_name=str(it.meta.get("qto_file_name") or os.path.basename(it.meta["qto_file_path"])),
                    file_path=str(it.meta["qto_file_path"]),
                    sheet_or_drawing=str(it.meta.get("qto_sheet") or it.sheet_or_drawing),
                    location=str(it.meta.get("qto_location") or it.location),
                    item_name=it.item_name, current_value="", expected_value="", diff_value="",
                    unit="", formula_or_expr="", detail="", instruction="",
                )
                readable, _ = _resolve_excel_paths_for_issue(rep, qto_stub)
                sheet_t, loc_t, fn_t = qto_stub.sheet_or_drawing, qto_stub.location, qto_stub.file_name
            else:
                readable, _ = _resolve_excel_paths_for_issue(rep, it)
                sheet_t, loc_t, fn_t = it.sheet_or_drawing, it.location, it.file_name
            if not readable or not os.path.isfile(_win_long_path(readable)):
                return self._send_json({"error": f"엑셀 원본/캐시 파일을 찾을 수 없습니다 ({fn_t})."}, 404)
            try:
                prev = extract_excel_preview(
                    readable,
                    sheet_t,
                    loc_t,
                    pad_rows=14 if wide else 6,
                    pad_cols=8 if wide else 5,
                )
                self._send_json(prev)
            except Exception as exc:
                self._send_json({"error": f"엑셀 미리보기 생성 실패: {exc}"}, 400)

        elif parsed.path == "/api/cad_geometry":
            rep = self._get_report()
            fname = qs.get("file", [""])[0]
            if not rep or not fname:
                return self._send_json({"error": "도면 정보를 찾을 수 없습니다."}, 404)
            dxf_p = rep.stats.get("dxf_map_by_path", {}).get(fname) or rep.stats.get("dxf_map", {}).get(fname)
            if not dxf_p:
                return self._send_json({"error": "해당 도면의 DXF 캐시가 없습니다."}, 404)
            try:
                self._send_json(extract_dxf_geometry_summary(dxf_p))
            except Exception as exc:
                self._send_json({"error": f"도면 기하 분석 실패: {exc}"}, 500)

        elif parsed.path == "/api/download":
            tok = qs.get("token", [""])[0]
            now_ts = time.time()
            with _LOCK:
                info = _DOWNLOAD_TOKENS.get(tok)
                if info and now_ts - info.get("created", 0) > 3600:
                    _DOWNLOAD_TOKENS.pop(tok, None)
                    info = None
            if not info or not os.path.exists(info["path"]):
                return self._send_json({"error": "다운로드 링크가 만료되었습니다."}, 404)
            try:
                fsize = os.path.getsize(info["path"])
                encoded_name = urllib.parse.quote(info["name"])
                ascii_fallback = re.sub(r"[^A-Za-z0-9._\-]", "_", info["name"]) or "qto_export"
                self.send_response(200)
                self.send_header("Content-Type", "application/octet-stream")
                self.send_header("Content-Disposition", f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded_name}')
                self.send_header("Content-Length", str(fsize))
                self.end_headers()
                with open(info["path"], "rb") as fp:
                    while True:
                        chunk = fp.read(256 * 1024)
                        if not chunk:
                            break
                        self.wfile.write(chunk)
            except Exception as exc:
                self._send_json({"error": f"다운로드 오류: {exc}"}, 500)

        else:
            self._send_json({"error": "Not found"}, 404)

    def _is_local_client(self) -> bool:
        client_ip = self.client_address[0] if self.client_address else ""
        return client_ip in ("127.0.0.1", "::1", "localhost")

    def _check_csrf_origin(self) -> bool:
        """Reject cross-origin browser POSTs (CSRF guard); allow same-origin and non-browser clients."""
        origin = (self.headers.get("Origin") or "").strip()
        if not origin:
            return True
        try:
            op = urllib.parse.urlparse(origin)
            ohost = (op.hostname or "").lower()
            host_hdr = (self.headers.get("Host") or "").split(":")[0].strip().lower()
            return ohost in ("127.0.0.1", "localhost", "::1") or (host_hdr and ohost == host_hdr)
        except Exception:
            return False

    def do_POST(self):
        if not self._check_csrf_origin():
            return self._send_json({"error": "허용되지 않은 외부 출처(Origin) 요청입니다."}, 403)
        parsed = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(parsed.query)
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if length < 0:
                raise ValueError("negative length")
        except Exception:
            return self._send_json({"error": "유효하지 않은 Content-Length 헤더입니다."}, 400)

        if parsed.path == "/api/upload_zip":
            if length <= 0 or length > 2048 * 1024 * 1024:
                return self._send_json({"error": "ZIP 파일 크기는 2GB 이하만 지원합니다."}, 400)
            raw_fn = qs.get("filename", ["upload.zip"])[0]
            packs = [p for p in qs.get("packs", ["common_ks,pack_power_tunnel,pack_bridge"])[0].split(",") if p]
            include_cad = qs.get("include_cad", ["1"])[0] == "1"
            pa_only = qs.get("print_area_only", ["1"])[0] == "1"

            sid = self._sid()
            self._clear_session_report()
            clear_preview_cache()
            t_st = time.time()
            _set_progress(sid, True, "1/4 단계 · ZIP 파일 수신 중", raw_fn, 2, started_at=t_st, step=1, trade="ZIP 수신")
            os.makedirs(UPLOAD_ROOT, exist_ok=True)
            sess_dir = os.path.join(UPLOAD_ROOT, f"u_{uuid.uuid4().hex[:8]}")
            tmp_zip = os.path.join(UPLOAD_ROOT, f"_tmp_{uuid.uuid4().hex[:8]}.zip")
            succeeded = False
            try:
                # Stream request body in 4MB chunks directly to disk (ZERO RAM spike!)
                remaining = length
                with open(tmp_zip, "wb") as tf:
                    while remaining > 0:
                        chunk = self.rfile.read(min(4 * 1024 * 1024, remaining))
                        if not chunk:
                            break
                        tf.write(chunk)
                        remaining -= len(chunk)
                _set_progress(sid, True, "1/4 단계 · ZIP 압축 해제 중", raw_fn, 4, started_at=t_st, step=1, trade="압축 해제")
                proj_dir = _safe_extract_zip_file(
                    tmp_zip,
                    sess_dir,
                    progress_cb=lambda idx, tot, fn: _set_progress(
                        sid, True, f"1/4 단계 · ZIP 압축 해제 중 ({idx}/{tot})", fn,
                        4 + int(5 * idx / max(tot, 1)), started_at=t_st, step=1, trade="압축 해제",
                    ),
                )
                cfg = ScopeConfig(
                    restrict_to_print_area=pa_only,
                    exclude_hidden_sheets=pa_only,
                    exclude_hidden_rows=pa_only,
                    exclude_hidden_cols=pa_only,
                )
                rep = run_project_review(
                    project_dir=proj_dir,
                    rule_packs=packs,
                    include_cad=include_cad,
                    cfg=cfg,
                    status_cb=lambda stg, det, pct, step=1, trade="": _set_progress(
                        sid, True, stg, det, pct, started_at=t_st, step=step, trade=trade
                    ),
                )
                if raw_fn:
                    rep.project_name = os.path.splitext(os.path.basename(raw_fn))[0]
                    apply_ignore_patterns_to_report(rep, CACHE_ROOT)
                    if rep.stats.get("run_id"):
                        update_report_sqlite(rep.stats["run_id"], rep, HISTORY_DB)
                self._set_report(rep)
                succeeded = True
                _set_progress(sid, False, "검토 완료!", f"총 {len(rep.issues)}건 검출", 100, started_at=t_st, step=4, trade="완료")
                return self._send_json(rep.to_dict())
            except Exception as exc:
                _set_progress(sid, False, "오류 발생", str(exc), 0, started_at=t_st, step=1, trade="오류")
                return self._send_json({"error": f"ZIP 처리 오류: {exc}"}, 500)
            finally:
                try:
                    if os.path.exists(tmp_zip):
                        os.remove(tmp_zip)
                    if not succeeded and os.path.isdir(sess_dir):
                        shutil.rmtree(sess_dir, ignore_errors=True)
                except Exception:
                    pass

        try:
            raw_body = self.rfile.read(length) if length > 0 else b""
            body = json.loads(raw_body.decode("utf-8")) if raw_body else {}
            if not isinstance(body, dict):
                return self._send_json({"error": "JSON 요청 본문은 객체({}) 형식이어야 합니다."}, 400)
        except Exception as exc:
            return self._send_json({"error": f"요청 JSON 형식 오류: {exc}"}, 400)

        if parsed.path == "/api/pick_folder":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            try:
                picked = _pick_folder_native()
                return self._send_json({"path": picked or ""})
            except Exception as exc:
                return self._send_json({"error": str(exc), "path": ""}, 500)

        elif parsed.path == "/api/pick_zip":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            try:
                picked = _pick_zip_native()
                return self._send_json({"path": picked or ""})
            except Exception as exc:
                return self._send_json({"error": str(exc), "path": ""}, 500)

        elif parsed.path == "/api/pick_excel_files":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            try:
                title = str(body.get("title") or "엑셀 파일 선택")
                picked = _pick_excel_files_native(title)
                return self._send_json({"paths": picked})
            except Exception as exc:
                return self._send_json({"error": str(exc), "paths": []}, 500)

        elif parsed.path == "/api/boq_classify":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            folder = str(body.get("folder") or "").strip()
            if not folder or not os.path.isdir(folder):
                return self._send_json({"error": f"폴더를 찾을 수 없습니다: {folder}"}, 400)
            try:
                cls = classify_boq_and_qto_files(folder)
                return self._send_json({
                    "ok": True,
                    "boq_files": cls["boq_files"],
                    "qto_files": cls["qto_files"],
                })
            except Exception as exc:
                return self._send_json({"error": str(exc)}, 500)

        elif parsed.path == "/api/run_boq":
            if not self._is_local_client():
                return self._send_json({"error": "내역서↔수량산출서 검토는 호스트 PC에서 실행해 주세요."}, 403)
            boq_paths = body.get("boq_paths") if isinstance(body.get("boq_paths"), list) else []
            qto_paths = body.get("qto_paths") if isinstance(body.get("qto_paths"), list) else []
            auto_dir = str(body.get("auto_dir") or "").strip()
            if not boq_paths and not auto_dir:
                return self._send_json({"error": "내역서 파일/폴더 또는 통합 폴더를 먼저 선택해 주세요."}, 400)
            pa_only = bool(body.get("print_area_only", True))
            cfg = ScopeConfig(
                restrict_to_print_area=pa_only,
                exclude_hidden_sheets=pa_only,
                exclude_hidden_rows=pa_only,
                exclude_hidden_cols=pa_only,
            )
            sid = self._sid()
            self._clear_session_report()
            clear_preview_cache()
            t_st = time.time()
            _set_progress(sid, True, "1/4 단계 · 내역서↔수량 검토 시작 중", auto_dir or "선택 파일 확인 중", 2, started_at=t_st, step=1, trade="내역↔수량")
            try:
                rep = run_boq_qto_review(
                    boq_paths=[str(p) for p in boq_paths if str(p).strip()],
                    qto_paths=[str(p) for p in qto_paths if str(p).strip()],
                    auto_dir=auto_dir,
                    cfg=cfg,
                    cache_root=CACHE_ROOT,
                    status_cb=lambda stg, det, pct, step=1, trade="": _set_progress(
                        sid, True, stg, det, pct, started_at=t_st, step=step, trade=trade
                    ),
                )
                self._set_report(rep)
                _set_progress(sid, False, "내역서↔수량 검토 완료!", f"총 {len(rep.issues)}건 검출", 100, started_at=t_st, step=4, trade="완료")
                return self._send_json(rep.to_dict())
            except Exception as exc:
                _set_progress(sid, False, "오류 발생", str(exc), 0, started_at=t_st, step=1, trade="오류")
                return self._send_json({"error": str(exc)}, 400)

        elif parsed.path == "/api/run_zip_local":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            zpath = str(body.get("zip_path") or "").strip()
            if not zpath or not os.path.isfile(zpath):
                return self._send_json({"error": f"ZIP 파일을 찾을 수 없습니다: {zpath}"}, 400)
            pa_only = bool(body.get("print_area_only", True))
            packs = body.get("rule_packs") or ["common_ks", "pack_power_tunnel", "pack_bridge"]
            include_cad = bool(body.get("include_cad", True))
            sid = self._sid()
            self._clear_session_report()
            clear_preview_cache()
            t_st = time.time()
            raw_fn = os.path.basename(zpath)
            _set_progress(sid, True, "1/4 단계 · ZIP 압축 해제 중", raw_fn, 3, started_at=t_st, step=1, trade="압축 해제")
            sess_dir = os.path.join(UPLOAD_ROOT, f"u_{uuid.uuid4().hex[:8]}")
            succeeded = False
            try:
                proj_dir = _safe_extract_zip_file(
                    zpath,
                    sess_dir,
                    progress_cb=lambda idx, tot, fn: _set_progress(
                        sid, True, f"1/4 단계 · ZIP 압축 해제 중 ({idx}/{tot})", fn,
                        3 + int(6 * idx / max(tot, 1)), started_at=t_st, step=1, trade="압축 해제",
                    ),
                )
                cfg = ScopeConfig(
                    restrict_to_print_area=pa_only,
                    exclude_hidden_sheets=pa_only,
                    exclude_hidden_rows=pa_only,
                    exclude_hidden_cols=pa_only,
                )
                rep = run_project_review(
                    project_dir=proj_dir,
                    rule_packs=packs,
                    include_cad=include_cad,
                    cfg=cfg,
                    status_cb=lambda stg, det, pct, step=1, trade="": _set_progress(
                        sid, True, stg, det, pct, started_at=t_st, step=step, trade=trade
                    ),
                )
                rep.project_name = os.path.splitext(raw_fn)[0]
                apply_ignore_patterns_to_report(rep, CACHE_ROOT)
                if rep.stats.get("run_id"):
                    update_report_sqlite(rep.stats["run_id"], rep, HISTORY_DB)
                self._set_report(rep)
                succeeded = True
                _set_progress(sid, False, "검토 완료!", f"총 {len(rep.issues)}건 검출", 100, started_at=t_st, step=4, trade="완료")
                return self._send_json(rep.to_dict())
            except Exception as exc:
                _set_progress(sid, False, "오류 발생", str(exc), 0, started_at=t_st, step=1, trade="오류")
                return self._send_json({"error": f"ZIP 처리 오류: {exc}"}, 500)
            finally:
                if not succeeded and os.path.isdir(sess_dir):
                    shutil.rmtree(sess_dir, ignore_errors=True)

        elif parsed.path == "/api/run":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 폴더 검토는 호스트 PC에서만 실행할 수 있습니다. (팀원은 ZIP 검토를 이용해 주세요.)"}, 403)
            pdir = body.get("project_dir", "")
            if not pdir or not os.path.isdir(pdir):
                return self._send_json({"error": f"폴더를 찾을 수 없습니다: {pdir}"}, 400)
            pa_only = bool(body.get("print_area_only", True))
            cfg = ScopeConfig(
                restrict_to_print_area=pa_only,
                exclude_hidden_sheets=pa_only,
                exclude_hidden_rows=pa_only,
                exclude_hidden_cols=pa_only,
            )
            sid = self._sid()
            self._clear_session_report()
            clear_preview_cache()
            t_st = time.time()
            _set_progress(sid, True, "1/4 단계 · 검토 시작 중", os.path.basename(pdir.rstrip("\\/")), 2, started_at=t_st, step=1, trade="준비 중")
            try:
                rep = run_project_review(
                    project_dir=pdir,
                    rule_packs=body.get("rule_packs") or ["common_ks", "pack_power_tunnel", "pack_bridge"],
                    include_cad=bool(body.get("include_cad", True)),
                    cfg=cfg,
                    status_cb=lambda stg, det, pct, step=1, trade="": _set_progress(
                        sid, True, stg, det, pct, started_at=t_st, step=step, trade=trade
                    ),
                )
                self._set_report(rep)
                _set_progress(sid, False, "검토 완료!", f"총 {len(rep.issues)}건 검출", 100, started_at=t_st, step=4, trade="완료")
                self._send_json(rep.to_dict())
            except Exception as exc:
                _set_progress(sid, False, "오류 발생", str(exc), 0, started_at=t_st, step=1, trade="오류")
                self._send_json({"error": str(exc)}, 500)

        elif parsed.path == "/api/update_issue":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            iid = body.get("issue_id")
            updated_issue = None
            now_str = time.strftime("%m-%d %H:%M")
            with _LOCK:
                for it in rep.issues:
                    if it.issue_id == iid:
                        if "accepted" in body:
                            it.accepted = bool(body["accepted"])
                        if "status" in body:
                            it.status = str(body["status"])
                        if "assignee" in body:
                            it.assignee = str(body["assignee"])
                        if "comment" in body:
                            it.comment = str(body["comment"])
                        if "instruction" in body:
                            it.instruction = str(body["instruction"])
                        if "updated_by" in body and body["updated_by"]:
                            it.updated_by = str(body["updated_by"])
                        it.updated_at = now_str
                        updated_issue = it.to_dict()
                        break
                rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                if rid:
                    update_report_sqlite(int(rid), rep, HISTORY_DB)
            self._send_json({"ok": True, "issue": updated_issue})

        elif parsed.path == "/api/bulk_update_issues":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            id_set = set(body.get("issue_ids") or [])
            if not id_set:
                return self._send_json({"error": "변경할 항목이 없습니다."}, 400)
            now_str = time.strftime("%m-%d %H:%M")
            updated_list = []
            with _LOCK:
                for it in rep.issues:
                    if it.issue_id not in id_set:
                        continue
                    if "accepted" in body:
                        it.accepted = bool(body["accepted"])
                    if "status" in body and body["status"]:
                        it.status = str(body["status"])
                        if "accepted" not in body:
                            it.accepted = it.status != "제외"
                    if "assignee" in body:
                        it.assignee = str(body["assignee"] or "").strip()
                    if "comment" in body and str(body["comment"] or "").strip():
                        c_txt = str(body["comment"]).strip()
                        if body.get("append_comment", True) and it.comment and c_txt not in it.comment:
                            it.comment = f"{it.comment}\n{c_txt}"
                        else:
                            it.comment = c_txt
                    if body.get("updated_by"):
                        it.updated_by = str(body["updated_by"])
                    it.updated_at = now_str
                    updated_list.append(it.to_dict())
                rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                if rid:
                    update_report_sqlite(int(rid), rep, HISTORY_DB)
            self._send_json({"ok": True, "updated_count": len(updated_list), "issues": updated_list})

        elif parsed.path == "/api/diff_report":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "먼저 현재(수정본) 검토를 실행하거나 불러오세요."}, 400)
            base_dict = None
            base_rid = body.get("baseline_run_id")
            if base_rid is not None and str(base_rid).isdigit():
                base_dict = load_report_sqlite(int(base_rid), HISTORY_DB)
                if not base_dict:
                    return self._send_json({"error": "선택한 이전 검토 이력을 찾을 수 없습니다."}, 404)
            elif isinstance(body.get("baseline_report"), dict):
                base_dict = body["baseline_report"]
            else:
                return self._send_json({"error": "비교 기준(이전 이력 또는 .qto.json 파일)을 선택하세요."}, 400)

            inherit = bool(body.get("inherit_decisions", True))
            with _LOCK:
                diff_summary = compare_reports(rep, base_dict, inherit_decisions=inherit)
                rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                if rid:
                    update_report_sqlite(int(rid), rep, HISTORY_DB)
            self._send_json({"ok": True, "diff": diff_summary, "report": rep.to_dict()})

        elif parsed.path == "/api/clear_diff":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            with _LOCK:
                clear_diff_from_report(rep)
                rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                if rid:
                    update_report_sqlite(int(rid), rep, HISTORY_DB)
            self._send_json({"ok": True, "report": rep.to_dict()})

        elif parsed.path == "/api/add_ignore_pattern":
            rep = self._get_report()
            issue_dict = body.get("issue") if isinstance(body.get("issue"), dict) else None
            iid = body.get("issue_id")
            if not issue_dict and rep and iid:
                found = next((x for x in rep.issues if x.issue_id == iid), None)
                if found:
                    issue_dict = found.to_dict()
            if not issue_dict:
                return self._send_json({"error": "예외 등록할 이슈 정보를 찾을 수 없습니다."}, 400)
            scope = "global" if body.get("scope") == "global" else "project"
            reason = str(body.get("reason") or "사용자 반복 예외 등록").strip()
            created_by = str(body.get("created_by") or "").strip()
            proj_name = rep.project_name if rep else str(body.get("project_name") or "")

            with _LOCK:
                rule = add_ignore_pattern(
                    CACHE_ROOT,
                    issue_dict,
                    project_name=proj_name,
                    scope=scope,
                    reason=reason,
                    created_by=created_by,
                )
                affected = 0
                now_str = time.strftime("%m-%d %H:%M")
                if rep:
                    for it in rep.issues:
                        if match_ignore_pattern(it, rule, rep.project_name):
                            it.status = "제외"
                            it.accepted = False
                            if not isinstance(it.meta, dict):
                                it.meta = {}
                            it.meta["auto_ignored"] = True
                            it.meta["ignore_pattern_id"] = rule["id"]
                            tag = f"[예외등록] {reason}"
                            if tag not in (it.comment or ""):
                                it.comment = f"{it.comment}\n{tag}".strip() if it.comment else tag
                            if created_by:
                                it.updated_by = created_by
                            it.updated_at = now_str
                            affected += 1
                    rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                    if rid:
                        update_report_sqlite(int(rid), rep, HISTORY_DB)
            self._send_json({
                "ok": True,
                "pattern": rule,
                "affected_count": affected,
                "report": rep.to_dict() if rep else None,
            })

        elif parsed.path == "/api/delete_ignore_pattern":
            pid = str(body.get("pattern_id") or "").strip()
            if not pid:
                return self._send_json({"error": "삭제할 패턴 ID가 필요합니다."}, 400)
            ok = delete_ignore_pattern(CACHE_ROOT, pid)
            self._send_json({"ok": ok, "patterns": load_ignore_patterns(CACHE_ROOT)})

        elif parsed.path == "/api/merge_qto_json":
            rep = self._get_report()
            if not rep:
                if not self._is_local_client():
                    return self._send_json({"error": "새 검토 파일 불러오기는 호스트 PC에서만 가능합니다."}, 403)
                try:
                    loaded = _report_from_dict(body)
                    # Always assign a fresh local SQLite run_id so foreign .qto.json never overwrites local runs!
                    loaded.stats.pop("run_id", None)
                    from .runner import _save_report_sqlite
                    _save_report_sqlite(loaded, HISTORY_DB)
                    self._set_report(loaded)
                    return self._send_json({"ok": True, "report": loaded.to_dict(), "message": f"검수 파일({loaded.project_name})을 불러왔습니다."})
                except Exception as exc:
                    return self._send_json({"error": f"검토 파일 형식 오류: {exc}"}, 400)
            try:
                with _LOCK:
                    upd_cnt, cmt_cnt = merge_review_decisions(rep, body)
                    rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                    if rid:
                        update_report_sqlite(int(rid), rep, HISTORY_DB)
                self._send_json({
                    "ok": True,
                    "report": rep.to_dict(),
                    "message": f"팀원 검수 내용 병합 완료! (상태·지시문 {upd_cnt}건 반영, 팀 메모 {cmt_cnt}건 병합)",
                })
            except Exception as exc:
                self._send_json({"error": f"병합 처리 오류: {exc}"}, 400)

        elif parsed.path == "/api/load_qto_json":
            if not self._is_local_client():
                return self._send_json({"error": "저장된 검토 파일 불러오기는 호스트 PC에서만 가능합니다."}, 403)
            try:
                loaded = _report_from_dict(body)
                # Always allocate a fresh local run_id to avoid overwriting unrelated local SQLite history runs
                loaded.stats.pop("run_id", None)
                from .runner import _save_report_sqlite
                _save_report_sqlite(loaded, HISTORY_DB)
                self._set_report(loaded)
                return self._send_json({
                    "ok": True,
                    "report": loaded.to_dict(),
                    "message": f"저장된 검토 파일({loaded.project_name}, 이슈 {len(loaded.issues)}건)을 불러왔습니다.",
                })
            except Exception as exc:
                return self._send_json({"error": f"검토 파일 형식 오류: {exc}"}, 400)

        elif parsed.path == "/api/save_review_file":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            with _LOCK:
                rid = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                if rid:
                    update_report_sqlite(int(rid), rep, HISTORY_DB)
                snap_dict = rep.to_dict()
                safe_name = _safe_file_stem(rep.project_name)
            date_tag = time.strftime("%Y%m%d")
            default_fn = f"{safe_name}_검토저장_{date_tag}.qto.json"
            try:
                picked = _pick_save_qto_native(default_fn)
                if not picked:
                    return self._send_json({"ok": True, "cancelled": True})
                if not picked.lower().endswith(".json"):
                    picked += ".qto.json"
                os.makedirs(os.path.dirname(os.path.abspath(picked)), exist_ok=True)
                with open(picked, "w", encoding="utf-8") as fp:
                    json.dump(snap_dict, fp, ensure_ascii=False, indent=2)
                return self._send_json({"ok": True, "cancelled": False, "path": picked})
            except Exception as exc:
                return self._send_json({"error": f"파일 저장 오류: {exc}"}, 500)

        elif parsed.path == "/api/session_clear":
            self._clear_session_report()
            clear_preview_cache()
            return self._send_json({"ok": True})

        elif parsed.path == "/api/history_delete":
            if not self._is_local_client():
                return self._send_json({"error": "이력 삭제는 호스트 PC에서만 가능합니다."}, 403)
            rid = body.get("run_id")
            if not isinstance(rid, int) or rid <= 0:
                return self._send_json({"error": "유효하지 않은 이력 ID입니다."}, 400)
            conn = None
            try:
                if os.path.exists(HISTORY_DB):
                    conn = sqlite3.connect(HISTORY_DB)
                    conn.execute("DELETE FROM runs WHERE id = ?", (rid,))
                    conn.commit()
                with _LOCK:
                    _SHARED_RUNS.pop(rid, None)
                    for rec in _SESSIONS.values():
                        if rec.get("run_id") == rid:
                            rec["run_id"] = None
                        srep = rec.get("report")
                        if srep and isinstance(srep.stats, dict) and srep.stats.get("run_id") == rid:
                            srep.stats.pop("run_id", None)
                return self._send_json({"ok": True})
            except Exception as exc:
                return self._send_json({"error": str(exc)}, 500)
            finally:
                if conn is not None:
                    conn.close()

        elif parsed.path == "/api/history_clear_all":
            if not self._is_local_client():
                return self._send_json({"error": "이력 전체 삭제는 호스트 PC에서만 가능합니다."}, 403)
            req_mode = str(body.get("mode") or "").strip()
            conn = None
            deleted_cnt = 0
            try:
                if os.path.exists(HISTORY_DB):
                    conn = sqlite3.connect(HISTORY_DB)
                    _ensure_runs_table(conn)
                    if req_mode in ("qto_cad", "boq_qto"):
                        cur = conn.execute("DELETE FROM runs WHERE COALESCE(review_mode, 'qto_cad') = ?", (req_mode,))
                    else:
                        cur = conn.execute("DELETE FROM runs")
                    deleted_cnt = cur.rowcount if cur.rowcount is not None and cur.rowcount >= 0 else 0
                    conn.commit()
                with _LOCK:
                    if req_mode in ("qto_cad", "boq_qto"):
                        for rid_k in list(_SHARED_RUNS.keys()):
                            if getattr(_SHARED_RUNS[rid_k], "review_mode", "qto_cad") == req_mode:
                                _SHARED_RUNS.pop(rid_k, None)
                        for rec in _SESSIONS.values():
                            srep = rec.get("report")
                            if srep and getattr(srep, "review_mode", "qto_cad") == req_mode:
                                rec["run_id"] = None
                                if isinstance(srep.stats, dict):
                                    srep.stats.pop("run_id", None)
                    else:
                        _SHARED_RUNS.clear()
                        for rec in _SESSIONS.values():
                            rec["run_id"] = None
                            srep = rec.get("report")
                            if srep and isinstance(srep.stats, dict):
                                srep.stats.pop("run_id", None)
                clear_preview_cache()
                return self._send_json({"ok": True, "deleted": deleted_cnt})
            except Exception as exc:
                return self._send_json({"error": str(exc)}, 500)
            finally:
                if conn is not None:
                    conn.close()

        elif parsed.path == "/api/export_qto_json":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            try:
                with _LOCK:
                    safe_name = _safe_file_stem(rep.project_name)
                    snap = rep.to_dict()
                os.makedirs(OUTPUT_ROOT, exist_ok=True)
                out_path = os.path.join(OUTPUT_ROOT, f"{safe_name}_검수협업.qto.json")
                with open(out_path, "w", encoding="utf-8") as fp:
                    json.dump(snap, fp, ensure_ascii=False, indent=2)
                dl_url = _register_download(out_path, os.path.basename(out_path))
                self._send_json({"ok": True, "path": out_path, "download_url": dl_url})
            except Exception as exc:
                self._send_json({"error": f"검토 파일 생성 오류: {exc}"}, 500)

        elif parsed.path == "/api/export_html":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            scope = str(body.get("scope") or "").strip()
            if scope in ("requested_only", "open_only", "diff_active") and not filter_issues_by_scope(rep.issues, scope):
                return self._send_json({"error": "선택한 출력 범위에 해당하는 항목이 0건입니다. 먼저 항목 상태를 지정하거나 출력 범위를 변경해 주세요."}, 400)
            try:
                safe_name = _safe_file_stem(rep.project_name)
                suffix = f"_{scope}" if scope and scope != "accepted" else ""
                out_path = os.path.join(OUTPUT_ROOT, f"공유리포트_{safe_name}{suffix}.html")
                with _LOCK:
                    export_standalone_html_report(rep, out_path, only_accepted=False, scope=scope)
                dl_url = _register_download(out_path, os.path.basename(out_path))
                self._send_json({"ok": True, "path": out_path, "download_url": dl_url})
            except Exception as exc:
                self._send_json({"error": f"공유 리포트 생성 오류: {exc}"}, 500)

        elif parsed.path == "/api/export_order":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            scope = str(body.get("scope") or "").strip()
            if scope in ("requested_only", "open_only", "diff_active") and not filter_issues_by_scope(rep.issues, scope):
                return self._send_json({"error": "선택한 출력 범위에 해당하는 항목이 0건입니다. 먼저 항목 상태를 지정하거나 출력 범위를 변경해 주세요."}, 400)
            try:
                safe_name = _safe_file_stem(rep.project_name)
                suffix = f"_{scope}" if scope and scope != "accepted" else ""
                out_path = os.path.join(OUTPUT_ROOT, f"수정지시서_{safe_name}{suffix}.xlsx")
                with _LOCK:
                    export_revision_order_excel(rep, out_path, only_accepted=True, scope=scope)
                dl_url = _register_download(out_path, os.path.basename(out_path))
                self._send_json({"ok": True, "path": out_path, "download_url": dl_url})
            except Exception as exc:
                self._send_json({"error": f"수정지시서 생성 오류: {exc}"}, 500)

        elif parsed.path == "/api/export_annotated":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            if not _check_excel_com_available():
                return self._send_json(
                    {"error": "이 PC에 Microsoft Excel(pywin32)이 설치되어 있지 않아 원본보존 검토표시본을 생성할 수 없습니다."},
                    400,
                )
            try:
                scope = str(body.get("scope") or "").strip()
                safe_name = _safe_file_stem(rep.project_name)
                suffix = f"_{scope}" if scope and scope != "accepted" else ""
                out_dir = os.path.join(OUTPUT_ROOT, f"검토표시본_{safe_name}{suffix}")
                with _COM_LOCK:
                    if os.path.isdir(out_dir):
                        shutil.rmtree(out_dir, ignore_errors=True)
                    files = export_annotated_excels_com(rep, out_dir, only_accepted=True, scope=scope)
                dl_url = ""
                if files:
                    zip_path = os.path.join(OUTPUT_ROOT, f"검토표시본_{safe_name}{suffix}.zip")
                    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
                        for fp in files:
                            zf.write(fp, arcname=os.path.basename(fp))
                    dl_url = _register_download(zip_path, os.path.basename(zip_path))
                self._send_json({"ok": True, "files": files, "out_dir": out_dir, "download_url": dl_url})
            except Exception as exc:
                self._send_json({"error": f"검토표시본 생성 오류: {exc}"}, 500)

        elif parsed.path == "/api/ai_polish":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            iid = body.get("issue_id")
            it = next((x for x in rep.issues if x.issue_id == iid), None)
            if not it:
                return self._send_json({"error": "이슈를 찾을 수 없습니다."}, 404)
            try:
                polished = AIClient().polish_revision_instruction(it.to_dict())
                self._send_json({"ok": True, "text": polished})
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)

        elif parsed.path == "/api/qty_meta":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            with _LOCK:
                if not isinstance(rep.quantity_analysis, dict):
                    rep.quantity_analysis = {}
                if "user_length_m" in body:
                    raw_ul = body.get("user_length_m")
                    if raw_ul in (None, ""):
                        rep.quantity_analysis["user_length_m"] = None
                    else:
                        try:
                            ul_f = float(raw_ul)
                            rep.quantity_analysis["user_length_m"] = ul_f if ul_f > 0 else None
                        except Exception:
                            return self._send_json({"error": "프로젝트 연장은 0보다 큰 숫자여야 합니다."}, 400)
                if "scale_note" in body:
                    rep.quantity_analysis["scale_note"] = str(body.get("scale_note") or "")
                run_id = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                if run_id:
                    update_report_sqlite(run_id, rep, HISTORY_DB)
            self._send_json({"ok": True})

        elif parsed.path == "/api/ai_deep_review":
            rep = self._get_report()
            if not rep:
                return self._send_json({"error": "활성 검토 결과가 없습니다."}, 400)
            with _LOCK:
                qa = dict(rep.quantity_analysis) if isinstance(rep.quantity_analysis, dict) else {}
                raw_ul = body.get("user_length_m")
                user_len = None
                if raw_ul not in (None, ""):
                    try:
                        ul_f = float(raw_ul)
                        user_len = ul_f if ul_f > 0 else None
                    except Exception:
                        user_len = None
                scale_note = str(body.get("scale_note") or qa.get("scale_note") or "")
                cat_counts: Dict[str, int] = {}
                sev_counts: Dict[str, int] = {}
                sample_top = []
                for x in rep.issues:
                    cat_counts[x.category] = cat_counts.get(x.category, 0) + 1
                    sev_counts[x.severity] = sev_counts.get(x.severity, 0) + 1
                    if x.severity == "확정오류" and len(sample_top) < 8:
                        sample_top.append(f"[{x.category}] {x.file_name} {x.sheet_or_drawing}!{x.location}: {x.detail[:90]}")
                issue_summary = {
                    "총이슈수": len(rep.issues),
                    "등급별": sev_counts,
                    "유형별": cat_counts,
                    "주요확정오류샘플": sample_top,
                }
                proj_name_snap = rep.project_name
            try:
                client = AIClient()
                text = client.deep_engineering_review(
                    project_name=proj_name_snap,
                    quantity_analysis=qa,
                    issue_summary=issue_summary,
                    user_length_m=user_len,
                    scale_note=scale_note,
                )
                model_disp = client.last_used_model
                if client.fallback_from and client.last_used_model and client.fallback_from != client.last_used_model:
                    model_disp = f"{client.last_used_model} ({client.fallback_from} 혼잡/불가 → 자동전환)"
                with _LOCK:
                    if not isinstance(rep.quantity_analysis, dict):
                        rep.quantity_analysis = {}
                    rep.quantity_analysis["ai_deep_review"] = text
                    if model_disp:
                        rep.quantity_analysis["ai_deep_model"] = model_disp
                    if user_len:
                        rep.quantity_analysis["user_length_m"] = user_len
                    if scale_note:
                        rep.quantity_analysis["scale_note"] = scale_note
                    run_id = rep.stats.get("run_id") if isinstance(rep.stats, dict) else None
                    if run_id:
                        update_report_sqlite(run_id, rep, HISTORY_DB)
                self._send_json({"ok": True, "text": text, "model": model_disp})
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)

        elif parsed.path == "/api/ai_settings":
            if not self._is_local_client():
                return self._send_json({"error": "AI 설정 변경은 호스트 PC에서만 가능합니다."}, 403)
            try:
                self._send_json(mask_ai_settings(save_ai_settings(body)))
            except Exception as exc:
                self._send_json({"error": f"AI 설정 저장 오류: {exc}"}, 400)

        elif parsed.path == "/api/cache_clear":
            if not self._is_local_client():
                return self._send_json({"error": "캐시 정리는 호스트 PC에서만 가능합니다."}, 403)
            targets = body.get("targets")
            if not isinstance(targets, list) or not targets:
                targets = ["dxf", "xls", "uploads"]
            self._send_json(_clear_cache_targets([str(t) for t in targets]))

        elif parsed.path in ("/api/ai_models", "/api/ai_test"):
            if not self._is_local_client():
                return self._send_json({"error": "AI 연결 테스트는 호스트 PC에서만 가능합니다."}, 403)
            saved = load_ai_settings()
            cfg = dict(saved)
            req_base_url = str(body.get("base_url") or "").strip() if "base_url" in body else cfg.get("base_url", "")
            base_url_changed = ("base_url" in body) and (req_base_url != (saved.get("base_url") or "").strip())
            prov_changed = ("provider" in body) and (str(body.get("provider") or "").strip().lower() != (saved.get("provider") or "").strip().lower())
            for k in ("provider", "api_key", "model", "base_url"):
                if k in body:
                    val_s = "" if body[k] is None else str(body[k]).strip()
                    if k == "api_key" and val_s.startswith("****"):
                        # Never send saved API key to a different base_url or different provider!
                        if base_url_changed or prov_changed:
                            cfg["api_key"] = ""
                        continue
                    cfg[k] = val_s
            try:
                if parsed.path == "/api/ai_models":
                    models = AIClient(cfg).list_available_models(timeout=12, force_refresh=True)
                    self._send_json({"ok": True, "models": models})
                else:
                    res = AIClient(cfg).test_connection(timeout=15)
                    self._send_json(res)
            except Exception as exc:
                self._send_json({"ok": False, "error": str(exc)}, 400)

        elif parsed.path == "/api/update_apply":
            if not self._is_local_client():
                return self._send_json({"error": "프로그램 업데이트는 호스트 PC에서만 실행할 수 있습니다."}, 403)
            try:
                res = apply_release_zip_update(
                    body.get("download_url"),
                    commit_sha=body.get("commit_sha", ""),
                )
                self._send_json(res)
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)

        elif parsed.path == "/api/collab_enable":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 활성화할 수 있습니다."}, 403)
            try:
                lan_port = _ensure_lan_server_running()
                self._send_json({"ok": True, "lan_ip": _get_local_lan_ip(), "port": lan_port})
            except Exception as exc:
                self._send_json({"error": str(exc)}, 500)

        elif parsed.path == "/api/open_external":
            if not self._is_local_client():
                return self._send_json({"error": "로컬 실행 환경에서만 사용할 수 있습니다."}, 403)
            if body.get("open_output_dir"):
                os.makedirs(OUTPUT_ROOT, exist_ok=True)
                try:
                    os.startfile(OUTPUT_ROOT)
                except Exception:
                    pass
                return self._send_json({"ok": True, "path": OUTPUT_ROOT})
            if body.get("open_issue_file"):
                rep = self._get_report()
                iid = str(body.get("open_issue_file") or "")
                side = str(body.get("side") or "").strip().lower()
                it = next((x for x in (rep.issues if rep else []) if x.issue_id == iid), None)
                if not rep or not it:
                    return self._send_json({"error": "대상 이슈를 찾을 수 없습니다."}, 404)
                if side == "qto" and isinstance(it.meta, dict) and it.meta.get("qto_file_path"):
                    orig = str(it.meta["qto_file_path"])
                else:
                    _, orig = _resolve_excel_paths_for_issue(rep, it)
                if not orig or not os.path.isfile(_win_long_path(orig)):
                    return self._send_json({"error": "원본 엑셀 파일 경로를 찾을 수 없습니다."}, 404)
                try:
                    os.startfile(orig)
                except Exception as exc:
                    return self._send_json({"error": f"파일 열기 실패: {exc}"}, 500)
                return self._send_json({"ok": True, "path": orig})
            url = str(body.get("url") or "").strip()
            if url.lower().startswith(("https://", "http://")):
                webbrowser.open(url)
                return self._send_json({"ok": True})
            return self._send_json({"error": "허용되지 않은 주소입니다."}, 400)

        elif parsed.path == "/api/save_pack":
            if not self._is_local_client():
                return self._send_json({"error": "맞춤 규칙 편집은 호스트 PC에서만 가능합니다."}, 403)
            try:
                save_custom_rule_pack(body.get("pack_id", ""), body)
                self._send_json({"ok": True, "packs": list_available_rule_packs()})
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)

        elif parsed.path == "/api/delete_pack":
            if not self._is_local_client():
                return self._send_json({"error": "맞춤 규칙 삭제는 호스트 PC에서만 가능합니다."}, 403)
            try:
                delete_custom_rule_pack(body.get("pack_id", ""))
                self._send_json({"ok": True, "packs": list_available_rule_packs()})
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)

        else:
            self._send_json({"error": "Not found"}, 404)


def _open_app_mode_fallback(url: str) -> bool:
    """Open URL in Edge/Chrome standalone --app window (no tabs or address bar) if pywebview is absent."""
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for exe in candidates:
        if os.path.exists(exe):
            try:
                subprocess.Popen([exe, f"--app={url}", "--window-size=1420,880"])
                return True
            except Exception:
                pass
    webbrowser.open(url)
    return False


def launch_workbench(host: str = "127.0.0.1", port: int = 8765, open_browser: bool = True, desktop_window: bool = False):
    """
    Launch QTO Reviewer in either:
      - Native Desktop App Window mode (desktop_window=True -> pywebview WebView2 window, zero Chrome UI!)
      - Shared LAN Server mode (host='0.0.0.0' -> browser access for teammates on internal network!)
    """
    # Ensure startup-once update check started in background (0ms window-open delay)
    try:
        start_startup_update_check_async(timeout=4)
    except Exception:
        pass

    try:
        server = ThreadingHTTPServer((host, port), WorkbenchHandler)
    except OSError:
        if host == "127.0.0.1" and port != 0:
            server = ThreadingHTTPServer((host, 0), WorkbenchHandler)
        else:
            raise
    actual_port = server.server_address[1]
    local_url = f"http://127.0.0.1:{actual_port}"

    if desktop_window:
        srv_thread = threading.Thread(target=server.serve_forever, daemon=True)
        srv_thread.start()
        try:
            global _ACTIVE_WEBVIEW_WINDOW
            import webview

            _ACTIVE_WEBVIEW_WINDOW = webview.create_window(
                f"수량산출서 자동검토 프로그램 v{get_current_version()} (QTO Reviewer)",
                local_url,
                width=1420,
                height=880,
                min_size=(1060, 680),
            )
            webview.start()
            _ACTIVE_WEBVIEW_WINDOW = None
            _stop_lan_server()
            server.shutdown()
            server.server_close()
            return
        except Exception as exc:
            print(f"[안내] 네이티브 창 실행 폴백 ({type(exc).__name__}): 앱 모드로 실행합니다.")
            _open_app_mode_fallback(local_url)
            try:
                while srv_thread.is_alive():
                    srv_thread.join(timeout=0.5)
            except KeyboardInterrupt:
                pass
            finally:
                _stop_lan_server()
                server.shutdown()
                server.server_close()
            return

    print("=" * 68)
    print(f"  수량산출서 자동검토 워크벤치 v{get_current_version()} (QTO Reviewer)")
    print(f"  - 내 PC 접속 주소 : {local_url}")
    if host == "0.0.0.0":
        lan_ip = _get_local_lan_ip()
        print(f"  - 팀원 공용 주소  : http://{lan_ip}:{actual_port}  (사내망 협업 주소)")
    print("  - 종료하려면 이 창에서 Ctrl+C 를 누르세요.")
    print("=" * 68)
    if open_browser:
        threading.Timer(0.8, lambda: _open_app_mode_fallback(local_url) if host == "127.0.0.1" else webbrowser.open(local_url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n워크벤치를 종료합니다.")
    finally:
        _stop_lan_server()
        server.shutdown()
        server.server_close()
