import json
import os
import sqlite3
import time
from typing import Any, Callable, Dict, List, Optional

from .cad_engine import CADAuditor, batch_convert_dwgs_to_dxf
from .cross_auditor import CrossAuditor
from .excel_auditor import ExcelAuditor
from .excel_loader import (
    convert_xls_to_xlsx_cache,
    discover_project_files,
    load_workbooks_pair,
)
from .exporter import export_annotated_excels_com, export_revision_order_excel
from .models import ReviewReport, ScopeConfig


def _ensure_runs_table(conn: sqlite3.Connection) -> None:
    conn.execute(
        """CREATE TABLE IF NOT EXISTS runs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at REAL,
            project_dir TEXT,
            project_name TEXT,
            rule_packs TEXT,
            issue_count INTEGER,
            report_json TEXT
        )"""
    )


def _save_report_sqlite(report: ReviewReport, db_path: str) -> int:
    os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
    conn = sqlite3.connect(db_path)
    try:
        _ensure_runs_table(conn)
        cur = conn.execute(
            "INSERT INTO runs (created_at, project_dir, project_name, rule_packs, issue_count, report_json) VALUES (?, ?, ?, ?, ?, ?)",
            (
                time.time(),
                report.project_dir,
                report.project_name,
                json.dumps(report.rule_packs, ensure_ascii=False),
                len(report.issues),
                json.dumps(report.to_dict(), ensure_ascii=False),
            ),
        )
        run_id = int(cur.lastrowid or 0)
        conn.commit()
        return run_id
    finally:
        conn.close()


def update_report_sqlite(run_id: int, report: ReviewReport, db_path: str) -> bool:
    """Persist real-time collaborative edits (status, assignee, comment, instruction) to SQLite."""
    if not run_id or not os.path.exists(db_path):
        return False
    conn = sqlite3.connect(db_path)
    try:
        _ensure_runs_table(conn)
        conn.execute(
            "UPDATE runs SET issue_count = ?, report_json = ? WHERE id = ?",
            (len(report.issues), json.dumps(report.to_dict(), ensure_ascii=False), int(run_id)),
        )
        conn.commit()
        return True
    finally:
        conn.close()


def load_report_sqlite(run_id: int, db_path: str) -> Optional[Dict[str, Any]]:
    if not run_id or not os.path.exists(db_path):
        return None
    conn = sqlite3.connect(db_path)
    try:
        row = conn.execute("SELECT report_json FROM runs WHERE id = ?", (int(run_id),)).fetchone()
        return json.loads(row[0]) if row else None
    finally:
        conn.close()


def run_project_review(
    project_dir: str,
    rule_packs: Optional[List[str]] = None,
    include_cad: bool = True,
    max_cad_files: Optional[int] = None,
    cfg: Optional[ScopeConfig] = None,
    cache_root: Optional[str] = None,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> ReviewReport:
    """
    End-to-end universal QTO review pipeline for ANY civil/structural project folder.
    Read-only on project_dir!
    """
    t0 = time.time()
    cfg = cfg or ScopeConfig()
    rule_packs = rule_packs or ["common_ks", "pack_power_tunnel", "pack_bridge"]
    project_dir = os.path.abspath(project_dir)
    project_name = os.path.basename(project_dir.rstrip("\\/"))
    cache_root = cache_root or os.path.join(os.path.dirname(os.path.dirname(__file__)), ".qto_cache")
    xls_cache = os.path.join(cache_root, "xls_converted")
    dxf_cache = os.path.join(cache_root, "dxf_converted")

    def log(msg: str):
        if progress_cb:
            progress_cb(msg)

    log(f"[1/4] 프로젝트 스캔 중: {project_name}")
    excel_files, cad_files, skipped = discover_project_files(project_dir, cfg, dedupe_revisions=True)

    # Convert legacy .xls files via Excel COM (cached)
    xls_files = [f for f in excel_files if f.lower().endswith(".xls")]
    xls_map: Dict[str, str] = {}
    if xls_files:
        log(f"[1/4] 구버전 .xls 파일 {len(xls_files)}개 자동 변환 중...")
        xls_map = convert_xls_to_xlsx_cache(xls_files, xls_cache)

    # Load all Excel workbooks
    log(f"[2/4] 엑셀 수량산출서 {len(excel_files)}개 정밀 감사 중 (인쇄영역·표시범위 한정)...")
    wbs_f: Dict[str, Any] = {}
    wbs_v: Dict[str, Any] = {}
    path_map: Dict[str, str] = {}
    audited_excels: List[str] = []

    for idx_e, ef in enumerate(excel_files, 1):
        load_path = xls_map.get(ef, ef) if ef.lower().endswith(".xls") else ef
        if not load_path or not os.path.exists(load_path) or load_path.lower().endswith(".xls"):
            skipped.append((ef, ".xls 변환 실패"))
            continue
        try:
            if len(excel_files) >= 5:
                log(f"[2/4] 엑셀 로드 중 ({idx_e}/{len(excel_files)}): {os.path.basename(ef)}")
            wb_f, wb_v = load_workbooks_pair(load_path)
            wbs_f[ef] = wb_f
            wbs_v[ef] = wb_v
            path_map[ef] = ef
            audited_excels.append(ef)
        except Exception as exc:
            skipped.append((ef, f"읽기오류({type(exc).__name__})"))

    excel_auditor = ExcelAuditor(cfg)
    excel_issues, excel_stats, excel_meta = excel_auditor.audit_workbooks(wbs_f, wbs_v, path_map)

    for wb in wbs_f.values():
        wb.close()
    for wb in wbs_v.values():
        wb.close()

    # CAD batch conversion & auditing
    cad_issues = []
    cad_tables = []
    audited_cads: List[str] = []
    dxf_map: Dict[str, str] = {}
    if include_cad and cad_files:
        # Prioritize structural/rebar/general/detail drawings if max_cad_files is set
        target_cads = cad_files[:max_cad_files] if max_cad_files else cad_files
        log(f"[3/4] CAD 도면 {len(target_cads)}개 DXF 변환 및 KS 재료표 자동 검산 중...")
        dxf_map = batch_convert_dwgs_to_dxf(target_cads, dxf_cache)
        cad_auditor = CADAuditor()
        for orig_dwg, dxf_path in dxf_map.items():
            try:
                c_iss, c_tbls, _ = cad_auditor.audit_dxf_file(orig_dwg, dxf_path)
                cad_issues.extend(c_iss)
                cad_tables.extend(c_tbls)
                audited_cads.append(orig_dwg)
            except Exception as exc:
                skipped.append((orig_dwg, f"CAD파싱오류({type(exc).__name__})"))

    # Cross-file & CAD<->Excel & Rule-pack checks
    log("[4/4] 도면↔엑셀 교차 대조 및 기준 팩 검증 중...")
    cross_auditor = CrossAuditor(rule_packs)
    cross_issues = cross_auditor.audit(excel_meta, cad_tables)

    all_issues = excel_issues + cad_issues + cross_issues
    excel_stats["elapsed_sec"] = round(time.time() - t0, 2)
    excel_stats["dxf_map"] = {os.path.basename(k): v for k, v in dxf_map.items()}

    report = ReviewReport(
        project_dir=project_dir,
        project_name=project_name,
        rule_packs=rule_packs,
        audited_excel_files=audited_excels,
        audited_cad_files=audited_cads,
        skipped_files=[f"{os.path.basename(p)} ({r})" for p, r in skipped],
        stats=excel_stats,
        issues=all_issues,
        cad_material_tables=cad_tables,
    )

    db_path = os.path.join(cache_root, "review_history.db")
    run_id = _save_report_sqlite(report, db_path)
    report.stats["run_id"] = run_id
    update_report_sqlite(run_id, report, db_path)
    log(f"완료! ({excel_stats['elapsed_sec']}초, 이슈 {len(all_issues)}건 검출)")
    return report
