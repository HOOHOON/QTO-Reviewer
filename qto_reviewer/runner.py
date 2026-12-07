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
from .quantity_analyzer import QuantityAnalyzer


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


def _extract_trade_label(file_path: str, project_dir: str) -> str:
    """Derive a clean human-readable subfolder/공종 label from a file's path inside project_dir."""
    try:
        rel_dir = os.path.relpath(os.path.dirname(os.path.abspath(file_path)), os.path.abspath(project_dir))
        if rel_dir and rel_dir != "." and not rel_dir.startswith(".."):
            parts = [p for p in rel_dir.replace("\\", "/").split("/") if p]
            if parts:
                return " / ".join(parts[-2:])
    except Exception:
        pass
    return os.path.splitext(os.path.basename(file_path))[0][:24]


def run_project_review(
    project_dir: str,
    rule_packs: Optional[List[str]] = None,
    include_cad: bool = True,
    max_cad_files: Optional[int] = None,
    cfg: Optional[ScopeConfig] = None,
    cache_root: Optional[str] = None,
    progress_cb: Optional[Callable[[str], None]] = None,
    status_cb: Optional[Callable[..., None]] = None,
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

    def emit(stage: str, detail: str, pct: int, step: int = 1, trade: str = ""):
        if status_cb:
            try:
                status_cb(stage, detail, max(0, min(100, int(pct))), step=step, trade=trade)
            except TypeError:
                status_cb(stage, detail, max(0, min(100, int(pct))))

    emit("1/4 단계 · 프로젝트 파일 탐색 중", f"{project_name} 폴더 스캔 중...", 4, step=1, trade="파일 탐색")
    log(f"[1/4] 프로젝트 스캔 중: {project_name}")
    excel_files, cad_files, skipped = discover_project_files(project_dir, cfg, dedupe_revisions=True)
    cad_total_planned = len(cad_files) if include_cad else 0
    emit(
        "1/4 단계 · 파일 탐색 완료",
        f"엑셀 {len(excel_files)}개 · CAD 도면 {cad_total_planned}개 발견",
        10,
        step=1,
        trade=f"엑셀 {len(excel_files)} / 도면 {cad_total_planned}",
    )

    # Convert legacy .xls files via Excel COM (cached)
    xls_files = [f for f in excel_files if f.lower().endswith(".xls")]
    xls_map: Dict[str, str] = {}
    if xls_files:
        emit("1/4 단계 · 구버전 엑셀(.xls) 변환 중", f".xls 파일 {len(xls_files)}개 처리 중...", 13, step=1, trade="구버전 변환")
        log(f"[1/4] 구버전 .xls 파일 {len(xls_files)}개 자동 변환 중...")
        xls_map = convert_xls_to_xlsx_cache(xls_files, xls_cache)

    # Load all Excel workbooks
    log(f"[2/4] 엑셀 수량산출서 {len(excel_files)}개 정밀 감사 중 (인쇄영역·표시범위 한정)...")
    wbs_f: Dict[str, Any] = {}
    wbs_v: Dict[str, Any] = {}
    path_map: Dict[str, str] = {}
    audited_excels: List[str] = []

    n_excel = max(len(excel_files), 1)
    for idx_e, ef in enumerate(excel_files, 1):
        load_path = xls_map.get(ef, ef) if ef.lower().endswith(".xls") else ef
        if not load_path or not os.path.exists(load_path) or load_path.lower().endswith(".xls"):
            skipped.append((ef, ".xls 변환 실패"))
            continue
        try:
            bname = os.path.basename(ef)
            tlabel = _extract_trade_label(ef, project_dir)
            pct_e = 14 + int(16 * idx_e / n_excel)
            emit(f"2/4 단계 · 엑셀 수량산출서 읽는 중 ({idx_e}/{len(excel_files)})", bname, pct_e, step=2, trade=tlabel)
            if len(excel_files) >= 5:
                log(f"[2/4] 엑셀 로드 중 ({idx_e}/{len(excel_files)}): {bname}")
            wb_f, wb_v = load_workbooks_pair(load_path)
            wbs_f[ef] = wb_f
            wbs_v[ef] = wb_v
            path_map[ef] = ef
            audited_excels.append(ef)
        except Exception as exc:
            skipped.append((ef, f"읽기오류({type(exc).__name__})"))

    def _on_excel_audit(wb_idx: int, wb_tot: int, fpath: str, sname: str):
        pct_a = 30 + int(16 * wb_idx / max(wb_tot, 1))
        tlabel = _extract_trade_label(fpath, project_dir)
        bname = os.path.basename(fpath)
        det = f"{bname} — 시트: {sname}" if sname else bname
        emit(f"2/4 단계 · 엑셀 수식·규격 정밀 감사 중 ({wb_idx}/{wb_tot})", det, pct_a, step=2, trade=tlabel)

    emit("2/4 단계 · 엑셀 수식·규격 정밀 감사 시작", f"엑셀 {len(audited_excels)}개 파일 수식·집계 대조 중...", 30, step=2, trade="엑셀 감사")
    excel_auditor = ExcelAuditor(cfg)
    excel_issues, excel_stats, excel_meta = excel_auditor.audit_workbooks(
        wbs_f, wbs_v, path_map, progress_cb=_on_excel_audit
    )

    emit("2/4 단계 · 공종별 주요 물량·원단위 분석 중", f"콘크리트·철근·거푸집·토공 공종별 집계 및 이상치 진단...", 45, step=2, trade="물량 분석")
    qty_analyzer = QuantityAnalyzer(cfg)
    quantity_analysis, ratio_checks, qty_issues = qty_analyzer.analyze(
        wbs_f, wbs_v, path_map, project_dir
    )

    for wb in wbs_f.values():
        wb.close()
    for wb in wbs_v.values():
        wb.close()

    # CAD batch conversion & auditing
    cad_issues = []
    cad_tables = []
    cad_design_notes_raw = []
    audited_cads: List[str] = []
    dxf_map: Dict[str, str] = {}
    if include_cad and cad_files:
        target_cads = cad_files[:max_cad_files] if max_cad_files else cad_files
        n_cad = len(target_cads)
        cad_trade_hint = _extract_trade_label(target_cads[0], project_dir)
        emit("3/4 단계 · CAD 도면 백그라운드 변환 준비 중", f"도면 {n_cad}개 확인 중...", 47, step=3, trade=cad_trade_hint)
        log(f"[3/4] CAD 도면 {n_cad}개 DXF 변환 및 KS 재료표 자동 검산 중...")

        def _on_cad_conv(done_c: int, tot_c: int, detail_txt: str):
            pct_c = 47 + int(23 * done_c / max(tot_c, 1))
            emit(
                f"3/4 단계 · CAD 도면 백그라운드 변환 중 ({done_c}/{tot_c})",
                detail_txt,
                pct_c,
                step=3,
                trade=f"도면 변환 {done_c}/{tot_c}",
            )

        dxf_map = batch_convert_dwgs_to_dxf(target_cads, dxf_cache, progress_cb=_on_cad_conv)
        cad_auditor = CADAuditor()
        n_dxf = max(len(dxf_map), 1)
        for idx_c, (orig_dwg, dxf_path) in enumerate(dxf_map.items(), 1):
            try:
                pct_k = 70 + int(18 * idx_c / n_dxf)
                tlabel_c = _extract_trade_label(orig_dwg, project_dir)
                emit(
                    f"3/4 단계 · CAD 재료표 KS 단위중량 검산 중 ({idx_c}/{len(dxf_map)})",
                    os.path.basename(orig_dwg),
                    pct_k,
                    step=3,
                    trade=tlabel_c,
                )
                c_iss, c_tbls, c_meta = cad_auditor.audit_dxf_file(orig_dwg, dxf_path)
                cad_issues.extend(c_iss)
                cad_tables.extend(c_tbls)
                if isinstance(c_meta, dict) and c_meta.get("design_notes"):
                    cad_design_notes_raw.append(c_meta["design_notes"])
                audited_cads.append(orig_dwg)
            except Exception as exc:
                skipped.append((orig_dwg, f"CAD파싱오류({type(exc).__name__})"))
    else:
        emit("3/4 단계 · CAD 분석 생략", "엑셀 전용 검토 모드", 86, step=3, trade="CAD 생략")

    # Cross-file & CAD<->Excel & Rule-pack checks
    emit("4/4 단계 · 도면↔엑셀 교차 대조 및 기준 팩 검증 중", "공법 불일치·단위중량 이기오류·연계공종 확인 중...", 91, step=4, trade="교차 대조")
    log("[4/4] 도면↔엑셀 교차 대조 및 기준 팩 검증 중...")
    cross_auditor = CrossAuditor(rule_packs)
    cross_issues = cross_auditor.audit(excel_meta, cad_tables)

    # Record CAD total rebar & aggregated design notes (fck/SD/steel/NOTE) into quantity_analysis
    if isinstance(quantity_analysis, dict):
        if cad_tables and "totals" in quantity_analysis:
            cad_reb_sum = sum(
                float(t.cad_weight)
                for t in cad_tables
                if getattr(t, "material_type", "") == "REBAR" and getattr(t, "cad_weight", None)
            )
            quantity_analysis["totals"]["cad_rebar_total_ton"] = round(cad_reb_sum, 3)
        if cad_design_notes_raw:
            c_specs, r_grades, s_grades, sample_notes = [], [], [], []
            seen_c, seen_r, seen_s, seen_n = set(), set(), set(), set()
            for dn in cad_design_notes_raw:
                fn = dn.get("file", "")
                for x in dn.get("concrete_specs", []):
                    if x.upper() not in seen_c:
                        seen_c.add(x.upper())
                        c_specs.append(x)
                for x in dn.get("rebar_grades", []):
                    if x not in seen_r:
                        seen_r.add(x)
                        r_grades.append(x)
                for x in dn.get("steel_grades", []):
                    if x not in seen_s:
                        seen_s.add(x)
                        s_grades.append(x)
                for ntxt in dn.get("notes", []):
                    if ntxt not in seen_n and len(sample_notes) < 25:
                        seen_n.add(ntxt)
                        sample_notes.append({"file": fn, "note": ntxt})
            quantity_analysis["cad_notes"] = {
                "drawing_count": len(audited_cads),
                "concrete_specs": c_specs[:12],
                "rebar_grades": r_grades[:8],
                "steel_grades": s_grades[:12],
                "sample_notes": sample_notes,
            }

    all_issues = excel_issues + cad_issues + cross_issues + qty_issues
    excel_stats["elapsed_sec"] = round(time.time() - t0, 2)
    excel_stats["dxf_map"] = {os.path.basename(k): v for k, v in dxf_map.items()}
    excel_stats["xls_map"] = {os.path.basename(k): v for k, v in xls_map.items()}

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
        ratio_checks=ratio_checks,
        quantity_analysis=quantity_analysis,
    )

    from .workflow_tools import apply_ignore_patterns_to_report
    apply_ignore_patterns_to_report(report, cache_root)

    emit("4/4 단계 · 검토 결과 저장 중", f"총 {len(all_issues)}건 검출 · 이력 DB 기록 중...", 97, step=4, trade="결과 저장")
    db_path = os.path.join(cache_root, "review_history.db")
    run_id = _save_report_sqlite(report, db_path)
    report.stats["run_id"] = run_id
    update_report_sqlite(run_id, report, db_path)
    emit(
        "검토 완료!",
        f"엑셀 {len(audited_excels)}개 · CAD {len(audited_cads)}개 · 이슈 {len(all_issues)}건 ({excel_stats['elapsed_sec']}초)",
        100,
        step=4,
        trade="완료",
    )
    log(f"완료! ({excel_stats['elapsed_sec']}초, 이슈 {len(all_issues)}건 검출)")
    return report
