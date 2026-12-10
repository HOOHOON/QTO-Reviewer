import html as _html
import json
import math
import os
import re
import shutil
from collections import defaultdict
from typing import Any, Dict, List, Tuple
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .cad_geometry import render_dxf_region_svg
from .models import AuditIssue, ReviewReport
from .workflow_tools import filter_issues_by_scope, summarize_issue_groups

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def _write_safe_cell(ws, row: int, col: int, val: Any):
    """
    Write a cell safely to openpyxl WITHOUT ever letting display strings starting with '='
    (e.g. formula_or_expr like '=[76]Sheet!I40' or '=SUM(...)') become live XML <f> formulas,
    and stripping illegal XML control chars or NaN/Inf floats so Excel NEVER shows a repair prompt!
    """
    cell = ws.cell(row, col)
    if val is None:
        cell.value = ""
        return cell
    if isinstance(val, bool):
        cell.value = val
        return cell
    if isinstance(val, (int, float)):
        if isinstance(val, float) and not math.isfinite(val):
            cell.value = ""
        else:
            cell.value = val
        return cell
    s = _ILLEGAL_XML_RE.sub("", str(val))
    if len(s) > 32000:
        s = s[:31997] + "..."
    # Explicitly store as string type ('s') so leading '=' is pure text, NEVER a live formula <f>!
    cell.value = s
    cell.data_type = "s"
    return cell


def export_revision_order_excel(
    report: ReviewReport,
    out_path: str,
    only_accepted: bool = False,
    scope: str = "",
) -> str:
    """Export a clean, A4-landscape print-ready Revision Order (수정지시서) Excel workbook."""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb = openpyxl.Workbook()

    font_title = Font(name="맑은 고딕", size=14, bold=True, color="1F3864")
    font_hdr = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="맑은 고딕", size=10)
    font_bold = Font(name="맑은 고딕", size=10, bold=True)
    font_red = Font(name="맑은 고딕", size=10, bold=True, color="C00000")
    font_amber = Font(name="맑은 고딕", size=10, bold=True, color="9C6500")
    font_blue = Font(name="맑은 고딕", size=10, bold=True, color="1F4E78")
    font_ok = Font(name="맑은 고딕", size=10, bold=True, color="006100")

    fill_hdr = PatternFill("solid", fgColor="1F4E78")
    fill_sub = PatternFill("solid", fgColor="D9E1F2")
    fill_err = PatternFill("solid", fgColor="FCE4D6")
    fill_warn = PatternFill("solid", fgColor="FFF2CC")
    fill_info = PatternFill("solid", fgColor="DDEBF7")
    fill_ok = PatternFill("solid", fgColor="E2EFDA")

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def setup_sheet(ws, title, hdr_row, headers, widths):
        c_title = _write_safe_cell(ws, 1, 1, title)
        c_title.font = font_title
        ws.row_dimensions[1].height = 28
        for idx, h in enumerate(headers, 1):
            c = _write_safe_cell(ws, hdr_row, idx, h)
            c.font = font_hdr
            c.fill = fill_hdr
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        ws.row_dimensions[hdr_row].height = 26
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w
        ws.freeze_panes = f"A{hdr_row + 1}"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    if scope:
        issues = filter_issues_by_scope(report.issues, scope)
    else:
        issues = [i for i in report.issues if (i.accepted or not only_accepted)]
    sev_order = {"확정오류": 0, "검토필요": 1, "참고알림": 2}
    issues.sort(key=lambda x: (sev_order.get(x.severity, 9), x.source, x.file_name, x.sheet_or_drawing, x.location))

    scope_labels = {
        "all": "전체 검출 이슈",
        "accepted": "채택 이슈만 (제외 항목 미포함)",
        "requested_only": "🔴 수정요청 항목만",
        "open_only": "미처리 항목만 (검토중 + 수정요청)",
        "diff_active": "재검토 미반영 + 신규 항목만",
    }
    scope_desc = scope_labels.get(scope, "채택 이슈만" if only_accepted else "전체 검출 이슈")

    cnt_err = sum(1 for i in issues if i.severity == "확정오류")
    cnt_warn = sum(1 for i in issues if i.severity == "검토필요")
    cnt_info = sum(1 for i in issues if i.severity == "참고알림")

    # Sheet 1: 검토요약
    ws1 = wb.active
    ws1.title = "검토요약"
    setup_sheet(ws1, f"수량산출서 자동검토 요약 — {report.project_name}", 3, ["구분", "내용"], [24, 96])
    rows1 = [
        ("대상 프로젝트 폴더", report.project_dir),
        ("적용 기준 팩", ", ".join(report.rule_packs)),
        ("검토 범위 필터", "보이는 시트만 대상 / 숨김·접힘 행·열 제외 / 페이지 인쇄영역(Print_Area) 내부 한정"),
        ("검토 파일 수", f"엑셀 {len(report.audited_excel_files)}개 / CAD {len(report.audited_cad_files)}개 (제외된 백업·구버전·비수량 파일 {len(report.skipped_files)}개)"),
        ("스캔 통계", f"검토 시트 {report.stats.get('audited_sheets',0)}개 (숨김시트 {report.stats.get('skipped_hidden_sheets',0)}개, 비출력시트 {report.stats.get('skipped_nonprint_sheets',0)}개 제외) / 표시행 {report.stats.get('audited_rows',0):,}행 / CAD 재료표 행 {len(report.cad_material_tables)}건"),
        ("검출 이슈 요약", f"총 {len(issues)}건 — 🔴 확정오류 {cnt_err}건 / 🟡 검토필요 {cnt_warn}건 / 🔵 참고알림 {cnt_info}건"),
        ("출력 대상 범위", scope_desc),
    ]
    for idx, (k, v) in enumerate(rows1, 4):
        c1, c2 = _write_safe_cell(ws1, idx, 1, k), _write_safe_cell(ws1, idx, 2, v)
        c1.font, c1.fill = font_bold, fill_sub
        c2.font = font_body
        for c in (c1, c2):
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws1.row_dimensions[idx].height = 24

    # Sheet 2: 수정지시서(검토의견서)
    ws2 = wb.create_sheet("수정지시서(검토의견서)")
    headers2 = [
        "No", "ID", "등급", "영역", "오류 유형", "대상 파일", "시트 / 도면", "셀 / 위치",
        "공종 및 항목", "기존값", "적정값", "증감", "단위", "수식 / 근거식",
        "검토 근거 및 오류 내용", "수정지시 사항", "적용 기준", "처리상태", "담당자", "검토메모"
    ]
    widths2 = [5, 9, 10, 10, 17, 28, 20, 13, 22, 13, 13, 10, 7, 26, 44, 40, 22, 11, 11, 26]
    setup_sheet(ws2, f"수량산출서 검토의견 및 수정지시서 — {report.project_name}", 3, headers2, widths2)

    for idx, it in enumerate(issues, 1):
        r_idx = idx + 3
        vals = [
            idx, it.issue_id, it.severity, it.source, it.category,
            it.file_name, it.sheet_or_drawing, it.location, it.item_name,
            it.current_value, it.expected_value, it.diff_value, it.unit,
            it.formula_or_expr, it.detail, it.instruction, it.rule_ref,
            it.status, it.assignee, it.comment,
        ]
        for c_idx, val in enumerate(vals, 1):
            cell = _write_safe_cell(ws2, r_idx, c_idx, val)
            cell.border = border
            if c_idx == 3:
                if val == "확정오류":
                    cell.font, cell.fill = font_red, fill_err
                elif val == "검토필요":
                    cell.font, cell.fill = font_amber, fill_warn
                else:
                    cell.font, cell.fill = font_blue, fill_info
            else:
                cell.font = font_bold if c_idx in (1, 12) else font_body

            if c_idx in (1, 2, 3, 4, 5, 13, 18, 19):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_idx in (10, 11, 12):
                cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
                if isinstance(val, (int, float)):
                    cell.number_format = "#,##0.000"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        # Dynamic row height so wrapped long formulas/instructions never clip on A4/PDF print (A-6)
        est_lines = max(
            2,
            (len(str(it.detail or "")) // 34) + 1,
            (len(str(it.instruction or "")) // 34) + 1,
            (len(str(it.formula_or_expr or "")) // 26) + 1,
        )
        ws2.row_dimensions[r_idx].height = min(135, max(44, est_lines * 16 + 10))

    ws2.auto_filter.ref = f"A3:T{max(3, len(issues) + 3)}"

    # Sheet 2-B: 유형별_묶음요약 (Same-cause grouped overview for fast executive/designer communication)
    ws_grp = wb.create_sheet("유형별_묶음요약")
    grp_headers = [
        "No", "등급", "업무 구분", "동일 수정사항 묶음", "건수", "관련 파일 수",
        "대표 위치 (최대 5곳)", "합계 증감", "상태 분포", "대표 수정지시 사항"
    ]
    grp_widths = [5, 10, 14, 30, 8, 11, 34, 15, 22, 44]
    setup_sheet(ws_grp, f"동일 수정사항 묶음 요약 — {report.project_name} ({scope_desc})", 3, grp_headers, grp_widths)
    grouped = summarize_issue_groups(issues)
    for g_idx, g in enumerate(grouped, 1):
        r_g = g_idx + 3
        st_parts = [f"{k} {v}" for k, v in g["status_counts"].items() if v > 0]
        diff_txt = f"{g['diff_sum']:+,.3f} {'/'.join(g['units'])}".strip() if g["diff_sum"] != "" else "-"
        g_vals = [
            g_idx,
            g["severity"],
            g["domain"],
            g["label"],
            g["count"],
            len(g["files"]),
            ", ".join(g["locations"]),
            diff_txt,
            " / ".join(st_parts),
            g["sample_instruction"],
        ]
        for c_idx, val in enumerate(g_vals, 1):
            cell = _write_safe_cell(ws_grp, r_g, c_idx, val)
            cell.border = border
            if c_idx == 2:
                if val == "확정오류":
                    cell.font, cell.fill = font_red, fill_err
                elif val == "검토필요":
                    cell.font, cell.fill = font_amber, fill_warn
                else:
                    cell.font, cell.fill = font_blue, fill_info
            else:
                cell.font = font_bold if c_idx in (1, 4, 5) else font_body
            if c_idx in (1, 2, 3, 5, 6):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_idx == 8:
                cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_grp.row_dimensions[r_g].height = 38
    ws_grp.auto_filter.ref = f"A3:J{max(3, len(grouped) + 3)}"

    is_boq_mode = getattr(report, "review_mode", "qto_cad") == "boq_qto"

    if is_boq_mode:
        ba = report.boq_analysis or {}
        comps = ba.get("comparisons") or []
        ws_boq = wb.create_sheet("내역서↔수량_대조표")
        b_headers = [
            "공종", "품명 / 규격", "내역단위", "산출단위",
            "산출서 수량", "내역서 수량", "수량 차이",
            "내역 단가(원)", "내역 금액(원)", "금액 영향(원)",
            "판정", "내역서 위치", "수량산출서 위치"
        ]
        b_widths = [16, 32, 9, 9, 13, 13, 13, 14, 16, 16, 13, 24, 24]
        setup_sheet(ws_boq, f"내역서 ↔ 수량산출서 항목별 대조표 — {report.project_name}", 3, b_headers, b_widths)
        for r_b, row in enumerate(comps, 4):
            st_lbl = row.get("status", "")
            b_vals = [
                row.get("trade", ""), row.get("item_name", ""),
                row.get("boq_unit", ""), row.get("qto_unit", ""),
                row.get("qto_qty"), row.get("boq_qty"), row.get("diff_qty"),
                row.get("unit_price", 0), row.get("boq_amount", 0), row.get("cost_impact_krw", 0),
                st_lbl, row.get("boq_ref", ""), row.get("qto_ref", ""),
            ]
            for c_idx, val in enumerate(b_vals, 1):
                cell = _write_safe_cell(ws_boq, r_b, c_idx, "" if val is None else val)
                cell.border = border
                cell.font = font_body
                if c_idx == 11:
                    if st_lbl in ("수량불일치", "단위불일치", "내역누락"):
                        cell.font, cell.fill = font_red, fill_err
                    elif st_lbl == "근거미확인":
                        cell.font, cell.fill = font_amber, fill_warn
                    else:
                        cell.font, cell.fill = font_ok, fill_ok
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif isinstance(val, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0" if c_idx in (8, 9, 10) else "#,##0.000"
                    if c_idx == 10 and abs(val) > 0:
                        cell.font = font_red
                else:
                    cell.alignment = Alignment(horizontal="center" if c_idx in (3, 4) else "left", vertical="center", wrap_text=True)
            ws_boq.row_dimensions[r_b].height = 24
        ws_boq.auto_filter.ref = f"A3:M{max(3, len(comps) + 3)}"

        ws_cost = wb.create_sheet("공사비·단가_요약")
        c_headers = ["공종", "내역 항목 수", "내역 합계금액(원)", "불일치 건수", "예상 공사비 영향(원)"]
        c_widths = [24, 14, 22, 14, 22]
        setup_sheet(ws_cost, f"공종별 공사비 및 수량오류 금액 영향 요약 — {report.project_name}", 3, c_headers, c_widths)
        tsum = ba.get("trade_summary") or []
        for r_c, tr in enumerate(tsum, 4):
            c_vals = [tr.get("trade", ""), tr.get("item_count", 0), tr.get("boq_amount", 0), tr.get("mismatch_count", 0), tr.get("cost_impact_krw", 0)]
            for c_idx, val in enumerate(c_vals, 1):
                cell = _write_safe_cell(ws_cost, r_c, c_idx, val)
                cell.border = border
                cell.font = font_bold if c_idx == 1 else font_body
                if isinstance(val, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0"
                    if c_idx == 5 and abs(val) > 0:
                        cell.font = font_red
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws_cost.row_dimensions[r_c].height = 22
    else:
        # Sheet 3: CAD_재료표_검산내역
        ws3 = wb.create_sheet("CAD_재료표_검산내역")
        headers3 = [
            "도면 파일", "도면명 / 위치", "표ID", "자재구분", "규격/직경",
            "CAD 총길이(m)", "CAD 단위중량", "KS 표준단위중량", "CAD 표기중량", "KS 적정중량",
            "단위", "판정"
        ]
        widths3 = [30, 28, 7, 10, 16, 15, 13, 14, 14, 14, 7, 12]
        setup_sheet(ws3, f"CAD 도면 철근·형강 재료표 KS 자동 검산 내역 — {report.project_name}", 3, headers3, widths3)

        from .cad_engine import is_cad_unit_weight_mismatch

        for idx, t in enumerate(report.cad_material_tables, 4):
            is_ng = is_cad_unit_weight_mismatch(t.material_type, t.cad_unit_weight, t.ks_unit_weight)
            verdict = "단위중량오기" if is_ng else "정상"
            vals = [
                t.drawing_file, t.drawing_title, t.table_id, t.material_type, t.spec,
                t.total_length, t.cad_unit_weight, t.ks_unit_weight, t.cad_weight, t.ks_expected_weight,
                t.unit, verdict,
            ]
            for c_idx, val in enumerate(vals, 1):
                cell = _write_safe_cell(ws3, idx, c_idx, val)
                cell.border = border
                cell.font = font_body
                if c_idx == 12:
                    cell.font = font_red if is_ng else font_ok
                    cell.fill = fill_err if is_ng else fill_ok
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif isinstance(val, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0.000"
                    if is_ng and c_idx in (7, 9):
                        cell.font = font_red
                else:
                    cell.alignment = Alignment(horizontal="center" if c_idx in (3, 4, 5, 11) else "left", vertical="center", wrap_text=True)
            ws3.row_dimensions[idx].height = 22

    # Sheet 4: 공종별_물량타당성 (if quantity_analysis is present)
    qa = report.quantity_analysis or {}
    trades = qa.get("trades") or []
    if trades:
        ws4 = wb.create_sheet("공종별_물량타당성")
        raw_len = qa.get("user_length_m") or qa.get("detected_length_m")
        try:
            eff_len = float(raw_len) if raw_len not in (None, "") else None
            if eff_len is not None and (not math.isfinite(eff_len) or eff_len <= 0):
                eff_len = None
        except Exception:
            eff_len = None
        len_note = f" (적용연장 L={eff_len:,.1f}m)" if eff_len else ""
        headers4 = [
            "공종", "콘크리트(㎥)", "콘크리트 비중(%)", "철근(ton)", "철근 비중(%)",
            "거푸집(㎡)", "터파기(㎥)", "되메우기(㎥)", "잔토처리(㎥)", "강재(ton)",
            "철근비(kg/㎥)", "거푸집비(㎡/㎥)", "m당 콘크리트(㎥/m)", "m당 철근(ton/m)", "판정 / 비고"
        ]
        widths4 = [16, 13, 12, 12, 11, 13, 13, 12, 12, 11, 12, 12, 13, 12, 34]
        setup_sheet(ws4, f"공종별 주요 물량 집계 및 타당성 분석 — {report.project_name}{len_note}", 3, headers4, widths4)

        for idx, t in enumerate(trades, 4):
            c_m3 = t.get("concrete_m3") or 0
            r_t = t.get("rebar_ton") or 0
            per_m_c = round(c_m3 / eff_len, 2) if (eff_len and eff_len > 0 and c_m3 > 0) else ""
            per_m_r = round(r_t / eff_len, 3) if (eff_len and eff_len > 0 and r_t > 0) else ""
            verdict = t.get("verdict", "적정")
            flag_msgs = " / ".join(f.get("message", "") for f in (t.get("flags") or []))
            note_txt = f"[{verdict}] {flag_msgs}" if flag_msgs else verdict
            vals4 = [
                t.get("trade", ""), c_m3, t.get("concrete_share_pct", 0), r_t, t.get("rebar_share_pct", 0),
                t.get("formwork_m2", 0), t.get("excavation_m3", 0), t.get("backfill_m3", 0), t.get("spoil_m3", 0),
                t.get("steel_ton", 0), t.get("rebar_ratio_kg_m3") if t.get("rebar_ratio_kg_m3") is not None else "",
                t.get("formwork_ratio_m2_m3") if t.get("formwork_ratio_m2_m3") is not None else "",
                per_m_c, per_m_r, note_txt,
            ]
            for c_idx, val in enumerate(vals4, 1):
                cell = _write_safe_cell(ws4, idx, c_idx, val)
                cell.border = border
                cell.font = font_bold if c_idx == 1 else font_body
                if c_idx == 15:
                    if verdict == "이상치 의심":
                        cell.font, cell.fill = font_red, fill_err
                    elif verdict == "확인 필요":
                        cell.font, cell.fill = font_amber, fill_warn
                    else:
                        cell.font, cell.fill = font_ok, fill_ok
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif isinstance(val, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0.0" if c_idx in (3, 5, 11) else "#,##0.00"
                else:
                    cell.alignment = Alignment(horizontal="center" if c_idx > 1 else "left", vertical="center", wrap_text=True)
            ws4.row_dimensions[idx].height = 28 if flag_msgs else 22

        # Total row
        tot_r = len(trades) + 4
        tots = qa.get("totals") or {}
        t_c = tots.get("concrete_m3", 0) or 0
        t_r = tots.get("rebar_ton", 0) or 0
        vals_tot = [
            "전체 합계", t_c, 100.0 if t_c > 0 else 0, t_r, 100.0 if t_r > 0 else 0,
            tots.get("formwork_m2", 0), tots.get("excavation_m3", 0), tots.get("backfill_m3", 0),
            tots.get("spoil_m3", 0), tots.get("steel_ton", 0),
            tots.get("rebar_ratio_kg_m3") if tots.get("rebar_ratio_kg_m3") is not None else "",
            tots.get("formwork_ratio_m2_m3") if tots.get("formwork_ratio_m2_m3") is not None else "",
            round(t_c / eff_len, 2) if (eff_len and eff_len > 0 and t_c > 0) else "",
            round(t_r / eff_len, 3) if (eff_len and eff_len > 0 and t_r > 0) else "",
            f"이상치·확인 {len(qa.get('anomalies') or [])}건",
        ]
        for c_idx, val in enumerate(vals_tot, 1):
            cell = _write_safe_cell(ws4, tot_r, c_idx, val)
            cell.border = border
            cell.font = font_bold
            cell.fill = fill_sub
            if isinstance(val, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0.0" if c_idx in (3, 5, 11) else "#,##0.00"
            else:
                cell.alignment = Alignment(horizontal="center" if c_idx > 1 else "left", vertical="center")
        ws4.row_dimensions[tot_r].height = 24

        # Append AI Senior Engineering Deep Review section if generated
        ai_txt = (qa.get("ai_deep_review") or "").strip()
        if ai_txt:
            ai_hdr_r = tot_r + 2
            ws4.merge_cells(start_row=ai_hdr_r, start_column=1, end_row=ai_hdr_r, end_column=15)
            c_ah = _write_safe_cell(ws4, ai_hdr_r, 1, "🤖 AI 시니어 감리 심층 진단 소견")
            c_ah.font = font_hdr
            c_ah.fill = fill_hdr
            c_ah.alignment = Alignment(horizontal="left", vertical="center")
            ws4.row_dimensions[ai_hdr_r].height = 24

            # Write line-by-line (or grouped paragraphs) so Excel prints & wraps cleanly without clipping at 409pt row limit
            ai_lines = [ln for ln in ai_txt.splitlines() if ln.strip() and not re.fullmatch(r"\|[\s:\-\|]+\|", ln.strip())]
            cur_r = ai_hdr_r + 1
            for ln in ai_lines[:200]:
                clean_ln = re.sub(r"^#{1,4}\s*", "", ln.strip()).replace("**", "")
                ws4.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=15)
                c_al = _write_safe_cell(ws4, cur_r, 1, clean_ln)
                is_heading = clean_ln.startswith(("[1]", "[2]", "[3]", "[4]", "["))
                c_al.font = font_bold if is_heading else font_body
                c_al.fill = fill_sub if is_heading else fill_info
                c_al.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                for cc in range(1, 16):
                    ws4.cell(cur_r, cc).border = border
                est_lines = max(1, (len(clean_ln) // 95) + 1)
                ws4.row_dimensions[cur_r].height = min(140, 18 * est_lines + 6)
                cur_r += 1

    tmp_out = f"{out_path}.tmp_{os.getpid()}"
    try:
        wb.save(tmp_out)
        os.replace(tmp_out, out_path)
    except PermissionError:
        if os.path.exists(tmp_out):
            try:
                os.remove(tmp_out)
            except Exception:
                pass
        raise PermissionError(f"대상 파일이 엑셀 등에서 열려 있어 저장할 수 없습니다. 파일을 닫고 다시 시도해 주세요: {os.path.basename(out_path)}")
    return out_path


def export_annotated_excels_com(
    report: ReviewReport,
    out_dir: str,
    only_accepted: bool = True,
    scope: str = "",
) -> List[str]:
    """
    Create '검토표시본' copies of original Excel files using Windows Excel COM (win32com),
    so embedded WMF CAD sketches, DrawingML shapes, print areas, and formulas are 100% preserved!
    Highlights each issue cell and attaches a structured Excel Comment.
    NEVER modifies original files.
    """
    os.makedirs(out_dir, exist_ok=True)
    by_file: Dict[str, List[AuditIssue]] = defaultdict(list)
    cell_coord_re = re.compile(r"\b([A-Z]{1,3}\d+)\b")

    target_issues = filter_issues_by_scope(report.issues, scope) if scope else [
        it for it in report.issues if (it.accepted or not only_accepted)
    ]
    for it in target_issues:
        if it.file_path and os.path.exists(it.file_path) and it.file_path.lower().endswith((".xlsx", ".xlsm", ".xls")):
            by_file[it.file_path].append(it)

    if not by_file:
        return []

    saved_files: List[str] = []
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
            excel.AutomationSecurity = 3
        except Exception:
            pass

        used_dst_names: Dict[str, int] = {}
        for src_path, file_issues in by_file.items():
            base = os.path.basename(src_path)
            stem, ext = os.path.splitext(base)
            key_low = base.lower()
            if key_low in used_dst_names:
                used_dst_names[key_low] += 1
                parent_lbl = re.sub(r'[<>:"/\\|?*]', "_", os.path.basename(os.path.dirname(src_path)))[:20]
                out_name = f"[검토표시본]_{parent_lbl}_{stem}_{used_dst_names[key_low]}{ext}"
            else:
                used_dst_names[key_low] = 1
                out_name = f"[검토표시본]_{base}"
            dst_path = os.path.join(out_dir, out_name)

            wb = None
            try:
                shutil.copy2(src_path, dst_path)
                try:
                    os.chmod(dst_path, 0o666)
                except OSError:
                    pass
                wb = excel.Workbooks.Open(os.path.abspath(dst_path), UpdateLinks=0, ReadOnly=False)
                for it in file_issues:
                    # Locate matching worksheet
                    ws = None
                    for s in wb.Worksheets:
                        if s.Name == it.sheet_or_drawing:
                            ws = s
                            break
                    if ws is None:
                        continue
                    coords = cell_coord_re.findall(it.location)
                    if not coords:
                        continue
                    for coord in coords[:6]:
                        try:
                            rng = ws.Range(coord)
                            # BGR integer color in Excel COM: light coral (0xD6E4FC) for error, light yellow (0xCCF2FF) for warn
                            rng.Interior.Color = 0xD6E4FC if it.severity == "확정오류" else 0xCCF2FF
                            note_text = f"[{it.severity} | {it.category}]\n{it.detail}\n▶ 수정지시: {it.instruction}"
                            if rng.Comment is not None:
                                prev = rng.Comment.Text()
                                rng.Comment.Text(prev + "\n---\n" + note_text)
                            else:
                                rng.AddComment(note_text)
                                rng.Comment.Shape.TextFrame.AutoSize = True
                        except Exception:
                            continue
                wb.Save()
                saved_files.append(dst_path)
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

    return saved_files


def export_standalone_html_report(
    report: ReviewReport,
    out_path: str,
    only_accepted: bool = False,
    scope: str = "",
) -> str:
    """
    Export a single, 100% self-contained interactive HTML report (.html) including
    issue filtering, search, team status/comments, AND pre-rendered CAD SVG highlight views!
    Teammates can double-click this 1 file with ZERO software installed.
    """
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    if scope:
        issues = filter_issues_by_scope(report.issues, scope)
    else:
        issues = [i for i in report.issues if (i.accepted or not only_accepted)]
    sev_order = {"확정오류": 0, "검토필요": 1, "참고알림": 2}
    issues.sort(key=lambda x: (sev_order.get(x.severity, 9), x.source, x.file_name, x.sheet_or_drawing, x.location))

    # Pre-render CAD SVGs for up to 35 CAD issues (keeps file size fast & crisp)
    svg_map: Dict[str, str] = {}
    rendered = 0
    for it in issues:
        m = it.meta or {}
        if rendered < 35 and m.get("dxf_path") and os.path.exists(m["dxf_path"]):
            try:
                svg_map[it.issue_id] = render_dxf_region_svg(
                    m["dxf_path"],
                    center_x=float(m["cx"]),
                    center_y=float(m["cy"]),
                    half_w=float(m.get("half_w", 9000.0)),
                    half_h=float(m.get("half_h", 4500.0)),
                    highlight_y=float(m["row_y"]) if m.get("row_y") is not None else None,
                    highlight_label=f"{it.file_name} | {it.location}",
                )
                rendered += 1
            except Exception:
                pass

    rmode = getattr(report, "review_mode", "qto_cad") or "qto_cad"
    payload = {
        "project_name": report.project_name,
        "review_mode": rmode,
        "rule_packs": report.rule_packs,
        "excel_count": len(report.audited_excel_files),
        "cad_count": len(report.audited_cad_files),
        "issues": [
            {k: v for k, v in it.to_dict().items() if k != "meta"}
            for it in issues
        ],
        "cad_tables": [t.to_dict() for t in report.cad_material_tables],
        "svgs": svg_map,
        "quantity_analysis": report.quantity_analysis or {},
        "boq_analysis": report.boq_analysis or {},
    }
    safe_json = (
        json.dumps(payload, ensure_ascii=False)
        .replace("</", "<\\/")
        .replace("<!--", "<\\!--")
    )
    mode_title_prefix = "내역서↔수량산출서 검토 리포트" if rmode == "boq_qto" else "수량산출서 검토 리포트"
    title_esc = _html.escape(f"{mode_title_prefix} — {report.project_name}")
    second_tab_label = "💰 내역서 ↔ 수량 대조표 · 공사비 요약" if rmode == "boq_qto" else "📊 공종별 물량·타당성 & AI 소견"
    hdr_counts_txt = (
        f"내역서 {(report.stats or {}).get('boq_file_count', 0)}개 · 수량산출서 {(report.stats or {}).get('qto_file_count', 0)}개"
        if rmode == "boq_qto"
        else f"엑셀 {len(report.audited_excel_files)}개 · CAD {len(report.audited_cad_files)}개"
    )

    doc = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>{title_esc}</title>
<style>
  *{{box-sizing:border-box;font-family:"Malgun Gothic",system-ui,sans-serif}}
  body{{margin:0;background:#f4f6fa;color:#1f2937;height:100vh;display:flex;flex-direction:column}}
  header{{background:#1f4e78;color:#fff;padding:12px 20px;display:flex;justify-content:space-between;align-items:center}}
  header h1{{margin:0;font-size:16px}} .sub{{font-size:11.5px;opacity:.85;margin-top:2px}}
  .kpis{{display:flex;gap:10px;padding:8px 20px;background:#eef2f7;border-bottom:1px solid #dce2ec;flex-wrap:wrap}}
  .kpi{{background:#fff;border:1px solid #dce2ec;border-radius:8px;padding:6px 14px;min-width:105px}}
  .kpi .l{{font-size:11px;color:#6b7280}} .kpi .v{{font-size:17px;font-weight:700}}
  .main{{flex:1;display:flex;overflow:hidden;padding:12px 20px;gap:12px}}
  .left{{width:48%;background:#fff;border:1px solid #dce2ec;border-radius:8px;display:flex;flex-direction:column;overflow:hidden}}
  .right{{flex:1;background:#fff;border:1px solid #dce2ec;border-radius:8px;padding:16px;overflow-y:auto}}
  .fbar{{padding:8px;border-bottom:1px solid #dce2ec;display:flex;gap:6px;background:#fafbfd}}
  .fbar select,.fbar input{{padding:5px 8px;border:1px solid #dce2ec;border-radius:5px;font-size:12px}}
  .wrap{{flex:1;overflow-y:auto}} table{{width:100%;border-collapse:collapse;font-size:12px}}
  th{{position:sticky;top:0;background:#f1f5f9;padding:7px 8px;text-align:left;border-bottom:1px solid #dce2ec}}
  td{{padding:7px 8px;border-bottom:1px solid #eef1f5;cursor:pointer}}
  tr:hover{{background:#f5f9ff}} tr.sel{{background:#e4effc}}
  .b{{display:inline-block;padding:2px 7px;border-radius:10px;font-size:11px;font-weight:700}}
  .be{{background:#fdecea;color:#c0392b}} .bw{{background:#fff5d6;color:#9c6500}} .bi{{background:#e7f1fb;color:#1f5f99}} .bs{{background:#e6f4ea;color:#1e7e34}}
  .grid{{display:grid;grid-template-columns:100px 1fr;gap:8px 10px;font-size:12.5px;margin-top:10px}}
  .dt{{color:#6b7280;font-weight:600}} .fbox{{background:#f8fafc;border:1px solid #dce2ec;border-radius:6px;padding:8px;font-family:Consolas,monospace;font-size:12px;word-break:break-all;white-space:pre-wrap}}
  .svgbox{{margin-top:12px;border:1px solid #dce2ec;border-radius:8px;padding:8px;background:#f8fafc}}
  .htabs{{display:flex;gap:6px;padding:6px 20px 0;background:#eef2f7;border-bottom:1px solid #dce2ec}}
  .htab{{padding:7px 14px;font-size:12.5px;font-weight:700;cursor:pointer;border:1px solid transparent;border-bottom:none;border-radius:7px 7px 0 0;color:#475569}}
  .htab.active{{background:#fff;border-color:#dce2ec;color:#1f4e78}}
  .qwrap{{flex:1;overflow-y:auto;background:#fff;border:1px solid #dce2ec;border-radius:8px;padding:14px 16px;display:none;flex-direction:column;gap:12px}}
  .qanom{{border-radius:7px;padding:8px 12px;font-size:12.5px;border:1px solid #fde68a;background:#fffbeb;color:#78350f;margin-bottom:6px}}
  .qanom.err{{border-color:#fecaca;background:#fef2f2;color:#991b1b}}
  .qaibox{{background:#f8fafc;border:1.5px solid #c7d2fe;border-radius:8px;padding:12px 14px}}
  .qaibody{{white-space:pre-wrap;font-size:12.8px;line-height:1.65;color:#1e293b;margin-top:6px}}
  @media print {{
    body {{ height: auto !important; background: #fff !important; }}
    .fbar, .htabs {{ display: none !important; }}
    .main {{ display: block !important; overflow: visible !important; padding: 6px !important; }}
    .left, .right, .qwrap {{ width: 100% !important; overflow: visible !important; border: none !important; page-break-inside: avoid; }}
    table {{ page-break-inside: auto; }}
    tr {{ page-break-inside: avoid; page-break-after: auto; }}
    thead {{ display: table-header-group; }}
  }}
</style></head>
<body>
<header><div><h1>{title_esc}</h1><div class="sub">공유용 독립 검토 리포트 (프로그램 설치 없이 브라우저에서 바로 열람 가능)</div></div>
<div style="font-size:12px;opacity:.9">{hdr_counts_txt}</div></header>
<div class="kpis" id="kpis"></div>
<div class="htabs">
  <div class="htab active" id="htIssues" onclick="swTab('issues')">검토 이슈 목록</div>
  <div class="htab" id="htQty" onclick="swTab('qty')">{second_tab_label}</div>
</div>
<div class="main">
  <div class="left" id="pLeft">
    <div class="fbar">
      <select id="fSev" onchange="render()"><option value="">전체 등급</option><option>확정오류</option><option>검토필요</option><option>참고알림</option></select>
      <select id="fSt" onchange="render()"><option value="">전체 상태</option><option>검토중</option><option>수정요청</option><option>반영완료</option><option>제외</option></select>
      <input id="fQ" placeholder="파일·시트·유형·내용 검색..." oninput="render()" style="flex:1"/>
    </div>
    <div class="wrap"><table><thead><tr><th style="width:70px">등급</th><th style="width:68px">상태</th><th style="width:105px">유형</th><th>파일 / 위치</th><th style="width:90px">기존→적정</th></tr></thead><tbody id="tb"></tbody></table></div>
  </div>
  <div class="right" id="det"><div style="padding:40px;text-align:center;color:#6b7280">좌측 항목을 클릭하세요.</div></div>
  <div class="qwrap" id="pQty"></div>
</div>
<script>
const DATA = {safe_json};
let SEL = DATA.issues.length ? DATA.issues[0].issue_id : null;
const esc = s => String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
const sb = s => s==='확정오류'?'<span class="b be">확정오류</span>':s==='검토필요'?'<span class="b bw">검토필요</span>':'<span class="b bi">참고알림</span>';
document.getElementById('kpis').innerHTML = `
  <div class="kpi"><div class="l">총 이슈</div><div class="v">${{DATA.issues.length}}</div></div>
  <div class="kpi"><div class="l">🔴 확정오류</div><div class="v" style="color:#c0392b">${{DATA.issues.filter(i=>i.severity==='확정오류').length}}</div></div>
  <div class="kpi"><div class="l">🟡 검토필요</div><div class="v" style="color:#9c6500">${{DATA.issues.filter(i=>i.severity==='검토필요').length}}</div></div>
  <div class="kpi"><div class="l">✅ 반영완료</div><div class="v" style="color:#1e7e34">${{DATA.issues.filter(i=>i.status==='반영완료').length}}</div></div>
  <div class="kpi"><div class="l">CAD 하이라이트</div><div class="v">${{Object.keys(DATA.svgs).length}}건</div></div>`;
function render(){{
  const fs=document.getElementById('fSev').value, fst=document.getElementById('fSt').value, q=document.getElementById('fQ').value.toLowerCase();
  const list=DATA.issues.filter(i=>(!fs||i.severity===fs)&&(!fst||i.status===fst)&&(!q||JSON.stringify(i).toLowerCase().includes(q)));
  document.getElementById('tb').innerHTML=list.map(i=>`<tr class="${{i.issue_id===SEL?'sel':''}}" onclick="pick('${{esc(i.issue_id)}}')">
    <td>${{sb(i.severity)}}</td><td><span class="b bs">${{esc(i.status||'검토중')}}</span></td><td><b>${{esc(i.category)}}</b></td>
    <td><b>${{esc(i.file_name)}}</b><div style="color:#475569">${{esc(i.sheet_or_drawing)}} ! ${{esc(i.location)}}</div></td>
    <td style="text-align:right;font-size:11px">${{esc(i.current_value)}}<br/>→ <b>${{esc(i.expected_value)}}</b></td></tr>`).join('');
  showDet();
}}
function pick(id){{SEL=id;render();}}
function showDet(){{
  const it=DATA.issues.find(x=>x.issue_id===SEL); if(!it)return;
  const svg=DATA.svgs[it.issue_id]||'';
  document.getElementById('det').innerHTML=`
    <div style="border-bottom:1px solid #dce2ec;padding-bottom:8px">${{sb(it.severity)}} <b style="font-size:16px;margin-left:6px">${{esc(it.category)}}</b> <span class="b bs" style="margin-left:6px">${{esc(it.status||'검토중')}}</span> ${{it.assignee?'· 담당: <b>'+esc(it.assignee)+'</b>':''}}</div>
    <div class="grid">
      <div class="dt">대상 파일</div><div><b>${{esc(it.file_name)}}</b></div>
      <div class="dt">시트 / 위치</div><div>${{esc(it.sheet_or_drawing)}} ! <b>${{esc(it.location)}}</b></div>
      <div class="dt">공종 / 항목</div><div>${{esc(it.item_name)}}</div>
      <div class="dt">수량 비교</div><div>기존 <b>${{esc(it.current_value)}}</b> → 적정 <b style="color:#c0392b">${{esc(it.expected_value)}}</b> ${{esc(it.unit)}}</div>
      <div class="dt">수식 / 근거</div><div><div class="fbox">${{esc(it.formula_or_expr||'-')}}</div></div>
      <div class="dt">검토 근거</div><div style="line-height:1.5">${{esc(it.detail)}}</div>
      <div class="dt">수정지시</div><div style="line-height:1.5;font-weight:600;color:#1f4e78">${{esc(it.instruction)}}</div>
      ${{it.comment?`<div class="dt">팀 검토메모</div><div style="background:#fffbeb;border:1px solid #fde68a;padding:7px;border-radius:6px">${{esc(it.comment)}} ${{it.updated_by?'('+esc(it.updated_by)+' '+esc(it.updated_at)+')':''}}</div>`:''}}
    </div>
    ${{svg?`<div class="svgbox"><div style="font-size:12px;font-weight:700;color:#1f4e78;margin-bottom:6px">📍 CAD 도면 해당 위치 하이라이트</div>${{svg}}</div>`:''}}`;
}}
function swTab(t){{
  document.getElementById('htIssues').classList.toggle('active',t==='issues');
  document.getElementById('htQty').classList.toggle('active',t==='qty');
  document.getElementById('pLeft').style.display=t==='issues'?'flex':'none';
  document.getElementById('det').style.display=t==='issues'?'block':'none';
  document.getElementById('pQty').style.display=t==='qty'?'flex':'none';
}}
function renderQty(){{
  const el=document.getElementById('pQty');
  if(DATA.review_mode==='boq_qto'){{
    const ba=DATA.boq_analysis||{{}};
    const t=ba.totals||{{}};
    const comps=ba.comparisons||[];
    const trs=ba.trade_summary||[];
    const fk=v=>(v===null||v===undefined||v==='')?'-':Number(v).toLocaleString('ko-KR');
    el.innerHTML=`
      <div style="display:flex;gap:10px;flex-wrap:wrap">
        <div class="kpi"><div class="l">내역 합계금액</div><div class="v">${{fk(t.total_boq_amount||0)}}원</div></div>
        <div class="kpi"><div class="l">수량오류 순영향</div><div class="v" style="color:#c0392b">${{(t.net_cost_impact_krw||0)>=0?'+':''}}${{fk(t.net_cost_impact_krw||0)}}원</div></div>
        <div class="kpi"><div class="l">일치 / 불일치 / 누락</div><div class="v">${{t.matched_ok_count||0}} / ${{t.mismatch_count||0}} / ${{t.boq_missing_count||0}}</div></div>
      </div>
      ${{trs.length?`<h3 style="margin:6px 0 4px;font-size:14px;color:#1f4e78">💰 공종별 공사비 요약</h3><table><thead><tr><th>공종</th><th style="text-align:right">항목수</th><th style="text-align:right">내역 금액(원)</th><th style="text-align:right">불일치</th><th style="text-align:right">금액 영향(원)</th></tr></thead><tbody>${{trs.map(x=>`<tr><td><b>${{esc(x.trade)}}</b></td><td style="text-align:right">${{x.item_count}}</td><td style="text-align:right">${{fk(x.boq_amount)}}</td><td style="text-align:right">${{x.mismatch_count}}</td><td style="text-align:right;font-weight:700;color:${{x.cost_impact_krw?'#c0392b':'#1e7e34'}}">${{x.cost_impact_krw>0?'+':''}}${{fk(x.cost_impact_krw)}}</td></tr>`).join('')}}</tbody></table>`:''}}
      <h3 style="margin:8px 0 4px;font-size:14px;color:#1f4e78">📊 내역서 ↔ 수량산출서 항목별 대조 (${{comps.length}}건)</h3>
      <table><thead><tr><th>공종</th><th>품명·규격</th><th>단위</th><th style="text-align:right">산출서</th><th style="text-align:right">내역서</th><th style="text-align:right">차이</th><th style="text-align:right">금액영향(원)</th><th style="text-align:center">판정</th></tr></thead><tbody>
      ${{comps.map(c=>`<tr><td>${{esc(c.trade)}}</td><td><b>${{esc(c.item_name)}}</b></td><td>${{esc(c.boq_unit||c.qto_unit)}}</td><td style="text-align:right">${{c.qto_qty??'-'}}</td><td style="text-align:right">${{c.boq_qty??'-'}}</td><td style="text-align:right">${{c.diff_qty??'-'}}</td><td style="text-align:right;font-weight:700">${{c.cost_impact_krw?fk(c.cost_impact_krw):'-'}}</td><td style="text-align:center"><b>${{esc(c.status)}}</b></td></tr>`).join('')}}</tbody></table>`;
    return;
  }}
  const qa=DATA.quantity_analysis||{{}};
  const trades=qa.trades||[];
  if(!trades.length){{el.innerHTML='<div style="padding:30px;color:#64748b;text-align:center">공종별 물량 집계 데이터가 없습니다.</div>';return;}}
  const fn=(v,d=1)=>(v&&Math.abs(Number(v))>1e-6)?Number(v).toLocaleString('ko-KR',{{maximumFractionDigits:d}}):'-';
  const len=Number(qa.user_length_m||qa.detected_length_m||0)||0;
  const tots=qa.totals||{{}};
  const anoms=qa.anomalies||[];
  const aiTxt=(qa.ai_deep_review||'').trim();
  const rows=trades.map(t=>`<tr>
    <td style="text-align:left"><b>${{esc(t.trade)}}</b></td>
    <td style="text-align:right">${{fn(t.concrete_m3,1)}} ${{t.concrete_m3>0?'('+t.concrete_share_pct+'%)':''}}</td>
    <td style="text-align:right">${{fn(t.rebar_ton,2)}} ${{t.rebar_ton>0?'('+t.rebar_share_pct+'%)':''}}</td>
    <td style="text-align:right">${{fn(t.formwork_m2,1)}}</td>
    <td style="text-align:right">${{fn(t.excavation_m3,1)}}</td>
    <td style="text-align:right">${{fn(t.steel_ton,2)}}</td>
    <td style="text-align:right">${{t.rebar_ratio_kg_m3??'-'}}</td>
    <td style="text-align:right">${{t.formwork_ratio_m2_m3??'-'}}</td>
    <td style="text-align:center"><b>${{esc(t.verdict)}}</b></td></tr>`).join('');
  el.innerHTML=`
    <div style="font-size:13px;color:#334155"><b>프로젝트 적용 연장:</b> ${{len>0?len.toLocaleString('ko-KR')+' m':'미입력'}} ${{qa.scale_note?'· <b>규모 메모:</b> '+esc(qa.scale_note):''}}</div>
    ${{anoms.length?anoms.map(a=>`<div class="qanom ${{a.level==='이상치'?'err':''}}"><b>[${{esc(a.trade)}}] ${{esc(a.category)}} (${{esc(a.metric)}})</b><br/>${{esc(a.message)}}</div>`).join(''):'<div class="qanom" style="background:#f0fdf4;border-color:#bbf7d0;color:#166534"><b>✅ 공종별 물량·원단위 특이 이상치 없음</b></div>'}}
    <table><thead><tr><th>공종</th><th style="text-align:right">콘크리트(㎥)</th><th style="text-align:right">철근(ton)</th><th style="text-align:right">거푸집(㎡)</th><th style="text-align:right">터파기(㎥)</th><th style="text-align:right">강재(ton)</th><th style="text-align:right">철근비(kg/㎥)</th><th style="text-align:right">거푸집비(㎡/㎥)</th><th style="text-align:center">판정</th></tr></thead>
    <tbody>${{rows}}<tr style="background:#eff6ff;font-weight:700"><td>전체 합계</td><td style="text-align:right">${{fn(tots.concrete_m3,1)}}</td><td style="text-align:right">${{fn(tots.rebar_ton,2)}}</td><td style="text-align:right">${{fn(tots.formwork_m2,1)}}</td><td style="text-align:right">${{fn(tots.excavation_m3,1)}}</td><td style="text-align:right">${{fn(tots.steel_ton,2)}}</td><td style="text-align:right">${{tots.rebar_ratio_kg_m3??'-'}}</td><td style="text-align:right">${{tots.formwork_ratio_m2_m3??'-'}}</td><td style="text-align:center">-</td></tr></tbody></table>
    ${{aiTxt?`<div class="qaibox"><b style="color:#3730a3">🤖 AI 시니어 감리 심층 진단 소견</b><div class="qaibody">${{fmtAi(aiTxt)}}</div></div>`:''}}`;
}}
function fmtAi(raw){{
  return esc(raw).replace(/\\*\\*(.+?)\\*\\*/g,'<b>$1</b>').replace(/^#{1,4}\\s*(.+)$/gm,'<div style="font-weight:700;color:#1e3a8a;margin-top:8px">$1</div>').replace(/^(\\[\\d+\\][^\\n]*)$/gm,'<div style="font-weight:800;color:#312e81;background:#eef2ff;padding:5px 9px;border-radius:5px;margin:10px 0 4px">$1</div>');
}}
render();
renderQty();
</script></body></html>"""

    tmp_html = f"{out_path}.tmp_{os.getpid()}"
    try:
        with open(tmp_html, "w", encoding="utf-8") as fp:
            fp.write(doc)
        os.replace(tmp_html, out_path)
    except PermissionError:
        if os.path.exists(tmp_html):
            try:
                os.remove(tmp_html)
            except Exception:
                pass
        raise PermissionError(f"대상 HTML 파일이 사용 중이어서 저장할 수 없습니다: {os.path.basename(out_path)}")
    return out_path


def merge_review_decisions(base_report: ReviewReport, incoming_dict: Dict[str, Any]) -> Tuple[int, int]:
    """
    Merge collaborative review decisions (.qto.json) from a teammate into base_report.
    Matches issues by unique (file_name, sheet_or_drawing, location, category, item_name) or issue_id.
    Preserves newer updated_at edits and appends distinct teammate comments without data loss.
    Returns (updated_count, added_comment_count).
    """
    def _sig_full(d: Dict[str, Any]) -> Tuple[str, str, str, str, str]:
        return (
            str(d.get("file_name", "")),
            str(d.get("sheet_or_drawing", "")),
            str(d.get("location", "")),
            str(d.get("category", "")),
            str(d.get("item_name", "")),
        )

    def _sig_base(d: Dict[str, Any]) -> Tuple[str, str, str, str]:
        return (
            str(d.get("file_name", "")),
            str(d.get("sheet_or_drawing", "")),
            str(d.get("location", "")),
            str(d.get("category", "")),
        )

    sig_base_counts: Dict[Tuple[str, str, str, str], int] = defaultdict(int)
    by_sig_full: Dict[Tuple[str, str, str, str, str], AuditIssue] = {}
    by_sig_base: Dict[Tuple[str, str, str, str], AuditIssue] = {}
    for it in base_report.issues:
        d_it = it.to_dict()
        sf = _sig_full(d_it)
        sb = _sig_base(d_it)
        by_sig_full[sf] = it
        sig_base_counts[sb] += 1
        by_sig_base[sb] = it
    by_id = {it.issue_id: it for it in base_report.issues}
    updated = 0
    commented = 0

    for inc in incoming_dict.get("issues", []):
        if not isinstance(inc, dict):
            continue
        sb = _sig_base(inc)
        target = by_sig_full.get(_sig_full(inc))
        if target is None and sig_base_counts.get(sb, 0) == 1:
            target = by_sig_base.get(sb)
        if target is None:
            target = by_id.get(inc.get("issue_id", ""))
        if not target:
            continue
        inc_ts = str(inc.get("updated_at", "") or "")
        cur_ts = str(target.updated_at or "")
        inc_changed = bool(
            inc_ts
            or inc.get("comment")
            or inc.get("assignee")
            or (inc.get("status", "검토중") != "검토중")
            or (inc.get("accepted") is False)
        )
        if not inc_changed:
            continue

        # Take newer status / accepted / instruction / assignee (avoid inflating updated on identical re-imports)
        should_apply = (inc_ts > cur_ts) or (
            inc_ts == cur_ts
            and (
                (inc.get("status") and str(inc.get("status")) != target.status)
                or ("accepted" in inc and bool(inc["accepted"]) != target.accepted)
                or (inc.get("assignee") and str(inc.get("assignee")) != target.assignee)
                or (inc.get("instruction") and str(inc.get("instruction")) != target.instruction)
            )
        )
        if should_apply:
            if "accepted" in inc:
                target.accepted = bool(inc["accepted"])
            if inc.get("status"):
                target.status = str(inc["status"])
            if inc.get("assignee"):
                target.assignee = str(inc["assignee"])
            if inc.get("instruction") and inc["instruction"] != target.instruction:
                target.instruction = str(inc["instruction"])
            if inc.get("updated_by"):
                target.updated_by = str(inc["updated_by"])
            if inc_ts:
                target.updated_at = inc_ts
            updated += 1

        # Always merge distinct teammate comment lines cleanly (line-level dedup, not naive substring)
        inc_c = str(inc.get("comment", "") or "").strip()
        if inc_c:
            existing_lines = {ln.strip() for ln in (target.comment or "").splitlines() if ln.strip()}
            author = inc.get("updated_by") or inc.get("assignee") or "팀원"
            added_any = False
            for raw_ln in inc_c.splitlines():
                ln = raw_ln.strip()
                if not ln:
                    continue
                tagged = f"[{author}] {ln}" if not ln.startswith("[") else ln
                if ln not in existing_lines and tagged not in existing_lines:
                    target.comment = f"{target.comment}\n{tagged}".strip() if target.comment else tagged
                    existing_lines.add(tagged)
                    existing_lines.add(ln)
                    added_any = True
            if added_any:
                commented += 1

    # Preserve incoming quantity_analysis user_length_m / scale_note / ai_deep_review if missing locally
    inc_qa = incoming_dict.get("quantity_analysis")
    if isinstance(inc_qa, dict) and isinstance(base_report.quantity_analysis, dict):
        for k in ("user_length_m", "scale_note", "ai_deep_review"):
            if inc_qa.get(k) and not base_report.quantity_analysis.get(k):
                base_report.quantity_analysis[k] = inc_qa[k]

    return updated, commented
