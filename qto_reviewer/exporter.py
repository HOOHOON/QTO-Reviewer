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


def export_revision_order_excel(report: ReviewReport, out_path: str, only_accepted: bool = False) -> str:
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

    issues = [i for i in report.issues if (i.accepted or not only_accepted)]
    sev_order = {"확정오류": 0, "검토필요": 1, "참고알림": 2}
    issues.sort(key=lambda x: (sev_order.get(x.severity, 9), x.source, x.file_name, x.sheet_or_drawing, x.location))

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
        ws2.row_dimensions[r_idx].height = 52

    ws2.auto_filter.ref = f"A3:T{max(3, len(issues) + 3)}"

    # Sheet 3: CAD_재료표_검산내역
    ws3 = wb.create_sheet("CAD_재료표_검산내역")
    headers3 = [
        "도면 파일", "도면명 / 위치", "표ID", "자재구분", "규격/직경",
        "CAD 총길이(m)", "CAD 단위중량", "KS 표준단위중량", "CAD 표기중량", "KS 적정중량",
        "단위", "판정"
    ]
    widths3 = [30, 28, 7, 10, 16, 15, 13, 14, 14, 14, 7, 12]
    setup_sheet(ws3, f"CAD 도면 철근·형강 재료표 KS 자동 검산 내역 — {report.project_name}", 3, headers3, widths3)

    for idx, t in enumerate(report.cad_material_tables, 4):
        is_ng = (
            t.ks_unit_weight is not None
            and t.cad_unit_weight is not None
            and abs(t.cad_unit_weight - t.ks_unit_weight) / max(t.ks_unit_weight, 1e-6) > 0.03
        )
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

    wb.save(out_path)
    return out_path


def export_annotated_excels_com(report: ReviewReport, out_dir: str, only_accepted: bool = True) -> List[str]:
    """
    Create '검토표시본' copies of original Excel files using Windows Excel COM (win32com),
    so embedded WMF CAD sketches, DrawingML shapes, print areas, and formulas are 100% preserved!
    Highlights each issue cell and attaches a structured Excel Comment.
    NEVER modifies original files.
    """
    os.makedirs(out_dir, exist_ok=True)
    by_file: Dict[str, List[AuditIssue]] = defaultdict(list)
    cell_coord_re = re.compile(r"\b([A-Z]{1,3}\d+)\b")

    for it in report.issues:
        if only_accepted and not it.accepted:
            continue
        if it.file_path and os.path.exists(it.file_path) and it.file_path.lower().endswith((".xlsx", ".xlsm", ".xls")):
            by_file[it.file_path].append(it)

    if not by_file:
        return []

    saved_files: List[str] = []
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    try:
        for src_path, file_issues in by_file.items():
            base = os.path.basename(src_path)
            dst_path = os.path.join(out_dir, f"[검토표시본]_{base}")
            shutil.copy2(src_path, dst_path)

            wb = excel.Workbooks.Open(os.path.abspath(dst_path), UpdateLinks=0, ReadOnly=False)
            try:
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
            finally:
                wb.Close(SaveChanges=False)
    finally:
        try:
            excel.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

    return saved_files


def export_standalone_html_report(report: ReviewReport, out_path: str, only_accepted: bool = False) -> str:
    """
    Export a single, 100% self-contained interactive HTML report (.html) including
    issue filtering, search, team status/comments, AND pre-rendered CAD SVG highlight views!
    Teammates can double-click this 1 file with ZERO software installed.
    """
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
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

    payload = {
        "project_name": report.project_name,
        "rule_packs": report.rule_packs,
        "excel_count": len(report.audited_excel_files),
        "cad_count": len(report.audited_cad_files),
        "issues": [
            {k: v for k, v in it.to_dict().items() if k != "meta"}
            for it in issues
        ],
        "cad_tables": [t.to_dict() for t in report.cad_material_tables],
        "svgs": svg_map,
    }
    safe_json = json.dumps(payload, ensure_ascii=False).replace("</script>", "<\\/script>")
    title_esc = _html.escape(f"수량산출서 검토 리포트 — {report.project_name}")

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
  .dt{{color:#6b7280;font-weight:600}} .fbox{{background:#f8fafc;border:1px solid #dce2ec;border-radius:6px;padding:8px;font-family:Consolas,monospace;font-size:12px}}
  .svgbox{{margin-top:12px;border:1px solid #dce2ec;border-radius:8px;padding:8px;background:#f8fafc}}
</style></head>
<body>
<header><div><h1>{title_esc}</h1><div class="sub">공유용 독립 검토 리포트 (프로그램 설치 없이 브라우저에서 바로 열람 가능)</div></div>
<div style="font-size:12px;opacity:.9">엑셀 {len(report.audited_excel_files)}개 · CAD {len(report.audited_cad_files)}개</div></header>
<div class="kpis" id="kpis"></div>
<div class="main">
  <div class="left">
    <div class="fbar">
      <select id="fSev" onchange="render()"><option value="">전체 등급</option><option>확정오류</option><option>검토필요</option><option>참고알림</option></select>
      <select id="fSt" onchange="render()"><option value="">전체 상태</option><option>검토중</option><option>수정요청</option><option>반영완료</option><option>제외</option></select>
      <input id="fQ" placeholder="파일·시트·유형·내용 검색..." oninput="render()" style="flex:1"/>
    </div>
    <div class="wrap"><table><thead><tr><th style="width:70px">등급</th><th style="width:68px">상태</th><th style="width:105px">유형</th><th>파일 / 위치</th><th style="width:90px">기존→적정</th></tr></thead><tbody id="tb"></tbody></table></div>
  </div>
  <div class="right" id="det"><div style="padding:40px;text-align:center;color:#6b7280">좌측 항목을 클릭하세요.</div></div>
</div>
<script>
const DATA = {safe_json};
let SEL = DATA.issues.length ? DATA.issues[0].issue_id : null;
const esc = s => String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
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
render();
</script></body></html>"""

    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write(doc)
    return out_path


def merge_review_decisions(base_report: ReviewReport, incoming_dict: Dict[str, Any]) -> Tuple[int, int]:
    """
    Merge collaborative review decisions (.qto.json) from a teammate into base_report.
    Matches issues by (file_name, sheet_or_drawing, location, category) or issue_id.
    Preserves newer updated_at edits and appends distinct teammate comments without data loss.
    Returns (updated_count, added_comment_count).
    """
    def _sig(d: Dict[str, Any]) -> Tuple[str, str, str, str]:
        return (
            str(d.get("file_name", "")),
            str(d.get("sheet_or_drawing", "")),
            str(d.get("location", "")),
            str(d.get("category", "")),
        )

    by_sig = {_sig(it.to_dict()): it for it in base_report.issues}
    by_id = {it.issue_id: it for it in base_report.issues}
    updated = 0
    commented = 0

    for inc in incoming_dict.get("issues", []):
        target = by_sig.get(_sig(inc)) or by_id.get(inc.get("issue_id", ""))
        if not target:
            continue
        inc_ts = str(inc.get("updated_at", "") or "")
        cur_ts = str(target.updated_at or "")
        inc_changed = bool(inc_ts or inc.get("comment") or inc.get("assignee") or (inc.get("status", "검토중") != "검토중"))
        if not inc_changed:
            continue

        # Take newer status / accepted / instruction / assignee
        if inc_ts >= cur_ts:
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

        # Always merge distinct teammate comments cleanly
        inc_c = str(inc.get("comment", "") or "").strip()
        if inc_c and inc_c not in (target.comment or ""):
            author = inc.get("updated_by") or inc.get("assignee") or "팀원"
            tag = f"[{author}] {inc_c}" if not inc_c.startswith("[") else inc_c
            target.comment = f"{target.comment}\n{tag}".strip() if target.comment else tag
            commented += 1

    return updated, commented
