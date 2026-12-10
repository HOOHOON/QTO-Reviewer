import glob
import math
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from qto_reviewer.ai_client import resolve_model
from qto_reviewer.cad_engine import _normalize_steel_spec, _parse_float
from qto_reviewer.cad_geometry import extract_dxf_geometry_summary, render_dxf_region_svg
from qto_reviewer.excel_preview import parse_location_cells
from qto_reviewer.exporter import merge_review_decisions
from qto_reviewer.models import AuditIssue, ReviewReport
from qto_reviewer.rule_builder import delete_custom_rule_pack, save_custom_rule_pack
from qto_reviewer.updater import _normalize_github_repo, is_newer_version
from qto_reviewer.excel_auditor import (
    _extract_concrete_spec,
    _extract_depth_band,
    _extract_grade,
    _group_cell_coords,
    _safe_eval_math,
    _tokenize_visual_expr,
)


class TestUniversalParsers(unittest.TestCase):
    def test_depth_band_no_substring_collision(self):
        self.assertEqual(_extract_depth_band("굴착최대 깊이 0~5m"), "0~5m")
        self.assertEqual(_extract_depth_band("굴착최대 깊이 5~10m"), "5~10m")
        self.assertEqual(_extract_depth_band("굴착최대 깊이 10~15m"), "10~15m")
        self.assertEqual(_extract_depth_band("굴착최대 깊이 15~20m"), "15~20m")
        self.assertEqual(_extract_depth_band("굴착최대 깊이 20~25m"), "20~25m")
        self.assertEqual(_extract_depth_band("H-PILE 설치 8m~10m"), "8m~10m")
        self.assertEqual(_extract_depth_band("수직구 H-PILE설치(매몰)/ 10m 이상"), "10m이상")

    def test_rebar_work_grade_extraction(self):
        self.assertEqual(_extract_grade("철근 가공조립 (매우복잡)"), "매우복잡")
        self.assertEqual(_extract_grade("철근가공조립 (복잡)"), "복잡")
        self.assertEqual(_extract_grade("철근망가공조립 보통"), "보통")
        self.assertEqual(_extract_grade("철근가공조립(간단)"), "간단")

    def test_concrete_spec_extraction(self):
        self.assertEqual(_extract_concrete_spec("25- 27- 15 (철근)"), ("25", "27", "15"))
        self.assertEqual(_extract_concrete_spec("토류벽 25-27-12(0-5m)"), ("25", "27", "12"))
        self.assertEqual(_extract_concrete_spec("교량 거더 25-40-15"), ("25", "40", "15"))

    def test_steel_spec_normalization(self):
        self.assertEqual(_normalize_steel_spec("LS-90x90x10 (보걸이)"), "LS-90X90X10")
        self.assertEqual(_normalize_steel_spec("H-300×305×15×15"), "H-300X305X15X15")
        self.assertEqual(_normalize_steel_spec("S-400*150*13"), "S-400X150X13")
        self.assertEqual(_normalize_steel_spec("300x305x15x15", allow_bare_h=True), "H-300X305X15X15")

    def test_float_parsing(self):
        self.assertAlmostEqual(_parse_float("1,024.400"), 1024.4)
        self.assertAlmostEqual(_parse_float("0.995"), 0.995)
        self.assertIsNone(_parse_float("H16"))

    def test_visual_expression_evaluator(self):
        expr, n = _tokenize_visual_expr([(1, "π"), (2, "×"), (3, "("), (4, 11), (5, "+"), (6, 2), (7, "+"), (8, 1.3), (9, ")")])
        self.assertGreaterEqual(n, 3)
        val = _safe_eval_math(expr)
        self.assertAlmostEqual(val, math.pi * 14.3, places=3)

        expr2, n2 = _tokenize_visual_expr([(1, "안전벽"), (2, 0.5), (3, "×"), (4, "2²")])
        self.assertEqual(n2, 2)
        self.assertAlmostEqual(_safe_eval_math(expr2), 2.0, places=3)

    def test_group_cell_coords(self):
        coords = [(r, c) for r in range(4, 13) for c in (17, 18)]
        self.assertEqual(_group_cell_coords(coords), "Q4:R12 (18셀)")
        self.assertEqual(_group_cell_coords([(10, 5)]), "E10")

    def test_cad_svg_and_geometry_if_cached(self):
        dxfs = glob.glob(r"E:\#Project\15_수량산출서검토\.qto_cache\dxf_converted\*06-084*.dxf")
        if dxfs:
            svg = render_dxf_region_svg(dxfs[0], center_x=1344750.0, center_y=-154450.0, half_w=7000.0, half_h=3500.0, highlight_y=-154450.0, highlight_label="LS-90X90X10")
            self.assertIn("<svg", svg)
            self.assertIn("LS-90x90x10", svg)
            geom = extract_dxf_geometry_summary(dxfs[0])
            self.assertIn("dimensions_top", geom)
            self.assertGreater(len(geom["dimensions_top"]), 0)

    def test_updater_semver_comparison(self):
        self.assertTrue(is_newer_version("2.2.0", "2.1.0"))
        self.assertTrue(is_newer_version("v2.1.1", "2.1.0"))
        self.assertTrue(is_newer_version("3.0.0", "2.9.9"))
        self.assertFalse(is_newer_version("2.1.0", "2.1.0"))
        self.assertFalse(is_newer_version("2.0.9", "2.1.0"))

    def test_merge_review_decisions_preserves_comments(self):
        i1 = AuditIssue("EX-0001", "확정오류", "EXCEL", "숨김행·열합산", "a.xlsx", "", "집계", "I10", "토공", 10, 8, -2, "m3", "=SUM", "근거", "지시", status="수정요청", assignee="김과장", comment="[김과장] 확인함", updated_by="김과장", updated_at="12-03 10:00")
        rep = ReviewReport(".", "test", ["common_ks"], issues=[i1])
        incoming = {
            "issues": [{
                "issue_id": "EX-0001", "file_name": "a.xlsx", "sheet_or_drawing": "집계", "location": "I10", "category": "숨김행·열합산",
                "accepted": True, "status": "반영완료", "assignee": "이대리", "comment": "수정 반영 완료했습니다",
                "updated_by": "이대리", "updated_at": "12-03 11:30",
            }]
        }
        upd, cmt = merge_review_decisions(rep, incoming)
        self.assertEqual(upd, 1)
        self.assertEqual(cmt, 1)
        self.assertEqual(rep.issues[0].status, "반영완료")
        self.assertIn("[김과장] 확인함", rep.issues[0].comment)
        self.assertIn("[이대리] 수정 반영 완료했습니다", rep.issues[0].comment)

    def test_ai_resolve_model_defaults_when_blank_or_switched(self):
        self.assertEqual(resolve_model("gemini", ""), "gemini-2.5-flash")
        self.assertEqual(resolve_model("openai", ""), "gpt-4o-mini")
        self.assertEqual(resolve_model("ollama", ""), "qwen2.5:7b")
        # Switching provider resets stale foreign model automatically
        self.assertEqual(resolve_model("openai", "gemini-2.5-flash"), "gpt-4o-mini")
        self.assertEqual(resolve_model("gemini", "gpt-4o-mini"), "gemini-2.5-flash")
        self.assertEqual(resolve_model("gemini", "gemini-2.5-pro"), "gemini-2.5-pro")

    def test_normalize_github_repo(self):
        self.assertEqual(_normalize_github_repo("https://github.com/user/my-repo.git"), "user/my-repo")
        self.assertEqual(_normalize_github_repo("user/my-repo/"), "user/my-repo")

    def test_custom_rule_pack_auto_id_and_delete(self):
        out_path = save_custom_rule_pack("", {
            "pack_name": "테스트 옹벽 체크",
            "companion_checks": [{"trigger_keywords": ["옹벽"], "expected_keywords": ["배수공"], "message": "테스트"}],
        })
        pack_id = os.path.splitext(os.path.basename(out_path))[0]
        try:
            self.assertTrue(pack_id.startswith("pack_custom_"))
            self.assertTrue(os.path.isfile(out_path))
            self.assertTrue(delete_custom_rule_pack(pack_id))
            self.assertFalse(os.path.exists(out_path))
        finally:
            if os.path.exists(out_path):
                os.remove(out_path)
        with self.assertRaises(ValueError):
            delete_custom_rule_pack("pack_bridge")

    def test_excel_preview_location_parser(self):
        self.assertEqual(parse_location_cells("I45"), [(45, 9)])
        self.assertEqual(parse_location_cells("H12 / H28"), [(12, 8), (28, 8)])
        rng = parse_location_cells("Q4:R6 (6셀)")
        self.assertEqual(len(rng), 6)
        self.assertIn((4, 17), rng)
        self.assertIn((6, 18), rng)
        self.assertEqual(parse_location_cells("15행"), [(15, 1)])

    def test_revision_order_excel_has_zero_live_formula_corruption(self):
        import tempfile, zipfile
        from qto_reviewer.exporter import export_revision_order_excel

        bad_issue = AuditIssue(
            "EX-0001", "확정오류", "EXCEL", "외부링크불일치",
            "test.xlsx", "", "집계표", "I40", "항목\x00\x0b\x1f테스트",
            10.0, float("nan"), -2.0, "m3",
            "='[76]수직구 가시설집계'!I40",
            "=SUM(F5:F18) 근거", "=수정지시",
        )
        rep = ReviewReport(".", "test_proj", ["common_ks"], issues=[bad_issue])
        with tempfile.TemporaryDirectory() as td:
            out_p = os.path.join(td, "수정지시서_test.xlsx")
            export_revision_order_excel(rep, out_p)
            with zipfile.ZipFile(out_p) as zf:
                s2 = zf.read("xl/worksheets/sheet2.xml").decode("utf-8")
            self.assertNotIn("<f>", s2)
            self.assertNotIn("<f ", s2)
            import openpyxl
            wb = openpyxl.load_workbook(out_p, data_only=False)
            ws = wb["수정지시서(검토의견서)"]
            self.assertEqual(ws.cell(4, 14).data_type, "s")
            self.assertEqual(ws.cell(4, 14).value, "='[76]수직구 가시설집계'!I40")
            self.assertEqual(ws.cell(4, 9).value, "항목테스트")
            wb.close()

    def test_deep_audit_sum_omission_hardcoding_and_unit_scale(self):
        import openpyxl
        from qto_reviewer.excel_auditor import ExcelAuditor
        from qto_reviewer.models import ScopeConfig

        wb_f = openpyxl.Workbook()
        ws_f = wb_f.active
        ws_f.title = "수량집계표"
        wb_v = openpyxl.Workbook()
        ws_v = wb_v.active
        ws_v.title = "수량집계표"

        # Header
        for ws in (ws_f, ws_v):
            ws.append(["공종", "규격", "단위", "수량"])

        # Rows 2..11: formula column with 1 hardcoded overwrite at row 6 + SUM at row 12 missing row 11
        for i in range(2, 12):
            lbl = f"부재{i-1}"
            ws_f.cell(i, 1, lbl)
            ws_v.cell(i, 1, lbl)
            ws_f.cell(i, 3, "㎥")
            ws_v.cell(i, 3, "㎥")
            if i == 6:
                ws_f.cell(i, 4, 55.5)  # hardcoded overwrite!
                ws_v.cell(i, 4, 55.5)
            else:
                ws_f.cell(i, 4, f"=10*{i}")
                ws_v.cell(i, 4, 10.0 * i)
        ws_f.cell(12, 1, "합계")
        ws_v.cell(12, 1, "합계")
        ws_f.cell(12, 3, "㎥")
        ws_v.cell(12, 3, "㎥")
        ws_f.cell(12, 4, "=SUM(D2:D10)")  # omits adjacent D11!
        ws_v.cell(12, 4, 495.5)

        # Row 14: 1000x unit-scale suspect (kg typed into ton column)
        for ws in (ws_f, ws_v):
            ws.cell(14, 1, "이형철근 H16")
            ws.cell(14, 3, "ton")
            ws.cell(14, 4, 12500.0)

        auditor = ExcelAuditor(ScopeConfig())
        issues, _, _ = auditor.audit_workbooks(
            {"sample_struct.xlsx": wb_f},
            {"sample_struct.xlsx": wb_v},
            {"sample_struct.xlsx": "sample_struct.xlsx"},
        )
        cats = {it.category for it in issues}
        self.assertIn("SUM범위누락", cats)
        self.assertIn("수식열하드코딩", cats)
        self.assertIn("단위혼용의심", cats)

    def test_quantity_analyzer_per_trade_and_outlier_detection(self):
        import openpyxl
        from qto_reviewer.models import ScopeConfig
        from qto_reviewer.quantity_analyzer import QuantityAnalyzer

        wb_s_f = openpyxl.Workbook()
        ws = wb_s_f.active
        ws.title = "수량집계표"
        ws.append(["공종", "규격", "단위", "합계"])
        ws.append(["철근콘크리트", "25-27-15", "㎥", 100.0])
        ws.append(["거푸집", "유로폼", "㎡", 250.0])
        ws_r = wb_s_f.create_sheet("철근집계표")
        ws_r.append(["직경", "단위", "계"])
        ws_r.append(["H16", "ton", 60.0])  # 600 kg/m3 -> extreme rebar ratio outlier!

        wb_e_f = openpyxl.Workbook()
        wse = wb_e_f.active
        wse.title = "토공집계표"
        wse.append(["공종", "규격", "단위", "합계"])
        wse.append(["터파기", "토사", "㎥", 1000.0])
        wse.append(["되메우기", "토사", "㎥", 200.0])  # only 20% -> earthwork balance flag!

        qa = QuantityAnalyzer(ScopeConfig())
        analysis, ratios, q_issues = qa.analyze(
            {"01_구조물공.xlsx": wb_s_f, "02_토공.xlsx": wb_e_f},
            {"01_구조물공.xlsx": wb_s_f, "02_토공.xlsx": wb_e_f},
            {"01_구조물공.xlsx": "01_구조물공.xlsx", "02_토공.xlsx": "02_토공.xlsx"},
            ".",
        )
        self.assertEqual(analysis["totals"]["concrete_m3"], 100.0)
        self.assertEqual(analysis["totals"]["rebar_ton"], 60.0)
        self.assertEqual(analysis["totals"]["rebar_ratio_kg_m3"], 600.0)
        self.assertTrue(any(a["category"] == "철근비 이상치" for a in analysis["anomalies"]))
        self.assertTrue(any(a["category"] == "토공 수지 불균형" for a in analysis["anomalies"]))
        self.assertTrue(any(i.category == "공종물량이상치" for i in q_issues))

    def test_ai_client_retries_and_falls_back_on_503(self):
        import urllib.error
        from unittest.mock import patch
        from qto_reviewer.ai_client import AIClient, _score_gemini_model

        called_models = []

        def fake_call(self_c, prov, model, api_key, base_url, sp, up, timeout):
            called_models.append(model)
            if model == "gemini-2.5-flash":
                raise urllib.error.HTTPError("https://example.com", 503, "Service Unavailable", {}, None)
            return "정상 응답(실시간 최신 모델)"

        live_mock = [
            {"id": "gemini-3.0-flash", "label": "Gemini 3.0 Flash"},
            {"id": "gemini-2.5-flash", "label": "Gemini 2.5 Flash"},
        ]
        client = AIClient({"provider": "gemini", "api_key": "dummy-key", "model": "gemini-2.5-flash"})
        with patch.object(AIClient, "_call_once", fake_call), \
             patch.object(AIClient, "list_available_models", return_value=live_mock), \
             patch("qto_reviewer.ai_client.time.sleep", return_value=None):
            out = client.generate_text("sys", "usr")
        self.assertEqual(out, "정상 응답(실시간 최신 모델)")
        self.assertEqual(client.last_used_model, "gemini-3.0-flash")
        self.assertEqual(called_models, ["gemini-2.5-flash", "gemini-2.5-flash", "gemini-3.0-flash"])
        # Verify stable GA ranks above preview and non-standard codenames are rejected
        from qto_reviewer.ai_client import _GEMINI_STANDARD_RE
        self.assertGreater(_score_gemini_model("gemini-3.0-flash"), _score_gemini_model("gemini-2.5-flash"))
        self.assertGreater(_score_gemini_model("gemini-2.5-flash"), _score_gemini_model("gemini-3.0-flash-preview"))
        self.assertTrue(_GEMINI_STANDARD_RE.match("gemini-2.5-flash"))
        self.assertTrue(_GEMINI_STANDARD_RE.match("gemini-2.5-flash-lite"))
        self.assertTrue(_GEMINI_STANDARD_RE.match("gemini-2.5-pro"))
        self.assertIsNone(_GEMINI_STANDARD_RE.match("gemini-neon"))
        self.assertIsNone(_GEMINI_STANDARD_RE.match("gemini-2.5-flash-image"))

        # Verify explicit model test_connection NEVER silently falls back and reports the exact selected model on error
        def always_404(self_c, prov, model, api_key, base_url, sp, up, timeout):
            raise urllib.error.HTTPError("https://example.com", 404, "Not Found", {}, None)

        c2 = AIClient({"provider": "gemini", "api_key": "dummy-key", "model": "gemini-3.0-flash-preview"})
        with patch.object(AIClient, "_call_once", always_404), \
             patch.object(AIClient, "list_available_models", return_value=live_mock):
            with self.assertRaises(RuntimeError) as ctx:
                c2.test_connection()
        self.assertIn("gemini-3.0-flash-preview", str(ctx.exception))
        self.assertNotIn("gemini-3.0-flash)", str(ctx.exception))

    def test_cad_design_notes_and_bom_passed_to_ai_deep_review(self):
        from unittest.mock import patch
        from qto_reviewer.ai_client import AIClient
        from qto_reviewer.cad_engine import _extract_cad_design_notes

        sample_texts = [
            (0.0, 100.0, "1. 콘크리트 설계기준강도 : fck=27MPa (25-27-15)", 150.0),
            (0.0, 80.0, "2. 철근 강종 : SD500 (D13~D25), 피복두께 75mm 적용", 150.0),
            (0.0, 60.0, "3. 강재 규격 : SM355A / 신축이음 및 교량받침 시공", 150.0),
        ]
        dn = _extract_cad_design_notes("S-01.dwg", sample_texts)
        self.assertIn("SD500", dn["rebar_grades"])
        self.assertIn("SM355A", dn["steel_grades"])
        self.assertTrue(any("27" in s for s in dn["concrete_specs"]))
        self.assertGreaterEqual(len(dn["notes"]), 2)

        captured = {}
        def fake_gen(self_c, sp, up, timeout=60):
            captured["up"] = up
            return "감리 소견 테스트"

        qa = {
            "totals": {"concrete_m3": 100.0, "rebar_ton": 12.0},
            "trades": [{"trade": "구조물공", "concrete_m3": 100.0, "line_items": [{"item": "철근콘크리트 25-27-15", "qty": 100.0, "unit": "m3"}]}],
            "cad_notes": dn,
            "anomalies": [],
        }
        with patch.object(AIClient, "generate_text", fake_gen):
            res = AIClient({"provider": "gemini", "api_key": "k"}).deep_engineering_review("proj", qa, {})
        self.assertEqual(res, "감리 소견 테스트")
        self.assertIn("철근콘크리트 25-27-15", captured["up"])
        self.assertIn("SD500", captured["up"])
        self.assertIn("SM355A", captured["up"])

    def test_cache_clear_deletes_only_whitelisted_temp_dirs(self):
        import tempfile
        from unittest.mock import patch
        import qto_reviewer.web_app as wa

        with tempfile.TemporaryDirectory() as td:
            dxf_d = os.path.join(td, "dxf_converted")
            xls_d = os.path.join(td, "xls_converted")
            up_d = os.path.join(td, "uploads", "sub1")
            os.makedirs(dxf_d)
            os.makedirs(xls_d)
            os.makedirs(up_d)
            for fp, data in (
                (os.path.join(dxf_d, "a.dxf"), b"x" * 2048),
                (os.path.join(xls_d, "b.xlsx"), b"y" * 1024),
                (os.path.join(up_d, "c.xlsx"), b"z" * 512),
                (os.path.join(td, "review_history.db"), b"DB"),
                (os.path.join(td, "ai_settings.json"), b"{}"),
            ):
                with open(fp, "wb") as f:
                    f.write(data)
            db_f = os.path.join(td, "review_history.db")
            ai_f = os.path.join(td, "ai_settings.json")

            with patch.object(wa, "CACHE_ROOT", td), patch.object(wa, "UPLOAD_ROOT", os.path.join(td, "uploads")):
                st_before = wa._get_cache_status()
                self.assertEqual(st_before["total_files"], 3)
                res = wa._clear_cache_targets(["dxf", "xls", "uploads"])
                self.assertTrue(res["ok"])
                self.assertEqual(res["removed_files"], 3)
                self.assertEqual(res["status"]["total_files"], 0)
            self.assertTrue(os.path.exists(db_f))
            self.assertTrue(os.path.exists(ai_f))

    def test_rereview_diff_engine_normalization_row_shift_and_inheritance(self):
        from qto_reviewer.models import AuditIssue, ReviewReport
        from qto_reviewer.workflow_tools import compare_reports, normalize_filename_for_match

        self.assertEqual(
            normalize_filename_for_match("토공수량_v1.xlsx"),
            normalize_filename_for_match("토공수량_v2_수정_20260315.xlsx"),
        )
        baseline = ReviewReport(
            project_dir="/tmp/p1", project_name="샘플A_1차", rule_packs=["common_ks"],
            issues=[
                # 1. Resolved in rev2
                AuditIssue("EX-1", "확정오류", "EXCEL", "수식에러", "구조물_v1.xlsx", "", "집계", "E10", "콘크리트", "#REF!", 0, "", "m3", "=A1", "에러", "수정", status="수정요청", assignee="김과장"),
                # 2. Persisted with row shift + versioned filename
                AuditIssue("EX-2", "확정오류", "EXCEL", "숨김행·열합산", "토공수량_v1.xlsx", "", "토공집계", "I186", "절토량", 120.0, 100.0, -20.0, "m3", "=SUM(I10:I185)", "숨김행포함", "제외요망", status="수정요청", assignee="이대리", comment="설계사 확인중"),
                # 3. Persisted & previously dismissed -> should inherit '제외'
                AuditIssue("EX-3", "검토필요", "EXCEL", "정수단위소수표기", "토공수량_v1.xlsx", "", "부대공", "G22", "맨홀", 1.5, 2, 0.5, "개소", "", "소수", "확인", accepted=False, status="제외", comment="분할시공 정상"),
            ],
            quantity_analysis={"totals": {"concrete_m3": 1000.0, "rebar_ton": 120.0, "formwork_m2": 2500.0, "earthwork_m3": 5000.0}},
        )
        current = ReviewReport(
            project_dir="/tmp/p2", project_name="샘플A_2차", rule_packs=["common_ks"],
            issues=[
                # Matched to EX-2 via row-shift fuzzy match (I186 -> I189, v1 -> v2_수정)
                AuditIssue("EX-10", "확정오류", "EXCEL", "숨김행·열합산", "토공수량_v2_수정.xlsx", "", "토공집계", "I189", "절토량", 120.0, 100.0, -20.0, "m3", "=SUM(I10:I188)", "숨김행포함", "제외요망"),
                # Matched to EX-3 -> inherit 제외
                AuditIssue("EX-11", "검토필요", "EXCEL", "정수단위소수표기", "토공수량_v2_수정.xlsx", "", "부대공", "G22", "맨홀", 1.5, 2, 0.5, "개소", "", "소수", "확인"),
                # Newly introduced issue
                AuditIssue("EX-12", "확정오류", "CAD", "CAD단위중량오기", "배근도_rev2.dwg", "", "철근표", "H13", "H13", 0.900, 0.995, 0.095, "ton", "", "단위중량오기", "KS적용"),
            ],
            quantity_analysis={"totals": {"concrete_m3": 980.0, "rebar_ton": 115.0, "formwork_m2": 2500.0, "earthwork_m3": 5000.0}},
        )
        diff = compare_reports(current, baseline.to_dict(), inherit_decisions=True)
        self.assertEqual(diff["counts"]["해결됨"], 1)
        self.assertEqual(diff["counts"]["미반영"], 1)
        self.assertEqual(diff["counts"]["제외승계"], 1)
        self.assertEqual(diff["counts"]["신규"], 1)
        self.assertEqual(len(diff["resolved_issues"]), 1)
        self.assertEqual(current.issues[0].assignee, "이대리")
        self.assertIn("설계사 확인중", current.issues[0].comment)
        self.assertEqual(current.issues[1].status, "제외")
        self.assertFalse(current.issues[1].accepted)
        self.assertEqual(current.issues[2].meta.get("diff_status"), "신규")
        conc_delta = next(q for q in diff["quantity_deltas"] if q["key"] == "concrete_m3")
        self.assertEqual(conc_delta["delta"], -20.0)

    def test_ignore_patterns_memory_and_export_scope_and_grouped_sheet(self):
        import tempfile
        import openpyxl
        from qto_reviewer.models import AuditIssue, ReviewReport
        from qto_reviewer.workflow_tools import (
            add_ignore_pattern,
            apply_ignore_patterns_to_report,
            delete_ignore_pattern,
            filter_issues_by_scope,
            is_core_issue,
            load_ignore_patterns,
        )
        from qto_reviewer.exporter import export_revision_order_excel

        with tempfile.TemporaryDirectory() as td:
            i_req = AuditIssue("A-1", "확정오류", "CAD", "CAD단위중량오기", "도면1.dwg", "", "재료표", "H13", "H13 철근", 0.9, 0.995, 0.095, "ton", "", "오기", "수정", status="수정요청")
            i_done = AuditIssue("A-2", "확정오류", "CAD", "CAD단위중량오기", "도면2.dwg", "", "재료표", "H13", "H13 철근", 0.9, 0.995, 0.095, "ton", "", "오기", "수정", status="반영완료")
            i_det = AuditIssue("A-3", "검토필요", "EXCEL", "정수단위소수표기", "산출_v1.xlsx", "", "집계", "D5", "가설재", 1.5, 2, 0.5, "개소", "", "소수", "확인", status="검토중")

            self.assertTrue(is_core_issue(i_req))
            self.assertFalse(is_core_issue(i_det))

            # Save project ignore rule for i_det and verify auto-apply on revised filename
            rule = add_ignore_pattern(td, i_det.to_dict(), project_name="샘플프로젝트", scope="project", reason="정상 반올림", created_by="테스터")
            self.assertEqual(len(load_ignore_patterns(td)), 1)

            rep = ReviewReport(project_dir=td, project_name="샘플프로젝트_v2", rule_packs=["common_ks"], issues=[i_req, i_done, i_det])
            cnt = apply_ignore_patterns_to_report(rep, td)
            self.assertEqual(cnt, 1)
            self.assertEqual(i_det.status, "제외")
            self.assertFalse(i_det.accepted)
            self.assertTrue(i_det.meta.get("auto_ignored"))

            # Verify export scopes
            self.assertEqual(len(filter_issues_by_scope(rep.issues, "requested_only")), 1)
            self.assertEqual(len(filter_issues_by_scope(rep.issues, "accepted")), 2)
            self.assertEqual(len(filter_issues_by_scope(rep.issues, "all")), 3)

            # Verify Excel export with requested_only scope AND 유형별_묶음요약 sheet
            out_xlsx = os.path.join(td, "order_req.xlsx")
            export_revision_order_excel(rep, out_xlsx, scope="requested_only")
            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            self.assertIn("유형별_묶음요약", wb.sheetnames)
            self.assertEqual(wb["수정지시서(검토의견서)"].cell(4, 2).value, "A-1")
            self.assertIsNone(wb["수정지시서(검토의견서)"].cell(5, 2).value)
            self.assertEqual(wb["유형별_묶음요약"].cell(4, 5).value, 1)
            wb.close()

            self.assertTrue(delete_ignore_pattern(td, rule["id"]))
            self.assertEqual(len(load_ignore_patterns(td)), 0)

    def test_cause_grouping_aggregates_concrete_spec_and_grade_with_embedded_quantities(self):
        from qto_reviewer.models import AuditIssue
        from qto_reviewer.workflow_tools import summarize_issue_groups

        issues = [
            AuditIssue("R-1", "확정오류", "CROSS-FILE", "레미콘규격불일치", "총괄.xlsx", "", "자재집계", "D10", "레미콘", "25-27-15 (12.345)", "25-27-12 (12.345)", 0, "㎥", "", "오집계", "수정"),
            AuditIssue("R-2", "확정오류", "CROSS-FILE", "레미콘규격불일치", "총괄.xlsx", "", "자재집계", "D18", "레미콘", "25-27-15 (98.765)", "25-27-12 (98.765)", 0, "㎥", "", "오집계", "수정"),
            AuditIssue("R-3", "확정오류", "CROSS-FILE", "레미콘규격불일치", "총괄2.xlsx", "", "자재집계", "E4", "레미콘", "25-24-15 (33.1)", "25-24-12 (33.1)", 0, "㎥", "", "오집계", "수정"),
            AuditIssue("G-1", "확정오류", "EXCEL", "품셈등급불일치", "구조.xlsx", "", "집계", "G5", "철근", "집계표:보통 (4.12)", "산출근거:복잡", "", "ton", "", "불일치", "수정"),
            AuditIssue("G-2", "확정오류", "EXCEL", "품셈등급불일치", "구조.xlsx", "", "집계", "G9", "철근", "집계표:보통 (19.8)", "산출근거:복잡", "", "ton", "", "불일치", "수정"),
            AuditIssue("H-1", "확정오류", "EXCEL", "숨김행·열합산", "토공1.xlsx", "", "집계", "I10", "토공", 100, 80, -20, "m3", "", "숨김", "수정"),
            AuditIssue("H-2", "확정오류", "EXCEL", "숨김행·열합산", "토공2.xlsx", "", "집계", "I12", "토공", 50, 40, -10, "m3", "", "숨김", "수정"),
        ]
        groups = summarize_issue_groups(issues)
        by_label = {g["label"]: g["count"] for g in groups}
        self.assertEqual(by_label.get("레미콘규격불일치 (25-27-15 → 25-27-12)"), 2)
        self.assertEqual(by_label.get("레미콘규격불일치 (25-24-15 → 25-24-12)"), 1)
        self.assertEqual(by_label.get("품셈등급불일치 (보통 → 복잡)"), 2)
        self.assertEqual(by_label.get("숨김행·열합산"), 2)

    def test_ks_d35_d38_d41_and_cad_mismatch_helper(self):
        from qto_reviewer.cross_auditor import load_rule_pack
        from qto_reviewer.cad_engine import is_cad_unit_weight_mismatch

        ks = load_rule_pack("common_ks")
        rebar = ks["ks_rebar_unit_weight_kg_per_m"]
        self.assertAlmostEqual(rebar["35"], 7.510, places=3)
        self.assertAlmostEqual(rebar["38"], 8.950, places=3)
        self.assertAlmostEqual(rebar["41"], 10.500, places=3)
        self.assertTrue(is_cad_unit_weight_mismatch("REBAR", 7.990, 7.510))
        self.assertFalse(is_cad_unit_weight_mismatch("REBAR", 7.510, 7.510))
        self.assertFalse(is_cad_unit_weight_mismatch("REBAR", None, 7.510))

    def test_fast_xlsx_shift_formula_cross_sheet_and_quotes(self):
        from qto_reviewer.fast_xlsx import _shift_formula

        self.assertEqual(_shift_formula("=산출근거!C5+D5", 2, 1), "=산출근거!D7+E7")
        self.assertEqual(_shift_formula("='교대 A1'!$D10*2", 3, 2), "='교대 A1'!$D13*2")
        self.assertEqual(_shift_formula("=SUM(A1:A10)", 1, 0), "=SUM(A2:A11)")
        self.assertEqual(_shift_formula("=ROUND(B3,2)", 0, 1), "=ROUND(C3,2)")

    def test_excel_auditor_regex_and_zero_sum_safety(self):
        import tempfile
        import openpyxl
        from qto_reviewer.excel_auditor import (
            SAME_WB_REF_RE,
            ExcelAuditor,
            _has_round_zero,
            _tokenize_visual_expr,
        )
        from qto_reviewer.models import ScopeConfig

        m = SAME_WB_REF_RE.search("=SUM(토공!C5:C10)")
        self.assertIsNotNone(m)
        self.assertEqual(m.group(1) or m.group(2), "토공")
        self.assertTrue(_has_round_zero("=ROUND(SUM(A1:A5), 0)"))
        self.assertFalse(_has_round_zero("=ROUND(SUM(A1:A5), 2)"))
        expr_pi, _ = _tokenize_visual_expr([(1, "2π*1.5")])
        expr_x, _ = _tokenize_visual_expr([(1, "0.5x1.2")])
        self.assertIn("2*3.14159", expr_pi or "")
        self.assertIn("*", expr_x or "")

        # CHECK 5A with raw_s == 0 must not raise ZeroDivisionError
        wb_f = openpyxl.Workbook()
        ws_f = wb_f.active
        ws_f.title = "집계표"
        wb_v = openpyxl.Workbook()
        ws_v = wb_v.active
        ws_v.title = "집계표"
        for ws in (ws_f, ws_v):
            ws.append(["품명", "수량"])
            ws.append(["항목A", 10])
            ws.append(["항목B", -10])
            ws.append(["항목C", 5])
        ws_f["A5"] = "합계"
        ws_v["A5"] = "합계"
        ws_f["B5"] = "=SUM(B2:B3)"
        ws_v["B5"] = 0
        aud = ExcelAuditor(ScopeConfig())
        issues, _, _ = aud.audit_workbooks(
            {"zero_sum.xlsx": wb_f},
            {"zero_sum.xlsx": wb_v},
            {"zero_sum.xlsx": "zero_sum.xlsx"},
        )
        self.assertIsInstance(issues, list)

    def test_excel_loader_folder_and_revision_safety(self):
        from qto_reviewer.excel_loader import _select_latest_revisions, _should_skip_path
        from qto_reviewer.models import ScopeConfig

        cfg = ScopeConfig()
        self.assertIsNone(_should_skip_path(r"NewFolder\수량.xlsx", "수량.xlsx", cfg))
        self.assertIsNone(_should_skip_path(r"지장물이전\수량.xlsx", "수량.xlsx", cfg))
        self.assertIsNone(_should_skip_path(r"Hold_Check\수량.xlsx", "수량.xlsx", cfg))
        self.assertIsNotNone(_should_skip_path(r"old\수량.xlsx", "수량.xlsx", cfg))
        self.assertIsNotNone(_should_skip_path(r"이전버전\수량.xlsx", "수량.xlsx", cfg))

        kept, skipped = _select_latest_revisions([
            r"C:\P\154kV1.xlsx",
            r"C:\P\154kV2.xlsx",
            r"C:\P\교량.xlsx",
            r"C:\P\교량_v2.xlsx",
        ])
        self.assertIn(r"C:\P\154kV1.xlsx", kept)
        self.assertIn(r"C:\P\154kV2.xlsx", kept)
        self.assertIn(r"C:\P\교량_v2.xlsx", kept)
        self.assertNotIn(r"C:\P\교량.xlsx", kept)
        self.assertEqual(len(skipped), 1)

    def test_cad_text_cleaning_steel_norm_and_exploded_dims(self):
        import tempfile
        from qto_reviewer.cad_engine import _clean_dxf_text, _normalize_steel_spec
        from qto_reviewer.cad_geometry import extract_dxf_geometry_summary

        self.assertEqual(_clean_dxf_text(r"\L철근표\l %%P0.5 \U+220510"), "철근표 ±0.5 ∅10")
        self.assertIn("2", _clean_dxf_text(r"m\S2^;"))
        self.assertEqual(_normalize_steel_spec("형강 H-300x300x10x15"), "H-300X300X10X15")

        # Minimal DXF containing exploded dimension TEXTs (1,200 / 2500 / 1.5)
        dxf_txt = "\n".join([
            "0", "SECTION", "2", "ENTITIES",
            "0", "TEXT", "8", "DIM", "10", "0", "20", "0", "1", "1,200",
            "0", "TEXT", "8", "DIM", "10", "10", "20", "0", "1", "2500",
            "0", "TEXT", "8", "DIM", "10", "20", "20", "0", "1", "1.5",
            "0", "ENDSEC", "0", "EOF",
        ])
        with tempfile.TemporaryDirectory() as td:
            dxf_p = os.path.join(td, "dims.dxf")
            with open(dxf_p, "w", encoding="utf-8") as fp:
                fp.write(dxf_txt)
            g = extract_dxf_geometry_summary(dxf_p)
            dim_vals = {d["value"] for d in g.get("dimensions_top", [])}
            self.assertTrue({"1,200", "2500", "1.5"}.issubset(dim_vals))

    def test_workflow_and_rule_builder_hardening(self):
        from qto_reviewer.models import AuditIssue, ReviewReport
        from qto_reviewer.rule_builder import delete_custom_rule_pack, save_custom_rule_pack
        from qto_reviewer.workflow_tools import (
            compare_reports,
            normalize_filename_for_match,
            normalize_project_key,
        )

        self.assertEqual(normalize_project_key("01.교량공_v2"), "01.교량공")
        self.assertNotEqual(normalize_filename_for_match("Pier1.xlsx"), normalize_filename_for_match("Pier2.xlsx"))
        with self.assertRaises(ValueError):
            delete_custom_rule_pack("Common_KS")
        with self.assertRaises(ValueError):
            delete_custom_rule_pack("Pack_Bridge")
        with self.assertRaises(ValueError):
            save_custom_rule_pack("pack_bad", {"pack_name": ""})
        saved_p = save_custom_rule_pack("Pack_Bridge", {"pack_name": "임시테스트", "companion_checks": []})
        try:
            self.assertNotEqual(os.path.basename(saved_p).lower(), "pack_bridge.json")
        finally:
            if os.path.exists(saved_p):
                os.remove(saved_p)

        # compare_reports: excavation_m3 delta + excluded baseline item not counted as resolved
        base = ReviewReport(
            project_dir="d1",
            project_name="P_v1",
            rule_packs=["common_ks"],
            issues=[
                AuditIssue("I-1", "확정오류", "EXCEL", "수식에러", "a.xlsx", "", "S1", "C5", "A", "#REF!", "", "", "", "", "err", "fix", status="수정요청"),
                AuditIssue("I-2", "검토필요", "EXCEL", "단위혼용의심", "a.xlsx", "", "S1", "C9", "B", "1", "2", "", "", "", "warn", "chk", status="제외", accepted=False),
            ],
            quantity_analysis={"totals": {"excavation_m3": 100.0}},
        )
        cur = ReviewReport(
            project_dir="d2",
            project_name="P_v2",
            rule_packs=["common_ks"],
            issues=[],
            quantity_analysis={"totals": {"excavation_m3": 125.0}},
        )
        diff = compare_reports(cur, base.to_dict(), inherit_decisions=True)
        self.assertEqual(diff["counts"]["해결됨"], 1)
        self.assertEqual(diff["resolved_rate_pct"], 100.0)
        exc_delta = next(q for q in diff["quantity_deltas"] if q["key"] == "excavation_m3")
        self.assertEqual(exc_delta["delta"], 25.0)

    def test_updater_semver_prerelease_and_url_guard(self):
        from qto_reviewer.updater import _is_allowed_update_url, is_newer_version, load_update_config, parse_semver

        cfg = load_update_config()
        self.assertTrue(is_newer_version("2.7.2", "2.7.2-rc1"))
        self.assertFalse(is_newer_version("2.7.2-rc1", "2.7.2"))
        self.assertLess(parse_semver("2.7.2"), parse_semver("2.10.0"))
        ok_gh, _ = _is_allowed_update_url("https://github.com/HOOHOON/QTO-Reviewer/releases/download/v2.7.2/QTO.zip", cfg)
        ok_evil, _ = _is_allowed_update_url("https://evil.example.com/payload.zip", cfg)
        self.assertTrue(ok_gh)
        self.assertFalse(ok_evil)

    def test_web_isolation_history_clear_csrf_zipslip_preview_and_f1_help(self):
        import io
        import json
        import sqlite3
        import tempfile
        import threading
        import urllib.error
        import urllib.request
        import zipfile
        from http.server import ThreadingHTTPServer
        import openpyxl
        import qto_reviewer.web_app as wa
        from qto_reviewer.excel_preview import clear_preview_cache, extract_excel_preview

        # 1) Drive-relative Zip-Slip must be blocked
        with tempfile.TemporaryDirectory() as td:
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w") as zf:
                zf.writestr("C:evil.xlsx", b"bad")
                zf.writestr("safe/ok.txt", b"ok")
            wa._safe_extract_zip(buf.getvalue(), td)
            self.assertFalse(os.path.exists(os.path.join(td, "C:evil.xlsx")))
            self.assertTrue(os.path.exists(os.path.join(td, "safe", "ok.txt")))

            # 2) Preview cache invalidates on file replacement + clear_preview_cache()
            xl = os.path.join(td, "live.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "S1"
            ws["A1"] = "OLD_VAL"
            wb.save(xl)
            wb.close()
            p1 = extract_excel_preview(xl, "S1", "A1")
            self.assertEqual(p1["focus_cell"]["val"], "OLD_VAL")

            wb2 = openpyxl.Workbook()
            ws2 = wb2.active
            ws2.title = "S1"
            ws2["A1"] = "NEW_CORRECTED_VAL"
            wb2.save(xl)
            wb2.close()
            clear_preview_cache()
            p2 = extract_excel_preview(xl, "S1", "A1")
            self.assertEqual(p2["focus_cell"]["val"], "NEW_CORRECTED_VAL")

            # 3) Live HTTP test for F1 help UI, CSRF guard, session_clear, and history_clear_all
            tmp_db = os.path.join(td, "test_hist.db")
            conn = sqlite3.connect(tmp_db)
            conn.execute("CREATE TABLE runs (id INTEGER PRIMARY KEY AUTOINCREMENT, created_at REAL, project_name TEXT, issue_count INTEGER, report_json TEXT)")
            conn.execute("INSERT INTO runs (created_at, project_name, issue_count, report_json) VALUES (1, 'P1', 0, '{}')")
            conn.commit()
            conn.close()

            orig_db = wa.HISTORY_DB
            wa.HISTORY_DB = tmp_db
            srv = ThreadingHTTPServer(("127.0.0.1", 0), wa.WorkbenchHandler)
            port = srv.server_address[1]
            th = threading.Thread(target=srv.serve_forever, daemon=True)
            th.start()
            try:
                base = f"http://127.0.0.1:{port}"
                html_text = urllib.request.urlopen(base + "/", timeout=5).read().decode("utf-8")
                self.assertIn('id="f1HelpModal"', html_text)
                self.assertIn('id="f1FloatCue"', html_text)
                self.assertIn('id="historyModal"', html_text)
                self.assertIn('data-help="run_btn"', html_text)
                self.assertIn("resetWorkbenchForNewRun", html_text)

                # CSRF Origin guard blocks foreign Origin
                bad_req = urllib.request.Request(
                    base + "/api/session_clear",
                    data=b"{}",
                    headers={"Content-Type": "application/json", "Origin": "https://evil.example"},
                    method="POST",
                )
                with self.assertRaises(urllib.error.HTTPError) as ctx:
                    urllib.request.urlopen(bad_req, timeout=5)
                self.assertEqual(ctx.exception.code, 403)

                # Local session_clear and history_clear_all succeed
                req_sc = urllib.request.Request(
                    base + "/api/session_clear",
                    data=b"{}",
                    headers={"Content-Type": "application/json", "X-Session-Id": "test_iso"},
                    method="POST",
                )
                res_sc = json.loads(urllib.request.urlopen(req_sc, timeout=5).read().decode("utf-8"))
                self.assertTrue(res_sc["ok"])

                req_hc = urllib.request.Request(
                    base + "/api/history_clear_all",
                    data=b"{}",
                    headers={"Content-Type": "application/json", "X-Session-Id": "test_iso"},
                    method="POST",
                )
                res_hc = json.loads(urllib.request.urlopen(req_hc, timeout=5).read().decode("utf-8"))
                self.assertTrue(res_hc["ok"])
                self.assertEqual(res_hc["deleted"], 1)

                runs_after = json.loads(urllib.request.urlopen(base + "/api/history", timeout=5).read().decode("utf-8"))["runs"]
                self.assertEqual(runs_after, [])
            finally:
                srv.shutdown()
                srv.server_close()
                wa.HISTORY_DB = orig_db

    def test_a1_a3_a5_formula_eval_multi_print_area_and_trades(self):
        import openpyxl
        from qto_reviewer.excel_auditor import _split_print_area_parts, eval_simple_excel_formula, parse_print_areas
        from qto_reviewer.quantity_analyzer import _classify_trade

        # A-3: quote-aware comma splitting for multi-range Print_Area
        parts = _split_print_area_parts("'1,2구간'!$A$1:$H$40,'1,2구간'!$A$45:$H$90")
        self.assertEqual(len(parts), 2)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "1,2구간"
        ws["A1"] = 10
        ws["A2"] = 20
        ws["A3"] = 5.456
        ws.print_area = ["'1,2구간'!$A$1:$C$10,'1,2구간'!$A$20:$C$30"]
        bounds = parse_print_areas(ws)
        self.assertEqual(len(bounds), 2)

        # A-1: local AST formula evaluation for uncached formulas
        self.assertAlmostEqual(eval_simple_excel_formula("=SUM(A1:A2)*2", ws), 60.0, places=4)
        self.assertAlmostEqual(eval_simple_excel_formula("=ROUND(A3, 2)", ws), 5.46, places=4)
        self.assertAlmostEqual(eval_simple_excel_formula("=AVERAGE(A1:A2)+5", ws), 20.0, places=4)

        # A-5: expanded trade classification
        self.assertEqual(_classify_trade("03_배수공_수량산출서.xlsx")[0], "배수공")
        self.assertEqual(_classify_trade("PHC말뚝_기초공.xlsx")[0], "기초·말뚝공")
        self.assertEqual(_classify_trade("터널_전기설비.xlsx")[0], "전기·기계설비")

    def test_b1_boq_qto_separated_mode_audit_exports_and_http_isolation(self):
        import json
        import sqlite3
        import tempfile
        import threading
        import urllib.request
        from http.server import ThreadingHTTPServer
        import openpyxl
        import qto_reviewer.web_app as wa
        from qto_reviewer.boq_auditor import classify_boq_and_qto_files
        from qto_reviewer.exporter import export_revision_order_excel, export_standalone_html_report
        from qto_reviewer.runner import run_boq_qto_review

        with tempfile.TemporaryDirectory() as td:
            boq_path = os.path.join(td, "01_설계내역서.xlsx")
            qto_path = os.path.join(td, "02_수량산출서.xlsx")

            # Build realistic BOQ workbook with 2-row merged header + 일위대가 sheet
            wb_b = openpyxl.Workbook()
            ws_b = wb_b.active
            ws_b.title = "토목내역서"
            ws_b.append(["품명", "규격", "단위", "수량", "합계", ""])
            ws_b.append(["", "", "", "", "단가", "금액"])
            ws_b.append(["1. 구조물공", "", "", None, None, None])
            # 1) Quantity mismatch (+20 m3 * 100,000 = +2,000,000 KRW)
            ws_b.append(["레미콘 타설", "25-24-15", "㎥", 120, 100000, 12000000])
            # 2) Arithmetic error (amount != qty * price) & price divergence (vs row 8)
            ws_b.append(["이형철근 가공조립", "D16", "ton", 10, 1200000, 15000000])
            # 3) Unit mismatch (QTO has 5 ton, BOQ wrote 5 kg!)
            ws_b.append(["이형철근 가공조립", "D25", "kg", 5, 1500, 7500])
            # 4) Missing unit price (qty > 0, price == 0)
            ws_b.append(["합판거푸집", "3회", "㎡", 50, 0, 0])
            # 5) Same item price divergence + 일위대가 mismatch
            ws_b.append(["이형철근 가공조립", "D16", "ton", 5, 1400000, 7000000])
            # 6) Unverified BOQ item (not in QTO)
            ws_b.append(["특수방수시트", "t=2.0mm", "㎡", 30, 25000, 750000])
            # 7) Overhead lump-sum item (MUST NOT be flagged as unverified!)
            ws_b.append(["산업안전보건관리비", "", "식", 1, 5000000, 5000000])

            ws_up = wb_b.create_sheet("일위대가표")
            ws_up.append(["품명", "규격", "단위", "수량", "단가", "금액"])
            ws_up.append(["이형철근 가공조립", "D16", "ton", 1, 1200000, 1200000])
            wb_b.save(boq_path)
            wb_b.close()

            # Build QTO summary workbook
            wb_q = openpyxl.Workbook()
            ws_q = wb_q.active
            ws_q.title = "수량집계표"
            ws_q.append(["공종", "규격", "단위", "설계수량"])
            ws_q.append(["레미콘 타설", "25-24-15", "㎥", 100])
            ws_q.append(["이형철근 가공조립", "D16", "ton", 10])
            ws_q.append(["이형철근 가공조립", "D25", "ton", 5])
            ws_q.append(["합판거푸집", "3회", "㎡", 50])
            # Omitted from BOQ!
            ws_q.append(["터파기(토사)", "0~5m", "㎥", 350])
            wb_q.save(qto_path)
            wb_q.close()

            # 1) Auto-classification check
            cls = classify_boq_and_qto_files(td)
            self.assertEqual([os.path.basename(p) for p in cls["boq_files"]], ["01_설계내역서.xlsx"])
            self.assertEqual([os.path.basename(p) for p in cls["qto_files"]], ["02_수량산출서.xlsx"])

            # 2) Full BOQ<->QTO audit check
            cache_dir = os.path.join(td, ".cache")
            rep = run_boq_qto_review(auto_dir=td, cache_root=cache_dir)
            self.assertEqual(rep.review_mode, "boq_qto")
            cats = {it.category for it in rep.issues}
            self.assertIn("내역금액산술오류", cats)
            self.assertIn("내역단가누락", cats)
            self.assertIn("내역↔수량불일치", cats)
            self.assertIn("내역↔수량단위불일치", cats)
            self.assertIn("수량→내역누락", cats)
            self.assertIn("내역근거미확인", cats)
            self.assertIn("동일품목단가불일치", cats)
            self.assertIn("일위대가단가불일치", cats)
            # Overhead item must NEVER be flagged as unverified
            self.assertFalse(any("산업안전보건관리비" in it.item_name for it in rep.issues))

            # Verify KRW cost impact on 레미콘 (+20 * 100,000 = +2,000,000)
            remicon_iss = next(i for i in rep.issues if i.category == "내역↔수량불일치" and "레미콘" in i.item_name)
            self.assertEqual(remicon_iss.meta.get("cost_impact_krw"), 2000000)

            # 3) Dedicated BOQ Excel & HTML exports
            out_xl = os.path.join(td, "boq_order.xlsx")
            export_revision_order_excel(rep, out_xl)
            wb_o = openpyxl.load_workbook(out_xl, data_only=True)
            self.assertIn("내역서↔수량_대조표", wb_o.sheetnames)
            self.assertIn("공사비·단가_요약", wb_o.sheetnames)
            self.assertNotIn("CAD_재료표_검산내역", wb_o.sheetnames)
            wb_o.close()

            out_ht = os.path.join(td, "boq_report.html")
            export_standalone_html_report(rep, out_ht)
            with open(out_ht, "r", encoding="utf-8") as fp:
                ht_txt = fp.read()
            self.assertIn("내역서↔수량산출서 검토 리포트", ht_txt)
            self.assertIn("boq_qto", ht_txt)

            # 4) Live HTTP check: complete mode separation of history, /api/run_boq, dual preview, and startup gate
            tmp_db = os.path.join(td, "review_history.db")
            conn = sqlite3.connect(tmp_db)
            conn.execute("CREATE TABLE runs (id INTEGER PRIMARY KEY AUTOINCREMENT, created_at REAL, project_dir TEXT, project_name TEXT, rule_packs TEXT, issue_count INTEGER, report_json TEXT, review_mode TEXT DEFAULT 'qto_cad')")
            conn.execute("INSERT INTO runs (created_at, project_dir, project_name, rule_packs, issue_count, report_json, review_mode) VALUES (1, 'd', 'CAD_Project', '[]', 2, '{}', 'qto_cad')")
            conn.commit()
            conn.close()

            orig_db = wa.HISTORY_DB
            orig_cache = wa.CACHE_ROOT
            wa.HISTORY_DB = tmp_db
            wa.CACHE_ROOT = td
            srv = ThreadingHTTPServer(("127.0.0.1", 0), wa.WorkbenchHandler)
            port = srv.server_address[1]
            th = threading.Thread(target=srv.serve_forever, daemon=True)
            th.start()
            try:
                base = f"http://127.0.0.1:{port}"
                html_text = urllib.request.urlopen(base + "/", timeout=5).read().decode("utf-8")
                self.assertIn('id="modeGateModal"', html_text)
                self.assertIn('id="boqToolbar"', html_text)
                self.assertIn('id="tabBoqDiff"', html_text)
                self.assertIn('id="tabBoqCost"', html_text)

                # Run BOQ review via HTTP
                req_b = urllib.request.Request(
                    base + "/api/run_boq",
                    data=json.dumps({"boq_paths": [boq_path], "qto_paths": [qto_path]}).encode("utf-8"),
                    headers={"Content-Type": "application/json", "X-Session-Id": "boq_s1"},
                    method="POST",
                )
                res_b = json.loads(urllib.request.urlopen(req_b, timeout=15).read().decode("utf-8"))
                self.assertEqual(res_b["review_mode"], "boq_qto")

                # Dual preview (?side=qto) returns QTO sheet preview!
                rem_id = next(i["issue_id"] for i in res_b["issues"] if i["category"] == "내역↔수량불일치" and "레미콘" in i["item_name"])
                req_pv = urllib.request.Request(
                    f"{base}/api/excel_preview?issue_id={rem_id}&side=qto",
                    headers={"X-Session-Id": "boq_s1"},
                )
                pv = json.loads(urllib.request.urlopen(req_pv, timeout=5).read().decode("utf-8"))
                self.assertEqual(pv["sheet_name"], "수량집계표")

                # Mode-filtered history strictly separates qto_cad vs boq_qto
                h_qto = json.loads(urllib.request.urlopen(base + "/api/history?mode=qto_cad", timeout=5).read().decode("utf-8"))["runs"]
                h_boq = json.loads(urllib.request.urlopen(base + "/api/history?mode=boq_qto", timeout=5).read().decode("utf-8"))["runs"]
                self.assertEqual(len(h_qto), 1)
                self.assertEqual(h_qto[0]["project_name"], "CAD_Project")
                self.assertEqual(len(h_boq), 1)
                self.assertEqual(h_boq[0]["review_mode"], "boq_qto")

                # Clearing boq_qto history MUST NOT delete qto_cad history!
                req_clr = urllib.request.Request(
                    base + "/api/history_clear_all",
                    data=json.dumps({"mode": "boq_qto"}).encode("utf-8"),
                    headers={"Content-Type": "application/json", "X-Session-Id": "boq_s1"},
                    method="POST",
                )
                urllib.request.urlopen(req_clr, timeout=5).read()
                h_qto_after = json.loads(urllib.request.urlopen(base + "/api/history?mode=qto_cad", timeout=5).read().decode("utf-8"))["runs"]
                h_boq_after = json.loads(urllib.request.urlopen(base + "/api/history?mode=boq_qto", timeout=5).read().decode("utf-8"))["runs"]
                self.assertEqual(len(h_qto_after), 1)
                self.assertEqual(len(h_boq_after), 0)
            finally:
                srv.shutdown()
                srv.server_close()
                wa.HISTORY_DB = orig_db
                wa.CACHE_ROOT = orig_cache


if __name__ == "__main__":
    unittest.main(verbosity=2)
