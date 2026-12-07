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


if __name__ == "__main__":
    unittest.main(verbosity=2)
