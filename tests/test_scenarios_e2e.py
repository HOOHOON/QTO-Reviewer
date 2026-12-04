"""
Comprehensive Scenario-Based End-to-End Verification Suite for QTO Reviewer v2.1.
Tests:
  S1. Local review accuracy & read-only original preservation (sample)
  S2. Teammate ZIP upload (Korean CP949/UTF-8 filenames + Zip-Slip security guard)
  S3. Multi-user real-time shared ?run=<id> collaboration + .qto.json merge + HTML/Excel/COM outputs
  S4. Git Releases updater (mock manifest + isolated safe code-only ZIP update preserving user data)
  S5. Offline AI safety, custom rule pack CRUD, CAD SVG & Geometry (native DIM + exploded text)
  S6. Security .gitignore validation (ensures zero drawings/excels/PDFs/caches leak to Git)
"""
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from http.server import ThreadingHTTPServer

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from qto_reviewer import updater
from qto_reviewer.web_app import WorkbenchHandler, _safe_extract_zip


class TestScenariosE2E(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv = ThreadingHTTPServer(("127.0.0.1", 0), WorkbenchHandler)
        cls.port = cls.srv.server_address[1]
        cls.thread = threading.Thread(target=cls.srv.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        cls.srv.server_close()

    def _req(self, path, method="GET", sid="sessA", body=None, raw_bytes=None, content_type="application/json"):
        data = raw_bytes if raw_bytes is not None else (json.dumps(body, ensure_ascii=False).encode("utf-8") if body is not None else None)
        headers = {"X-Session-Id": sid}
        if data is not None:
            headers["Content-Type"] = content_type
        r = urllib.request.Request(f"http://127.0.0.1:{self.port}{path}", data=data, method=method, headers=headers)
        try:
            with urllib.request.urlopen(r, timeout=90) as resp:
                return resp.status, resp.headers.get("Content-Type", ""), resp.read()
        except urllib.error.HTTPError as e:
            code, ctype, data_err = e.code, e.headers.get("Content-Type", ""), e.read()
            e.close()
            return code, ctype, data_err

    # ------------------------------------------------------------------
    # S1: Local review accuracy + strict original read-only integrity
    # ------------------------------------------------------------------
    def test_s1_local_review_and_readonly_integrity(self):
        sample_dir = os.path.join(ROOT, "sample")
        if not os.path.isdir(sample_dir):
            self.skipTest("sample folder not present")

        # Snapshot mtimes before review
        before_mtimes = {}
        for r, _, fs in os.walk(sample_dir):
            for f in fs:
                p = os.path.join(r, f)
                before_mtimes[p] = os.path.getmtime(p)

        st, _, raw = self._req("/api/run", "POST", sid="s1", body={
            "project_dir": sample_dir,
            "include_cad": True,
            "print_area_only": True,
        })
        self.assertEqual(st, 200)
        rep = json.loads(raw.decode("utf-8"))
        cats = {i["category"] for i in rep["issues"]}
        for must_have in (
            "숨김행·열합산", "품셈등급불일치", "레미콘규격불일치",
            "중량정수반올림오기", "중복규격행", "집계표규격불일치",
            "타공종셀오참조", "CAD단위중량오기", "CAD→엑셀이기오류", "도면↔수량공법불일치",
        ):
            self.assertIn(must_have, cats, f"Missing expected category: {must_have}")

        # Verify ZERO original files were touched
        for p, mt in before_mtimes.items():
            self.assertEqual(os.path.getmtime(p), mt, f"Original file modified: {p}")

        # Verify CAD SVG & geometry on both native DIM (06-083) and exploded text (06-084)
        for fname_key in ("06-083", "06-084"):
            iss = next((i for i in rep["issues"] if fname_key in i["file_name"] and i.get("meta", {}).get("dxf_path")), None)
            self.assertIsNotNone(iss, f"Expected CAD issue with meta for {fname_key}")
            st_s, ct_s, svg = self._req(f"/api/cad_svg?issue_id={iss['issue_id']}", "GET", sid="s1")
            self.assertEqual(st_s, 200)
            self.assertIn("svg", ct_s)
            self.assertIn("<svg", svg.decode("utf-8"))
            st_g, _, gb = self._req(f"/api/cad_geometry?file={urllib.parse.quote(iss['file_name'])}", "GET", sid="s1")
            self.assertEqual(st_g, 200)
            gd = json.loads(gb.decode("utf-8"))
            self.assertGreater(len(gd["dimensions_top"]), 0)

    # ------------------------------------------------------------------
    # S2: ZIP Upload + Korean filenames + Zip-Slip security guard
    # ------------------------------------------------------------------
    def test_s2_zip_upload_and_zip_slip_guard(self):
        # 2A: Unit check Zip-Slip prevention directly
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("../evil_escape.txt", "should not escape")
            zf.writestr("정상폴더/테스트.txt", "safe content")
        with tempfile.TemporaryDirectory() as td:
            out_dir = _safe_extract_zip(buf.getvalue(), td)
            self.assertFalse(os.path.exists(os.path.join(os.path.dirname(td), "evil_escape.txt")))
            self.assertTrue(os.path.exists(os.path.join(out_dir, "테스트.txt")))

        # 2B: Real Excel ZIP upload through /api/upload_zip
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "집계표"
        ws["A1"] = "항목"
        ws["B1"] = "수량"
        ws["A2"] = "토공"
        ws["B2"] = "=1/0"
        ws["B3"] = "#VALUE!"
        xbuf = io.BytesIO()
        wb.save(xbuf)

        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, "w") as zf:
            zf.writestr("테스트프로젝트/01_수량집계표.xlsx", xbuf.getvalue())

        qs = urllib.parse.urlencode({"filename": "테스트프로젝트.zip", "include_cad": "0", "print_area_only": "1"})
        st, _, raw = self._req(
            f"/api/upload_zip?{qs}",
            "POST", sid="s2_zip", raw_bytes=zbuf.getvalue(), content_type="application/zip",
        )
        self.assertEqual(st, 200, raw.decode("utf-8", errors="ignore"))
        rep = json.loads(raw.decode("utf-8"))
        self.assertEqual(rep["project_name"], "테스트프로젝트")
        self.assertTrue(any(i["category"] == "수식에러" for i in rep["issues"]))

        # 2C: Local multi-folder ZIP (도면/ + 수량/ split at root!) through /api/run_zip_local + /api/progress
        with tempfile.TemporaryDirectory() as td:
            local_zip = os.path.join(td, "분리폴더_현장.zip")
            with zipfile.ZipFile(local_zip, "w") as zf:
                zf.writestr("수량/01.토공/01_토공_수량산출서.xlsx", xbuf.getvalue())
                zf.writestr("도면/01.일반도/readme.txt", "dummy drawing folder")
            st_l, _, raw_l = self._req("/api/run_zip_local", "POST", sid="s2_local_zip", body={
                "zip_path": local_zip,
                "include_cad": False,
                "print_area_only": True,
            })
            self.assertEqual(st_l, 200, raw_l.decode("utf-8", errors="ignore"))
            rep_l = json.loads(raw_l.decode("utf-8"))
            self.assertEqual(rep_l["project_name"], "분리폴더_현장")
            self.assertTrue(any(i["category"] == "수식에러" for i in rep_l["issues"]))

            st_p, _, raw_p = self._req("/api/progress", "GET", sid="s2_local_zip")
            self.assertEqual(st_p, 200)
            prog = json.loads(raw_p.decode("utf-8"))
            self.assertEqual(prog["percent"], 100)
            self.assertIn("eta_text", prog)
            self.assertIn("step", prog)

            # Verify /api/excel_preview highlights the exact target cell with formula + value
            ex_iss = next(i for i in rep_l["issues"] if i["category"] == "수식에러")
            st_ep, _, raw_ep = self._req(f"/api/excel_preview?issue_id={ex_iss['issue_id']}", "GET", sid="s2_local_zip")
            self.assertEqual(st_ep, 200, raw_ep.decode("utf-8", errors="ignore"))
            ep = json.loads(raw_ep.decode("utf-8"))
            self.assertTrue(ep["ok"])
            self.assertGreater(len(ep["rows"]), 0)
            self.assertTrue(any(c["is_target"] for r in ep["rows"] for c in r["cells"]))

    # ------------------------------------------------------------------
    # S3: Real-time shared ?run=<id> collaboration + XSS-safe HTML + Excel + COM
    # ------------------------------------------------------------------
    def test_s3_collaboration_exports_and_com(self):
        sample_dir = os.path.join(ROOT, "sample")
        if not os.path.isdir(sample_dir):
            self.skipTest("sample folder not present")

        # User A runs review
        st, _, raw = self._req("/api/run", "POST", sid="colA", body={
            "project_dir": sample_dir, "include_cad": True, "print_area_only": True,
        })
        self.assertEqual(st, 200)
        repA = json.loads(raw.decode("utf-8"))
        rid = repA["stats"]["run_id"]
        id0 = repA["issues"][0]["issue_id"]
        id1 = repA["issues"][1]["issue_id"]

        # User B joins same ?run=<rid> and edits issue 0 (including XSS test chars!)
        st, _, _ = self._req(f"/api/history_load?id={rid}", "GET", sid="colB")
        self.assertEqual(st, 200)
        st, _, _ = self._req("/api/update_issue", "POST", sid="colB", body={
            "issue_id": id0, "status": "수정요청", "assignee": "김과장",
            "comment": "확인요망 <script>alert(1)</script>", "updated_by": "박대리",
        })
        self.assertEqual(st, 200)

        # User A edits issue 1 concurrently -> neither overwrites the other!
        st, _, _ = self._req("/api/update_issue", "POST", sid="colA", body={
            "issue_id": id1, "status": "반영완료", "assignee": "이대리",
            "comment": "반영확인", "updated_by": "최팀장",
        })
        self.assertEqual(st, 200)

        # Both sync & see BOTH edits
        st, _, rb = self._req(f"/api/history_load?id={rid}", "GET", sid="colA")
        synced = json.loads(rb.decode("utf-8"))
        by_id = {x["issue_id"]: x for x in synced["issues"]}
        self.assertEqual(by_id[id0]["status"], "수정요청")
        self.assertEqual(by_id[id1]["status"], "반영완료")

        # Export standalone HTML -> verify no raw </script> break & CAD SVG embedded
        st, _, hb = self._req("/api/export_html", "POST", sid="colA")
        self.assertEqual(st, 200)
        hexp = json.loads(hb.decode("utf-8"))
        st, _, hbytes = self._req(hexp["download_url"], "GET", sid="colA")
        self.assertEqual(st, 200)
        htxt = hbytes.decode("utf-8")
        self.assertIn("<svg", htxt)
        self.assertNotIn("<script>alert(1)</script>", htxt)

        # Export Excel order -> verify 20 columns incl. status/assignee/comment
        st, _, eb = self._req("/api/export_order", "POST", sid="colA")
        self.assertEqual(st, 200)
        eexp = json.loads(eb.decode("utf-8"))
        import openpyxl
        wb = openpyxl.load_workbook(eexp["path"], data_only=True)
        ws2 = wb["수정지시서(검토의견서)"]
        headers = [ws2.cell(3, c).value for c in range(1, 21)]
        wb.close()
        self.assertIn("처리상태", headers)
        self.assertIn("담당자", headers)
        self.assertIn("검토메모", headers)

        # Export COM annotated excels & verify ZIP download works
        st, _, ab = self._req("/api/export_annotated", "POST", sid="colA")
        self.assertEqual(st, 200, ab.decode("utf-8", errors="ignore"))
        aexp = json.loads(ab.decode("utf-8"))
        self.assertGreater(len(aexp["files"]), 0)
        st, _, zbytes = self._req(aexp["download_url"], "GET", sid="colA")
        self.assertEqual(st, 200)
        self.assertEqual(zbytes[:2], b"PK")

    # ------------------------------------------------------------------
    # S4: Git Releases Updater (isolated temp root safe overwrite test!)
    # ------------------------------------------------------------------
    def test_s4_updater_manifest_and_safe_zip_apply(self):
        with tempfile.TemporaryDirectory() as td:
            # Build fake workspace
            os.makedirs(os.path.join(td, "qto_reviewer", "rules"), exist_ok=True)
            os.makedirs(os.path.join(td, ".qto_cache"), exist_ok=True)
            os.makedirs(os.path.join(td, "output"), exist_ok=True)
            with open(os.path.join(td, "VERSION"), "w", encoding="utf-8") as f:
                f.write("2.1.0\n")
            with open(os.path.join(td, "run_review.py"), "w", encoding="utf-8") as f:
                f.write("# old\n")
            with open(os.path.join(td, ".qto_cache", "ai_settings.json"), "w", encoding="utf-8") as f:
                f.write('{"api_key":"secret"}\n')
            with open(os.path.join(td, "qto_reviewer", "rules", "pack_my_custom.json"), "w", encoding="utf-8") as f:
                f.write('{"pack_id":"pack_my_custom"}\n')

            # Build fake release zip v2.2.0
            rel_zip = os.path.join(td, "QTO_Reviewer_v2.2.0.zip")
            with zipfile.ZipFile(rel_zip, "w") as zf:
                zf.writestr("QTO_Reviewer_v2.2.0/VERSION", "2.2.0\n")
                zf.writestr("QTO_Reviewer_v2.2.0/run_review.py", "# new v2.2.0\n")
                zf.writestr("QTO_Reviewer_v2.2.0/qto_reviewer/__init__.py", "# new init\n")
                zf.writestr("QTO_Reviewer_v2.2.0/update_config.json", '{"github_repo":"should_not_overwrite"}\n')

            manifest_p = os.path.join(td, "latest.json")
            with open(manifest_p, "w", encoding="utf-8") as f:
                json.dump({"version": "2.2.0", "release_url": "https://example/rel", "download_url": rel_zip, "notes": "버그수정"}, f)
            with open(os.path.join(td, "update_config.json"), "w", encoding="utf-8") as f:
                json.dump({"github_repo": "", "manifest_url": manifest_p, "release_page_url": ""}, f)

            # Monkeypatch updater paths strictly inside this test
            old_vals = (
                updater.WORKSPACE_ROOT,
                updater.VERSION_FILE,
                updater.CONFIG_FILE,
                updater.LOCAL_SECRET_FILE,
                updater.INSTALLED_COMMIT_FILE,
                updater._STARTUP_CHECK_DONE,
                updater._STARTUP_RESULT,
            )
            try:
                updater.WORKSPACE_ROOT = td
                updater.VERSION_FILE = os.path.join(td, "VERSION")
                updater.CONFIG_FILE = os.path.join(td, "update_config.json")
                updater.LOCAL_SECRET_FILE = os.path.join(td, ".qto_cache", "update_secret.json")
                updater.INSTALLED_COMMIT_FILE = os.path.join(td, ".qto_cache", "installed_commit.txt")
                updater._STARTUP_CHECK_DONE = False

                # First startup call detects update WITHOUT overwriting files (notify-only!)
                first_res = updater.run_startup_auto_update_once(timeout=5)
                self.assertTrue(first_res["checked"])
                self.assertTrue(first_res["update_available"])
                self.assertFalse(first_res["updated"])
                self.assertEqual(first_res["latest_version"], "2.2.0")
                self.assertEqual(updater.get_current_version(), "2.1.0")

                # Second call in same launch does NOT re-run (strictly once on startup!)
                second_res = updater.run_startup_auto_update_once(timeout=5)
                self.assertEqual(second_res["latest_version"], "2.2.0")

                # User explicitly clicks [업데이트하기] -> safely applies update!
                applied = updater.apply_release_zip_update(first_res["download_url"])
                self.assertTrue(applied["ok"])
                self.assertEqual(updater.get_current_version(), "2.2.0")

                # Code updated:
                with open(os.path.join(td, "run_review.py"), encoding="utf-8") as f:
                    self.assertIn("new v2.2.0", f.read())
                # User data & custom rule packs & update_config preserved!
                self.assertTrue(os.path.exists(os.path.join(td, ".qto_cache", "ai_settings.json")))
                self.assertTrue(os.path.exists(os.path.join(td, "qto_reviewer", "rules", "pack_my_custom.json")))
                with open(os.path.join(td, "update_config.json"), encoding="utf-8") as f:
                    self.assertNotIn("should_not_overwrite", f.read())
            finally:
                (
                    updater.WORKSPACE_ROOT,
                    updater.VERSION_FILE,
                    updater.CONFIG_FILE,
                    updater.LOCAL_SECRET_FILE,
                    updater.INSTALLED_COMMIT_FILE,
                    updater._STARTUP_CHECK_DONE,
                    updater._STARTUP_RESULT,
                ) = old_vals

    # ------------------------------------------------------------------
    # S5: Offline AI graceful error + CLI --help + .gitignore security check
    # ------------------------------------------------------------------
    def test_s5_offline_ai_cli_and_gitignore_security(self):
        # AI disabled should return 400 with clean Korean guidance (not 500 crash)
        st, _, raw = self._req("/api/ai_polish", "POST", sid="s1", body={"issue_id": "EX-0001"})
        self.assertIn(st, (400, 404))

        # AI test endpoint works cleanly for disabled mode & blank model
        st_at, _, at_raw = self._req("/api/ai_test", "POST", sid="s1", body={"provider": "disabled", "model": ""})
        self.assertEqual(st_at, 200)
        self.assertTrue(json.loads(at_raw.decode("utf-8"))["ok"])

        # Friendly UI verification: Help modal & checklist present, Git update settings removed from UI
        st_h, _, html_raw = self._req("/", "GET", sid="s1")
        self.assertEqual(st_h, 200)
        html_txt = html_raw.decode("utf-8")
        self.assertIn("helpModal", html_txt)
        self.assertIn("우리 팀 맞춤 체크 규칙", html_txt)
        self.assertIn("⚡ 업데이트하기", html_txt)
        self.assertNotIn("updRepo", html_txt)

        # Save & delete custom checklist pack WITHOUT English pack_id
        st_sp, _, sp_raw = self._req("/api/save_pack", "POST", sid="s1", body={
            "pack_name": "E2E 임시 체크 규칙",
            "companion_checks": [{"trigger_keywords": ["옹벽"], "expected_keywords": ["배수공"], "message": "테스트"}],
        })
        self.assertEqual(st_sp, 200)
        sp_data = json.loads(sp_raw.decode("utf-8"))
        created = next((p for p in sp_data["packs"] if p["pack_name"] == "E2E 임시 체크 규칙"), None)
        self.assertIsNotNone(created)
        self.assertTrue(created["is_custom"])
        st_dp, _, _ = self._req("/api/delete_pack", "POST", sid="s1", body={"pack_id": created["pack_id"]})
        self.assertEqual(st_dp, 200)

        # CLI --help works cleanly
        cp = subprocess.run([sys.executable, os.path.join(ROOT, "run_review.py"), "--help"], capture_output=True, text=True)
        self.assertEqual(cp.returncode, 0)
        self.assertIn("--host", cp.stdout)
        self.assertIn("--html", cp.stdout)

        # Verify /api/open_external rejects dangerous non-http schemes (e.g. file:// or cmd)
        st_x, _, _ = self._req("/api/open_external", "POST", sid="s1", body={"url": "file:///C:/Windows/System32/cmd.exe"})
        self.assertEqual(st_x, 400)

        # Verify .gitignore contains all critical company data protections
        with open(os.path.join(ROOT, ".gitignore"), encoding="utf-8") as f:
            gi = f.read()
        for pat in ("sample/", "sample_*/", "output/", ".qto_cache/", "*.dwg", "*.dxf", "*.xlsx", "*.xls", "*.pdf", "ai_settings.json"):
            self.assertIn(pat, gi, f".gitignore missing security pattern: {pat}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
