r"""
수량산출서 자동검토 프로그램 (QTO Reviewer) 실행 진입점.

사용법:
  1) 진짜 윈도우 독립 앱 창으로 실행 (기본 — 커맨드 창·크롬 탭 없음):
     QTO_Reviewer.exe 더블클릭 (또는 pythonw run_review.py)

  2) 사내 팀 실시간 협업 서버모드 실행 (팀원에게 http://<내IP>:8765/?run=번호 링크 공유):
     python run_review.py --host 0.0.0.0 --port 8765 --browser

  3) CLI로 특정 프로젝트 폴더 즉시 검토 + 수정지시서/공유리포트/검토표시본 생성:
     python run_review.py --dir "C:\Projects\수량산출서" --annotate
"""
import argparse
import importlib.util
import os
import re
import subprocess
import sys
import traceback

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_PATH = os.path.join(BASE_DIR, ".qto_cache", "app.log")


def _is_windowless() -> bool:
    return sys.stdout is None or sys.stderr is None


def _setup_windowless_logging() -> None:
    """When launched via pythonw.exe (no console window), redirect stdout/stderr to .qto_cache/app.log."""
    if not _is_windowless():
        # Ensure Korean Windows cp949 console never crashes with UnicodeEncodeError on emoji/symbols
        for stream in (sys.stdout, sys.stderr):
            try:
                if stream is not None and hasattr(stream, "reconfigure"):
                    stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
        return
    try:
        os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
        log_fp = open(LOG_PATH, "a", encoding="utf-8", buffering=1)
        if sys.stdout is None:
            sys.stdout = log_fp
        if sys.stderr is None:
            sys.stderr = log_fp
    except Exception:
        pass


def _show_error_box(title: str, msg: str) -> None:
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(0, msg, title, 0x10)
    except Exception:
        try:
            print(f"[{title}] {msg}")
        except Exception:
            pass


def _ensure_dependencies() -> None:
    """Check required packages quickly (<10ms); auto-install only on first-time setup if missing."""
    required = ("openpyxl", "lxml", "ezdxf", "webview")
    missing = [pkg for pkg in required if importlib.util.find_spec(pkg) is None]
    if not missing:
        return
    req_file = os.path.join(BASE_DIR, "requirements.txt")
    if not os.path.isfile(req_file):
        return
    # Use python.exe (not pythonw) so first-time package installation shows clean progress
    py_exe = sys.executable
    if py_exe.lower().endswith("pythonw.exe"):
        cand = py_exe[:-11] + "python.exe"
        if os.path.isfile(cand):
            py_exe = cand
    subprocess.run([py_exe, "-m", "pip", "install", "-r", req_file], check=False)


def main():
    windowless = _is_windowless()
    _setup_windowless_logging()

    parser = argparse.ArgumentParser(description="범용 수량산출서 자동검토 프로그램 (QTO Reviewer)")
    parser.add_argument("--dir", type=str, default="", help="CLI 모드로 바로 검토할 프로젝트 폴더 경로")
    parser.add_argument("--packs", type=str, default="common_ks,pack_power_tunnel,pack_bridge", help="적용할 기준 팩 (콤마 구분)")
    parser.add_argument("--no-cad", action="store_true", help="CAD 분석 생략 (엑셀만 빠르게 검토)")
    parser.add_argument("--annotate", action="store_true", help="원본보존 검토표시본 엑셀까지 함께 생성 (Excel COM)")
    parser.add_argument("--html", action="store_true", help="단일 공유용 HTML 리포트(.html)도 함께 생성")
    parser.add_argument("--host", type=str, default="127.0.0.1", help="웹 서버 바인드 주소 (팀 공용 시 0.0.0.0)")
    parser.add_argument("--port", type=int, default=8765, help="포트 (기본 8765)")
    parser.add_argument("--browser", action="store_true", help="독립 앱 창 대신 브라우저/서버 모드로 실행")
    parser.add_argument("--no-browser", action="store_true", help="실행 시 브라우저 자동 열기 생략")
    parser.add_argument("--no-update", action="store_true", help="실행 시 최초 1회 Git 업데이트 확인 생략")
    args = parser.parse_args()

    try:
        _ensure_dependencies()

        # 실행 시 최초 1회 Git 최신 버전 확인을 백그라운드로 시작 (창 열리는 속도 0초 지연!)
        if not args.no_update:
            try:
                from qto_reviewer.updater import start_startup_update_check_async

                start_startup_update_check_async(timeout=4)
            except Exception:
                pass

        from qto_reviewer.exporter import (
            export_annotated_excels_com,
            export_revision_order_excel,
            export_standalone_html_report,
        )
        from qto_reviewer.runner import run_project_review
        from qto_reviewer.web_app import launch_workbench

        if args.dir:
            packs = [p.strip() for p in args.packs.split(",") if p.strip()]
            rep = run_project_review(
                project_dir=args.dir,
                rule_packs=packs,
                include_cad=not args.no_cad,
                progress_cb=lambda m: print(m, flush=True),
            )
            out_dir = os.path.join(BASE_DIR, "output")
            safe_proj = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", rep.project_name or "project").strip(" .") or "project"
            out_xlsx = os.path.join(out_dir, f"수정지시서_{safe_proj}.xlsx")
            export_revision_order_excel(rep, out_xlsx)
            print(f"\n[수정지시서 저장] {out_xlsx}")
            if args.html:
                out_html = os.path.join(out_dir, f"공유리포트_{safe_proj}.html")
                export_standalone_html_report(rep, out_html)
                print(f"[공유리포트 저장] {out_html}")
            if args.annotate:
                ann_dir = os.path.join(out_dir, f"검토표시본_{safe_proj}")
                files = export_annotated_excels_com(rep, ann_dir, only_accepted=True)
                print(f"[검토표시본 생성 ({len(files)}개)] {ann_dir}")
        else:
            use_desktop = (args.host == "127.0.0.1") and (not args.browser) and (not args.no_browser)
            launch_workbench(
                host=args.host,
                port=args.port,
                open_browser=not args.no_browser,
                desktop_window=use_desktop,
            )
    except Exception:
        err_detail = traceback.format_exc()
        try:
            os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
            with open(LOG_PATH, "a", encoding="utf-8") as fp:
                fp.write(err_detail + "\n")
        except Exception:
            pass
        if windowless:
            _show_error_box(
                "수량산출서 자동검토 프로그램 실행 오류",
                f"프로그램 실행 중 오류가 발생했습니다.\n\n로그 파일: {LOG_PATH}\n\n{err_detail[-450:]}",
            )
        else:
            raise


if __name__ == "__main__":
    main()
