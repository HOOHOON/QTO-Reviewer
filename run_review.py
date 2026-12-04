r"""
수량산출서 자동검토 프로그램 (QTO Reviewer) 실행 진입점.

사용법:
  1) 진짜 윈도우 독립 앱 창으로 실행 (기본 — 크롬 탭/주소창 없음):
     python run_review.py

  2) 사내 팀 실시간 협업 서버모드 실행 (팀원에게 http://<내IP>:8765/?run=번호 링크 공유):
     python run_review.py --host 0.0.0.0 --port 8765 --browser

  3) CLI로 특정 프로젝트 폴더 즉시 검토 + 수정지시서/공유리포트/검토표시본 생성:
     python run_review.py --dir "E:\#Project\15_수량산출서검토\sample" --annotate
"""
import argparse
import os


def main():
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
    parser.add_argument("--no-update", action="store_true", help="실행 시 최초 1회 Git 자동 업데이트 확인 생략")
    args = parser.parse_args()

    # 실행 시 최초 1회 Git 최신 버전 확인만 수행 (자동 덮어쓰기 안 함 — 사용자가 UI에서 [업데이트하기] 클릭 시 적용)
    if not args.no_update:
        try:
            from qto_reviewer.updater import run_startup_auto_update_once

            upd = run_startup_auto_update_once(timeout=4)
            if upd.get("update_available"):
                print(
                    f"[업데이트 안내] 새 버전 v{upd.get('latest_version')}이 있습니다. "
                    f"화면 상단 [업데이트하기] 버튼을 눌러 업데이트할 수 있습니다.",
                    flush=True,
                )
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
        out_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
        out_xlsx = os.path.join(out_dir, f"수정지시서_{rep.project_name}.xlsx")
        export_revision_order_excel(rep, out_xlsx)
        print(f"\n[수정지시서 저장] {out_xlsx}")
        if args.html:
            out_html = os.path.join(out_dir, f"공유리포트_{rep.project_name}.html")
            export_standalone_html_report(rep, out_html)
            print(f"[공유리포트 저장] {out_html}")
        if args.annotate:
            ann_dir = os.path.join(out_dir, f"검토표시본_{rep.project_name}")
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


if __name__ == "__main__":
    main()
