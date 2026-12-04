@echo off
chcp 65001 > nul
cd /d "%~dp0"
echo ============================================================
echo   수량산출서 자동검토 프로그램 v2.3 (사내 실시간 협업 서버모드)
echo ============================================================
echo   * 같은 사내망 팀원들에게 아래 표시되는 [팀원 공용 주소] 또는
echo     앱 상단 [🔗 협업 링크 복사] 주소를 메신저로 보내주세요.
echo   * 팀원 PC에는 Python / Git / ODA / Excel 설치가 전혀 필요 없습니다!
echo ============================================================
if exist "%~dp0runtime\python.exe" (
    "%~dp0runtime\python.exe" "%~dp0run_review.py" --host 0.0.0.0 --port 8765 --browser
) else (
    python "%~dp0run_review.py" --host 0.0.0.0 --port 8765 --browser
)
pause
