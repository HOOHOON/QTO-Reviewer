@echo off
cd /d "%~dp0"
if exist "%~dp0runtime\pythonw.exe" (
    start "" "%~dp0runtime\pythonw.exe" "%~dp0run_review.py"
    exit /b 0
)
where pythonw > nul 2>&1
if errorlevel 1 goto :try_python
start "" pythonw "%~dp0run_review.py"
exit /b 0

:try_python
where python > nul 2>&1
if errorlevel 1 goto :no_python
start "" python "%~dp0run_review.py"
exit /b 0

:no_python
chcp 65001 > nul
echo ============================================================
echo   수량산출서 자동검토 프로그램 v2.3
echo ============================================================
echo [오류] Python이 설치되어 있지 않습니다.
echo        무설치 포터블 버전(QTO_Reviewer_v*_Portable.zip)을 받거나
echo        QTO_Reviewer.exe를 실행해 주세요.
echo ============================================================
pause
exit /b 1
