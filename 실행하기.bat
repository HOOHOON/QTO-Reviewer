@echo off
chcp 65001 > nul
cd /d "%~dp0"
echo ============================================================
echo   수량산출서 자동검토 프로그램 v2.2 (독립 데스크톱 앱 실행)
echo ============================================================
where python > nul 2>&1
if errorlevel 1 (
    echo [오류] Python이 설치되어 있지 않습니다.
    echo        https://www.python.org/downloads/ 에서 Python 3.11+ 설치 시
    echo        'Add Python to PATH' 옵션을 체크해 주세요.
    pause
    exit /b 1
)
python -c "import openpyxl, lxml, ezdxf, webview" > nul 2>&1
if errorlevel 1 (
    echo [안내] 필수 파이썬 패키지를 최초 1회 자동 설치합니다...
    pip install -r requirements.txt
)
python run_review.py
