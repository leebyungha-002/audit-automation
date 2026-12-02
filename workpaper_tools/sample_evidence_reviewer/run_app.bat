@echo off
chcp 65001 > nul
cd /d "%~dp0"
echo 감사 샘플 증빙 대사 앱을 실행합니다... (종료: 이 창에서 Ctrl+C)
python -m streamlit run "%~dp0app.py" --browser.gatherUsageStats false
pause
