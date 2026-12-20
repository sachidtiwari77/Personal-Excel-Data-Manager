@echo off
cd /d "%~dp0"
if not exist .venv (
    echo First run: setting up (needs internet once)...
    python -m venv .venv
    call .venv\Scripts\activate.bat
    pip install -r requirements.txt
) else (
    call .venv\Scripts\activate.bat
)
streamlit run app.py
pause
