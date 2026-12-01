@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo Criando ambiente virtual local...
    python -m venv .venv
    .venv\Scripts\pip.exe install -r requirements.txt
)
echo Iniciando Conciliador BB...
.venv\Scripts\streamlit.exe run src/app.py
pause