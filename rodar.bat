@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY_CMD="
where py >nul 2>nul && set "PY_CMD=py -3"
if not defined PY_CMD (
    where python >nul 2>nul && set "PY_CMD=python"
)
if not defined PY_CMD (
    where python3 >nul 2>nul && set "PY_CMD=python3"
)

if not defined PY_CMD (
    echo [ERRO] Python nao encontrado neste computador.
    echo Instale o Python 3.11+ em https://www.python.org/downloads/ e tente novamente.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo Criando ambiente virtual isolado (.venv)...
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo [ERRO] Falha ao criar o ambiente virtual .venv.
        pause
        exit /b 1
    )
    echo Atualizando pip e instalando dependencias...
    .venv\Scripts\python.exe -m pip install --upgrade pip
    .venv\Scripts\python.exe -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERRO] Falha ao instalar as dependencias do requirements.txt.
        pause
        exit /b 1
    )
)

echo Iniciando Conciliador BB...
if exist "src\app.py" (
    .venv\Scripts\python.exe -m streamlit run src\app.py
) else (
    .venv\Scripts\python.exe -m streamlit run app.py
)

pause