@echo off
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
    echo [ERRO] Python nao encontrado. Instale o Python 3.11+ e marque "Add Python to PATH".
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo Criando ambiente virtual .venv...
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo [ERRO] Falha ao criar .venv.
        pause
        exit /b 1
    )
)

.venv\Scripts\python.exe -c "import streamlit, openpyxl, pandas" >nul 2>nul
if errorlevel 1 (
    echo Dependencias ausentes. Instalando a partir de requirements.txt...
    .venv\Scripts\python.exe -m pip install -r "%~dp0requirements.txt"
    if errorlevel 1 (
        echo [ERRO] Falha ao instalar dependencias.
        pause
        exit /b 1
    )
) else (
    echo Dependencias ja instaladas. Pulando instalacao...
)

echo Iniciando Streamlit...
start "" http://localhost:8501
if exist "src\app.py" (
    .venv\Scripts\python.exe -m streamlit run src\app.py --browser.gatherUsageStats false --server.headless true
) else (
    .venv\Scripts\python.exe -m streamlit run app.py --browser.gatherUsageStats false --server.headless true
)

pause