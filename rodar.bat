@echo off
chcp 65001 >nul
title Conciliador Diario BB (OFX -> Excel)
cd /d "%~dp0"

echo ===================================================
echo   Conciliador Diario - Banco do Brasil (OFX -> XLSX)
echo ===================================================
echo.

:: 1. Localiza o Python instalado no sistema
set "PY_CMD="
where py >nul 2>nul && set "PY_CMD=py -3"
if not defined PY_CMD (where python >nul 2>nul && set "PY_CMD=python")
if not defined PY_CMD (where python3 >nul 2>nul && set "PY_CMD=python3")

if not defined PY_CMD (
    echo [ERRO] Python nao encontrado neste computador.
    echo Baixe e instale em: https://www.python.org/downloads/
    echo IMPORTANTE: Marque a opcao "Add Python to PATH" na instalacao.
    echo.
    pause
    exit /b 1
)

:: 2. Cria o ambiente virtual isolado (.venv) na primeira vez
if not exist ".venv\Scripts\python.exe" (
    echo [1/3] Criando ambiente virtual isolado (.venv)...
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo [ERRO] Nao foi possivel criar o ambiente virtual.
        pause
        exit /b 1
    )
)

:: 3. Garante que todas as dependencias do requirements.txt estejam instaladas
echo [2/3] Verificando dependencias...
.venv\Scripts\python.exe -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 (
    echo [AVISO] Tentando atualizar o pip e reinstalar dependencias...
    .venv\Scripts\python.exe -m pip install --upgrade pip
    .venv\Scripts\python.exe -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERRO] Falha ao instalar dependencias. Verifique sua conexao com a internet.
        pause
        exit /b 1
    )
)

:: 4. Inicia o sistema e abre o navegador automaticamente
echo [3/3] Abrindo o sistema no navegador (http://localhost:8501)...
echo (Para encerrar, feche esta janela ou pressione Ctrl + C)
echo.

if exist "src\app.py" (
    .venv\Scripts\python.exe -m streamlit run src\app.py --server.headless false
) else (
    .venv\Scripts\python.exe -m streamlit run app.py --server.headless false
)

pause