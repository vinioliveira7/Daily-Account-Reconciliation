#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"

if command -v python3 >/dev/null 2>&1; then
    PY_CMD="python3"
elif command -v python >/dev/null 2>&1; then
    PY_CMD="python"
else
    echo "[ERRO] Python não encontrado neste computador."
    exit 1
fi

if [ ! -x ".venv/bin/python" ]; then
    echo "Criando ambiente virtual isolado (.venv)..."
    "$PY_CMD" -m venv .venv
    .venv/bin/python -m pip install --upgrade pip
    .venv/bin/python -m pip install -r requirements.txt
fi

echo "Iniciando Conciliador BB..."
if [ -f "src/app.py" ]; then
    .venv/bin/python -m streamlit run src/app.py
else
    .venv/bin/python -m streamlit run app.py
fi
