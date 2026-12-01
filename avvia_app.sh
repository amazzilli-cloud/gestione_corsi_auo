#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [ ! -f "app.py" ]; then
  echo "[ERRORE] File app.py non trovato in $(pwd)"
  exit 1
fi

DATA_HOME="${XDG_DATA_HOME:-$HOME/.local/share}"
VENV_DIR="$DATA_HOME/gestione_corsi_auo/.venv"
VENV_PY="$VENV_DIR/bin/python"
PORT="${GESTIONE_CORSI_PORT:-8501}"

if [ -x "$VENV_PY" ] && ! "$VENV_PY" -c "import sys" >/dev/null 2>&1; then
  rm -rf "$VENV_DIR"
fi

if [ ! -x "$VENV_PY" ]; then
  mkdir -p "$(dirname "$VENV_DIR")"
  if command -v uv >/dev/null 2>&1; then
    uv venv "$VENV_DIR" --python 3.12 --clear || uv venv "$VENV_DIR" --clear
    uv pip install --python "$VENV_PY" -r requirements.txt
  elif command -v python3 >/dev/null 2>&1; then
    python3 -m venv "$VENV_DIR"
    "$VENV_PY" -m pip install --upgrade pip
    "$VENV_PY" -m pip install -r requirements.txt
  else
    echo "[ERRORE] Né uv né python3 trovati. Installa Python 3.12+ o uv."
    exit 1
  fi
fi

if ! "$VENV_PY" -c "import streamlit, pydantic, pandas, openpyxl, pulp, fpdf, xlrd" >/dev/null 2>&1; then
  if command -v uv >/dev/null 2>&1; then
    uv pip install --python "$VENV_PY" -r requirements.txt
  else
    "$VENV_PY" -m pip install -r requirements.txt
  fi
fi

mkdir -p "$HOME/.streamlit"
if [ ! -f "$HOME/.streamlit/credentials.toml" ]; then
  printf '[general]\nemail = ""\n' > "$HOME/.streamlit/credentials.toml"
fi

echo "[OK] Avvio Gestionale AUO su http://localhost:$PORT"
exec "$VENV_PY" -m streamlit run app.py --server.address 0.0.0.0 --server.port "$PORT" --server.headless true
