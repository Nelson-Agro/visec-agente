#!/bin/bash
# Lanzador para Mac: doble clic para ejecutar la auditoría.
cd "$(dirname "$0")" || exit 1

echo "================================================================"
echo "  AGENTE VISEC"
echo "================================================================"

if ! command -v python3 >/dev/null 2>&1; then
  echo "[ERROR] No se encontró Python 3. Instalalo desde https://www.python.org/downloads/"
  read -r -p "Presioná ENTER para cerrar..."; exit 1
fi

if [ ! -f ".env" ]; then
  echo "[ERROR] No existe el archivo .env. Copiá .env.example como .env y completalo."
  read -r -p "Presioná ENTER para cerrar..."; exit 1
fi

if [ ! -x "venv/bin/python" ]; then
  echo "Primera ejecución: preparando el entorno (puede tardar unos minutos)..."
  python3 -m venv venv || { read -r -p "Error. ENTER para cerrar..."; exit 1; }
fi

if [ ! -f "venv/instalado.txt" ]; then
  venv/bin/python -m pip install --upgrade pip
  venv/bin/python -m pip install -r requirements.txt || { read -r -p "Error. ENTER para cerrar..."; exit 1; }
  venv/bin/python -m playwright install chromium || { read -r -p "Error. ENTER para cerrar..."; exit 1; }
  echo ok > venv/instalado.txt
fi

venv/bin/python agente_visec.py "$@"
echo
read -r -p "Presioná ENTER para cerrar..."
