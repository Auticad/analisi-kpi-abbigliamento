#!/usr/bin/env bash
# setup.sh — Per Linux/macOS/WSL. Su Windows usa setup.bat o setup.ps1
# Uso: bash setup.sh
# Compatibile con: macOS, Linux, WSL

set -e

PYTHON=${PYTHON:-python3}
VENV_DIR=".venv"

echo ""
echo "=== Analisi KPI Abbigliamento — Setup ==="
echo ""

# 1. Verifica Python
if ! command -v "$PYTHON" &>/dev/null; then
  echo "ERRORE: Python non trovato. Installa Python 3.9+ e riprova."
  exit 1
fi

PY_VER=$("$PYTHON" -c "import sys; print(f'{sys.version_info.major}.{sys.version_info.minor}')")
echo "  Python trovato: $PY_VER"

if python3 -c "import sys; exit(0 if sys.version_info >= (3,9) else 1)"; then
  echo "  Versione OK (>= 3.9)"
else
  echo "ERRORE: Richiesto Python 3.9+. Versione trovata: $PY_VER"
  exit 1
fi

# 2. Crea virtual environment
if [ -d "$VENV_DIR" ]; then
  echo "  Virtual environment gia' esistente in $VENV_DIR/"
else
  echo "  Creazione virtual environment in $VENV_DIR/ ..."
  "$PYTHON" -m venv "$VENV_DIR"
  echo "  OK"
fi

# 3. Attiva venv e installa dipendenze
echo "  Installazione dipendenze da requirements.txt ..."
"$VENV_DIR/bin/pip" install --upgrade --quiet pip
"$VENV_DIR/bin/pip" install --quiet -r requirements.txt
echo "  OK"

# 4. Verifica installazione
echo "  Verifica importazioni ..."
"$VENV_DIR/bin/python" -c "import pandas, openpyxl, matplotlib; print('  pandas OK:', pandas.__version__); print('  openpyxl OK:', openpyxl.__version__); print('  matplotlib OK:', matplotlib.__version__)"

# 5. Crea cartella dati se non esiste
mkdir -p dati

echo ""
echo "=== Setup completato ==="
echo ""
echo "Prossimi passi:"
echo "  Attiva il venv:     source .venv/bin/activate   (Linux/Mac)"
echo "                      .venv\\Scripts\\activate      (Windows)"
echo ""
echo "  Esegui l'analisi:   python script/analisi_kpi.py"
echo "  Oppure:             make run"
echo ""
