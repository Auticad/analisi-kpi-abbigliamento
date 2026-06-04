# setup.ps1 — Setup ambiente virtuale con PowerShell
# Uso: tasto destro → "Esegui con PowerShell"
#      oppure da terminale: .\setup.ps1
#
# Se compare l'errore "execution of scripts is disabled":
#   Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser

Write-Host ""
Write-Host "=== Analisi KPI Abbigliamento — Setup ===" -ForegroundColor Cyan
Write-Host ""

# Verifica Python
try {
    $pyver = python --version 2>&1
    Write-Host "  Python trovato: $pyver" -ForegroundColor Green
} catch {
    Write-Host "ERRORE: Python non trovato. Scarica Python 3.9+ da https://python.org/downloads" -ForegroundColor Red
    Read-Host "Premi Invio per uscire"
    exit 1
}

# Crea virtual environment
if (Test-Path ".venv") {
    Write-Host "  Virtual environment gia' esistente in .venv\" -ForegroundColor Yellow
} else {
    Write-Host "  Creazione virtual environment..." -NoNewline
    python -m venv .venv
    Write-Host " OK" -ForegroundColor Green
}

# Attiva e installa
Write-Host "  Installazione dipendenze da requirements.txt..." -NoNewline
& .\.venv\Scripts\Activate.ps1
pip install --upgrade --quiet pip
pip install -r requirements.txt
Write-Host " OK" -ForegroundColor Green

# Verifica
Write-Host ""
Write-Host "  Verifica:" -ForegroundColor Cyan
python -c "import pandas as pd, openpyxl, matplotlib; print('  pandas', pd.__version__, '| openpyxl', openpyxl.__version__, '| matplotlib', matplotlib.__version__)"

Write-Host ""
Write-Host "=== Setup completato ===" -ForegroundColor Green
Write-Host ""
Write-Host "Prossimi passi:"
Write-Host "  Attiva il venv :  .\.venv\Scripts\Activate.ps1"
Write-Host "  Esegui analisi:   python script\analisi_kpi.py"
Write-Host ""
Read-Host "Premi Invio per chiudere"
