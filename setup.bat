@echo off
REM setup.bat — Setup ambiente virtuale su Windows
REM Uso: doppio click oppure da Prompt dei comandi: setup.bat

echo.
echo === Analisi KPI Abbigliamento — Setup ===
echo.

REM Verifica Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERRORE: Python non trovato.
    echo Scarica Python 3.9+ da https://python.org/downloads
    echo Assicurati di spuntare "Add Python to PATH" durante l'installazione.
    pause
    exit /b 1
)

echo Python trovato:
python --version

REM Crea virtual environment
if exist .venv (
    echo Virtual environment gia' esistente in .venv\
) else (
    echo Creazione virtual environment...
    python -m venv .venv
    echo OK
)

REM Attiva venv e installa dipendenze
echo Installazione dipendenze...
call .venv\Scripts\activate.bat
pip install --upgrade --quiet pip
pip install -r requirements.txt

REM Verifica
echo.
echo Verifica installazione:
python -c "import pandas, openpyxl, matplotlib; print('  pandas', pandas.__version__, '| openpyxl', openpyxl.__version__, '| matplotlib', matplotlib.__version__)"

echo.
echo === Setup completato ===
echo.
echo Prossimi passi:
echo   Attiva il venv:   .venv\Scripts\activate
echo   Esegui analisi:   python script\analisi_kpi.py
echo.
pause
