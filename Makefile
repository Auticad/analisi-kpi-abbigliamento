# Makefile — Analisi KPI Abbigliamento
# Uso: make <target>
# Richiede: make, Python 3.9+

PYTHON     = .venv/bin/python
PIP        = .venv/bin/pip
SCRIPT     = script/analisi_kpi.py
DATA_DIR   = dati
VENV       = .venv

.DEFAULT_GOAL := help

.PHONY: help setup run genera-dati clean lint test freeze check

## help: mostra questo messaggio
help:
	@echo ""
	@echo "  Analisi KPI Abbigliamento — Comandi disponibili"
	@echo "  ─────────────────────────────────────────────────"
	@grep -E '^## ' Makefile | sed 's/## /  /'
	@echo ""

## setup: crea il virtual environment e installa le dipendenze
## (Linux/Mac/WSL — su Windows usa setup.bat o setup.ps1)
setup:
	python3 -m venv .venv && .venv/bin/pip install --quiet -r requirements.txt && echo "OK"

## run: esegue lo script di analisi (genera analisi_consolidata_YYYYMMDD.xlsx)
run:
	$(PYTHON) $(SCRIPT)

## genera-dati: rigenera i tre xlsx dei negozi da dati/parametri/ (dati sintetici)
genera-dati:
	$(PYTHON) script/genera_dati.py

## run-output: esegue passando un percorso di output specifico
## Uso: make run-output FILE=dati/analisi_test.xlsx
run-output:
	$(PYTHON) $(SCRIPT) --output $(FILE)

## check: verifica che le dipendenze siano installate e funzionanti
check:
	@$(PYTHON) -c "import pandas, openpyxl, matplotlib; print('OK — pandas', pandas.__version__, '| openpyxl', openpyxl.__version__, '| matplotlib', matplotlib.__version__)"
	@ls $(DATA_DIR)/Negozio_*.xlsx 2>/dev/null && echo "OK — file xlsx sorgente trovati" || echo "WARN — file xlsx non trovati in $(DATA_DIR)/"

## lint: controlla la qualità del codice Python con ruff (opzionale)
lint:
	@command -v ruff &>/dev/null && ruff check $(SCRIPT) || echo "ruff non installato — esegui: pip install ruff"

## test: esegue i test (richiede: pip install -r requirements-dev.txt)
test:
	$(PYTHON) -m pip install --quiet -r requirements-dev.txt && $(PYTHON) -m pytest -q

## freeze: aggiorna requirements.txt con le versioni esatte installate
freeze:
	$(PIP) freeze > requirements.txt
	@echo "requirements.txt aggiornato."

## clean: rimuove file temporanei e __pycache__
clean:
	find . -type d -name __pycache__ -exec rm -rf {} + 2>/dev/null || true
	find . -name "*.pyc" -delete 2>/dev/null || true
	find . -name ".~lock.*.xlsx#" -delete 2>/dev/null || true
	@echo "Pulito."

## clean-output: rimuove i file analisi_consolidata_*.xlsx (mantiene i sorgenti)
clean-output:
	find $(DATA_DIR) -name "analisi_consolidata_*.xlsx" -delete 2>/dev/null || true
	@echo "File di output rimossi (i file sorgente sono intatti)."

## diagram: rigenera il diagramma PNG del workflow n8n
diagram:
	$(PYTHON) -c "\
import subprocess, sys; \
result = subprocess.run([sys.executable, '-c', open('script/genera_png_n8n.py').read()], capture_output=True, text=True); \
print(result.stdout or result.stderr)"
