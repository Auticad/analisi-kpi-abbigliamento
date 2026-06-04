# Analisi KPI Abbigliamento

**Tre scenari per automatizzare l'analisi settimanale dei KPI in una catena retail abbigliamento.**

Scenario A: Power Query + Excel · Scenario B: Power BI · Scenario C: Python + n8n

![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat&logo=python&logoColor=white)
![n8n](https://img.shields.io/badge/n8n-workflow-EA4B71?style=flat&logo=n8n&logoColor=white)
![License](https://img.shields.io/badge/license-MIT-green?style=flat)
![Version](https://img.shields.io/badge/version-1.1.0-blue?style=flat)

---

## Sintesi

Questo repository simula una catena a 3 punti vendita con crisi realistiche e differenziate, e dimostra come ridurre il ciclo di analisi settimanale da 2 ore di lavoro manuale a 15 minuti automatizzati — scegliendo lo strumento giusto per il contesto.

Ogni scenario è documentato con guida step-by-step, dati di simulazione, e output verificabile. Il workflow n8n nella cartella `n8n/` implementa il Scenario C in produzione.

---

## Struttura del repository

```
Analisi_KPI_abbigliamento/
│
├── dati/                           # File xlsx di input e output
│   ├── Negozio_A_Centro.xlsx       # Simulazione: crisi stock da aprile
│   ├── Negozio_B_Periferia.xlsx    # Simulazione: crisi personale da giugno
│   ├── Negozio_C_Outlet.xlsx       # Simulazione: crisi margini cronica
│   └── analisi_consolidata_*.xlsx  # Output datato (generato da script)
│
├── script/
│   ├── __init__.py
│   └── analisi_kpi.py              # Script principale Python
│
├── guide/                          # Guide HTML per ogni scenario
│   ├── scenario_A_power_query.html
│   ├── scenario_B_power_bi.html
│   └── scenario_C_python.html
│
├── report/
│   └── relazione_tre_scenari.html  # Relazione con piano d'azione
│
├── n8n/
│   ├── docs/
│   │   ├── guida_workflow_kpi_abbigliamento.html
│   │   ├── workflow_n8n_diagram.png     # Flowchart a colori (2400x4200px)
│   │   └── workflow_n8n_diagram.mermaid # Sorgente Mermaid
│   └── workflows/
│       └── 01-kpi-abbigliamento/
│           ├── kpi_abbigliamento.json   # Workflow n8n da importare
│           └── README.md
│
├── .venv/                          # Virtual environment (non versionato)
├── .gitignore
├── .env.example
├── ABOUT.md
├── CHANGELOG.md
├── LICENSE
├── Makefile
├── pyproject.toml
├── requirements.txt
└── setup.sh
```

---

## Installazione rapida

```bash
git clone https://github.com/Auticad/analisi-kpi-abbigliamento
cd analisi-kpi-abbigliamento
```

**Windows** (Prompt dei comandi o doppio click):

```bat
setup.bat
```

**Windows** (PowerShell):

```powershell
.\setup.ps1
```

**Linux / macOS / WSL**:

```bash
bash setup.sh
```

**Manuale su qualsiasi sistema:**

```bash
python -m venv .venv
.venv\Scripts\activate      # Windows
# source .venv/bin/activate # Linux/Mac
pip install -r requirements.txt
```

---

## Utilizzo

### Esecuzione script (Scenario C)

```bash
# Genera analisi_consolidata_YYYYMMDD.xlsx nella cartella dati/
python script/analisi_kpi.py

# Con percorso di output specificato (usato da n8n)
python script/analisi_kpi.py --output dati/analisi_consolidata_20260604.xlsx

# Tramite Makefile
make run
```

**Output console:**

```
============================================================
  ANALISI KPI ABBIGLIAMENTO - Scenario C (Python)
  04/06/2026 09:50:07
  Output: analisi_consolidata_20260604.xlsx
============================================================

  Caricamento: Negozio_A_Centro.xlsx
    OK -- 12 righe, fatturato totale: EUR 1,082,000
  ...
  [OK] Riepilogo Mensile
  [OK] Anomalie e Allerte
  [OK] Benchmark Negozi
  [OK] Trend Mensile
  [OK] Interventi Consigliati

  OUTPUT_FILE=.../dati/analisi_consolidata_20260604.xlsx
  OUTPUT_BASENAME=analisi_consolidata_20260604.xlsx
============================================================
```

### Comandi Makefile

```bash
make help         # Lista tutti i comandi disponibili
make setup        # Crea venv e installa dipendenze
make run          # Esegue l'analisi
make check        # Verifica dipendenze e file xlsx sorgente
make clean        # Rimuove __pycache__ e file temporanei
make clean-output # Rimuove i file analisi_consolidata_*.xlsx
make freeze       # Aggiorna requirements.txt con versioni esatte
```

---

## I tre scenari

### Scenario A — Power Query + Excel

**Quando usarlo:** team piccoli, 2–5 negozi, setup in meno di un giorno, nessun costo aggiuntivo.

Power Query importa, pulisce e consolida i dati dei 3 negozi in automatico. Al lunedì mattina: apri il file master, clicca _Aggiorna tutto_, leggi il riepilogo.

→ Guida completa: `guide/scenario_A_power_query.html`

### Scenario B — Power BI

**Quando usarlo:** team di 3+ persone, 5+ negozi, management non tecnico che accede in autonomia.

4 report ottimizzati: Sales Overview, Stock & Margine, Efficienza Personale, Conversion Rate. Misure DAX, alert automatici su KPI critici, condivisione via URL o Teams.

→ Guida completa: `guide/scenario_B_power_bi.html`

### Scenario C — Python (+ n8n)

**Quando usarlo:** automazione completa, nessun costo di licenza, integrazione in pipeline dati, base per analisi ML future.

Lo script legge i 3 xlsx, calcola i KPI, segnala le anomalie rispetto a soglie configurabili e produce un file consolidato con nome datato (`analisi_consolidata_YYYYMMDD.xlsx`). Il workflow n8n lo esegue ogni lunedì alle 07:00.

→ Guida completa: `guide/scenario_C_python.html`

---

## Scenari di crisi simulati

I 3 file xlsx replicano situazioni plausibili nel retail abbigliamento italiano (anno 2025):

| Negozio           | Crisi specifica               | Periodo           | KPI più impattato                       |
| ----------------- | ----------------------------- | ----------------- | --------------------------------------- |
| A — Centro Milano | Eccesso stock, sconti forzati | Aprile → Dicembre | Margine: 52% → 35%; Rotazione: 10x → 4x |
| B — Periferia CC  | Turnover personale senior     | Giugno → Dicembre | Ore: -32%; Fatt/Ora: 97 → 79 EUR        |
| C — Outlet        | Margini cronici 12–19%        | Tutto l'anno      | Margine medio: 16,5%; Sconto: 38–48%    |
| **Tutti**         | Calo conversion rate -15%     | Luglio → Dicembre | LFL: negativo su tutti e 3              |

---

## Workflow n8n

Il workflow automatizza il Scenario C in produzione:

```
Trigger Lunedì 07:00
  → Set Variables
  → [NEW] Genera Nome File Output (analisi_consolidata_YYYYMMDD.xlsx)
  → Check Files Exist
  → Files OK?
      ✅ TRUE  → Validate Structure
                  → Structure OK?
                      ✅ TRUE  → Esegui Script Python --output OUTPUT_PATH
                                  → Parse Output → Componi Email → Invia Email
                      ❌ FALSE → Genera Istruzioni Power Query → Email PQ
      ❌ FALSE → Error File Mancante → Email Errore (include nome file atteso)
```

**Import:** n8n Desktop/Cloud → Workflows → Import from File → `n8n/workflows/01-kpi-abbigliamento/kpi_abbigliamento.json`

**Prerequisiti n8n:** Python 3.9+ sul server, `pip install -r requirements.txt`, credenziali SMTP configurate.

→ Guida completa: `n8n/docs/guida_workflow_kpi_abbigliamento.html`

---

## Struttura del file di output

Il file `analisi_consolidata_YYYYMMDD.xlsx` contiene 5 fogli:

| Foglio                 | Contenuto                                          | Uso principale              |
| ---------------------- | -------------------------------------------------- | --------------------------- |
| Riepilogo Mensile      | Matrice mese × KPI × negozio, codice colore        | Lettura rapida del lunedì   |
| Anomalie e Allerte     | Lista tabellare di tutte le violazioni di soglia   | Prioritizzazione interventi |
| Benchmark Negozi       | Confronto annuale con best practice di riferimento | Presentazione management    |
| Trend Mensile          | Dati mensili + grafico fatturato                   | Base per presentazioni      |
| Interventi Consigliati | Piano d'azione per negozio con priorità            | Report operativo            |

---

## Soglie di allerta configurabili

Definite nel dizionario `SOGLIE` in `analisi_kpi.py`:

| KPI               | Soglia allerta | Soglia critica |
| ----------------- | -------------- | -------------- |
| LFL %             | < -5%          | —              |
| Tasso Conversione | < 15%          | —              |
| Margine Lordo %   | < 25%          | < 15%          |
| Rotazione Stock   | < 4x/anno      | —              |
| Sconto Medio %    | > 30%          | —              |
| Fatturato/Ora     | < 100 EUR      | —              |

---

## Dipendenze

```
Python 3.9+
pandas    >= 2.0.0    # manipolazione dati tabulari
openpyxl  >= 3.1.0    # lettura/scrittura xlsx
matplotlib >= 3.7.0   # generazione diagramma PNG (opzionale)
```

---

## About

Questo progetto nasce da una domanda concreta: quanto tempo ci vuole davvero per passare dalla raccolta manuale dei KPI di 3 negozi a un sistema che produce un'analisi leggibile ogni lunedì mattina in 15 minuti?

La risposta dipende dallo strumento scelto. Il repository dimostra tre percorsi reali con dati simulati che replicano scenari di crisi plausibili nel retail abbigliamento italiano. Non è un tutorial generico: ogni scenario ha tempi di setup stimati, pro e contro concreti, e una raccomandazione finale motivata. Il workflow n8n aggiunge il livello di automazione completa — dall'acquisizione del file all'email di report — senza intervento umano.

**Cosa dimostra tecnicamente:**

| Competenza                   | Dove si vede                                                                |
| ---------------------------- | --------------------------------------------------------------------------- |
| Python (pandas, openpyxl)    | `script/analisi_kpi.py` — 600 righe, 5 fogli di output, argomento CLI       |
| Data modeling retail         | 18 KPI per negozio, 3 scenari di crisi + crisi comune, soglie configurabili |
| Excel (Power Query, formule) | 3 file xlsx con 87 formule ciascuno, 0 errori, codice colore standard       |
| Automazione n8n              | Workflow 16 nodi, 3 rami, parsing stdout strutturato, storico datato        |
| Visualizzazione              | Diagramma matplotlib 2400×4200px + sorgente Mermaid                         |
| Struttura repository         | pyproject.toml, Makefile, setup.bat/ps1, .gitignore                         |

**Autore:** Pietro Cammise — Data &BI Analyst

GitHub: [Auticad](https://github.com/Auticad) · Portfolio: [auticad.github.io/cv_cammise](https://auticad.github.io/cv_cammise/) · Email: pcammise@gmail.com

---

## Licenza

[MIT](LICENSE) — libero da usare, modificare e distribuire con attribuzione.
