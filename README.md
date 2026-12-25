# Analisi KPI Abbigliamento

**Tre modi per automatizzare l'analisi settimanale dei KPI di una piccola catena di negozi di abbigliamento, pensati per chi gestisce o analizza la rete: responsabile di area, controller, analista.**

Scenario A: Power Query + Excel · Scenario B: Power BI · Scenario C: Python + n8n

**[Pagina del progetto](https://auticad.github.io/analisi-kpi-abbigliamento/)** · **[Guide](guide/)** · **[Relazione sui tre scenari](report/relazione_tre_scenari.html)**

![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat&logo=python&logoColor=white)
![n8n](https://img.shields.io/badge/n8n-workflow-EA4B71?style=flat&logo=n8n&logoColor=white)
![License](https://img.shields.io/badge/license-MIT-green?style=flat)
![Version](https://img.shields.io/badge/version-1.1.0-blue?style=flat)

> **Dati sintetici.** Tutti i dati sono simulati con l'aiuto di strumenti di intelligenza artificiale: nessun dato proviene da aziende reali e i nomi dei negozi sono inventati.

> **Summary (EN).** Three ways to automate a weekly KPI review for a small apparel retail chain, using fully synthetic data: Excel with Power Query (guide), Power BI (guide and .pbix file) and Python with an n8n workflow (working code). The Python script reads three store workbooks, flags threshold breaches and writes a consolidated five-sheet Excel file; the n8n workflow runs it every Monday at 07:00 and emails the report. Documentation is in Italian.

---

## Sintesi

Il repository simula una catena di 3 punti vendita con crisi differenziate e confronta tre strumenti per automatizzare l'analisi del lunedì mattina, oggi fatta a mano. L'ipotesi di partenza è un ciclo manuale di circa 2 ore (stima, non misurata). Lo script Python elabora i tre file in circa 1 secondo (misura del 19/12/2026 in un ambiente di prova).

Che cosa c'è nel repository, scenario per scenario:

| Scenario | Strumento | Contenuto |
| -------- | --------- | --------- |
| A | Power Query + Excel | Guida passo-passo (`guide/scenario_A_power_query.html`); i 3 file dei negozi contengono già le formule dei KPI |
| B | Power BI | Guida (`guide/scenario_B_power_bi.html`) e file `.pbix` con 4 pagine (`powerbi/Analisi_KPI_Abbigliamento.pbix`), misure DAX e query Power Query |
| C | Python + n8n | Codice funzionante (`script/analisi_kpi.py`) e workflow n8n importabile |

---

## Struttura del repository

```
analisi-kpi-abbigliamento/
│
├── dati/                           # File xlsx di input e output
│   ├── Negozio_A_Centro.xlsx       # Simulazione: crisi stock da aprile
│   ├── Negozio_B_Periferia.xlsx    # Simulazione: crisi personale da giugno
│   ├── Negozio_C_Outlet.xlsx       # Simulazione: crisi margini cronica
│   ├── analisi_consolidata.xlsx    # Esempio di output (lo script lo genera con data nel nome)
│   └── parametri/                  # Tabelle da cui si rigenerano i tre xlsx dei negozi
│       ├── negozio_a.csv · negozio_b.csv · negozio_c.csv   # 12 mesi di dati di input
│       └── negozi.json             # Titoli e scheda INFO di ogni negozio
│
├── script/
│   ├── __init__.py
│   ├── analisi_kpi.py              # Script principale Python
│   └── genera_dati.py              # Rigenera i tre xlsx dei negozi dalle tabelle in dati/parametri/
│
├── tests/                          # Test pytest (analisi + riproducibilità dei dati)
│
├── powerbi/                        # Scenario B: file Power BI e sorgenti
│   ├── Analisi_KPI_Abbigliamento.pbix
│   ├── misure.dax                  # 17 misure DAX + query di controllo
│   ├── query.m                     # Query Power Query
│   └── tema.json                   # Colori dei negozi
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
│   │   ├── workflow_n8n_diagram.png     # Flowchart del workflow (2421x4221 px)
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
├── LICENSE
├── Makefile
├── pyproject.toml
├── requirements.txt
└── setup.sh · setup.ps1 · setup.bat
```

---

## Dati sintetici riproducibili

I tre file dei negozi non sono dati reali: sono costruiti a tavolino per mostrare tre crisi diverse. Per renderli verificabili e modificabili, i valori di input (fatturato, scontrini, ingressi, UPT, sconto, margine, stock, ore, resi e la nota di ogni mese) sono salvati in tabelle leggibili in `dati/parametri/`. Lo script `script/genera_dati.py` le trasforma negli xlsx, aggiungendo formule, totali, legenda, formattazione e scheda INFO.

```bash
python script/genera_dati.py                       # riscrive i tre file in dati/
python script/genera_dati.py --output-dir /tmp/x   # scrive in un'altra cartella
python script/genera_dati.py --no-ricalcolo        # non ricalcola le formule con LibreOffice
```

- Per cambiare uno scenario basta modificare il CSV del negozio e rigenerare.
- Se LibreOffice è installato le formule vengono ricalcolate, così i file contengono anche i valori e si leggono con pandas senza aprirli in Excel. Senza LibreOffice Excel le calcola all'apertura.
- Un test (`tests/test_genera_dati.py`) rigenera i file e li confronta cella per cella con quelli in `dati/`: valori, formule, formati, colori, bordi, larghezze. Se si modifica un xlsx a mano senza aggiornare la tabella, il test fallisce.
- La colonna `stato` del CSV (`normale`, `specifica`, `combinata`) decide il colore della riga.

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
make genera-dati  # Rigenera i tre xlsx dei negozi da dati/parametri/
make test         # Esegue i test
make check        # Verifica dipendenze e file xlsx sorgente
make clean        # Rimuove __pycache__ e file temporanei
make clean-output # Rimuove i file analisi_consolidata_*.xlsx
make freeze       # Aggiorna requirements.txt con versioni esatte
```

---

## I tre scenari

### Scenario A — Power Query + Excel

**Quando usarlo:** team piccoli, 2–5 negozi, setup in meno di un giorno, nessun costo aggiuntivo.

La guida spiega come far importare, pulire e consolidare a Power Query i dati dei 3 negozi: il lunedì mattina si apre il file master, si clicca _Aggiorna tutto_ e si legge il riepilogo.

→ Guida completa: `guide/scenario_A_power_query.html`

### Scenario B — Power BI

**Quando usarlo:** team di 3+ persone, 5+ negozi, management non tecnico che accede in autonomia.

La guida descrive la costruzione del modello e dei 4 report (Sales Overview, Stock & Margine, Efficienza Personale, Conversione & Traffico), le misure DAX, gli alert sui KPI critici e la condivisione via URL o Teams. Il file `.pbix` realizzato seguendo la guida è nella cartella `powerbi/`.

Per aprirlo: Power BI Desktop, poi *Trasforma dati → Gestisci parametri* e imposta `pCartella` sul percorso della cartella `dati/` del repository sul tuo computer. Il file contiene già i dati importati; per ricaricarli dai file xlsx usa *Aggiorna* dopo aver impostato il parametro.

| File | Contenuto |
| ---- | --------- |
| `powerbi/Analisi_KPI_Abbigliamento.pbix` | Report a 4 pagine (1280×720) con modello, relazioni e misure |
| `powerbi/misure.dax` | 17 misure DAX e due query di controllo, da eseguire nella vista query DAX |
| `powerbi/query.m` | Le tre query Power Query (funzione di caricamento, `KPI_Tutti`, `Dim_Negozio`) |
| `powerbi/tema.json` | Tema con i colori dei negozi: Centro Milano `#257DE0`, Periferia CC `#F47230`, Outlet `#00B894` |

Le soglie 6 (rotazione stock) e 100 € (fatturato per ora) sono riferimenti illustrativi, non ricavati dai dati. Il file non contiene gli ingressi dell'anno precedente, quindi non permette di attribuire il calo del fatturato al traffico o alla conversione.

![Sales Overview](docs/img/pbi-01-sales-overview.png)

![Stock e Margine](docs/img/pbi-02-stock-margine.png)

![Efficienza Personale](docs/img/pbi-03-efficienza-personale.png)

![Conversione e Traffico](docs/img/pbi-04-conversione-traffico.png)

→ Guida completa: `guide/scenario_B_power_bi.html`

### Scenario C — Python (+ n8n)

**Quando usarlo:** automazione completa, nessun costo di licenza, integrazione in pipeline dati, base per analisi ML future.

Lo script legge i 3 xlsx, calcola i KPI, segnala le anomalie rispetto a soglie configurabili e produce un file consolidato con nome datato (`analisi_consolidata_YYYYMMDD.xlsx`). Il workflow n8n lo esegue ogni lunedì alle 07:00 (cron `0 7 * * 1`).

→ Guida completa: `guide/scenario_C_python.html`

---

## Scenari di crisi simulati

I 3 file xlsx replicano situazioni plausibili nel retail abbigliamento italiano (anno 2025):

| Negozio           | Crisi specifica               | Periodo           | KPI più impattato                       |
| ----------------- | ----------------------------- | ----------------- | --------------------------------------- |
| A — Centro Milano | Eccesso stock, sconti forzati | Aprile → Dicembre | Margine: 52% → 35%; Rotazione: 10x → 4x |
| B — Periferia CC  | Turnover personale senior     | Giugno → Dicembre | Ore: da 678 (gen-mag) a 450 (ago), -34%; LFL: -10% a dic |
| C — Outlet        | Margini cronici 12–19%        | Tutto l'anno      | Margine medio: 16,6%; Sconto: 36–48%    |
| **Tutti**         | LFL negativo (conversione stabile) | Giugno/Luglio → Dicembre | A e B da giugno, C da luglio       |

---

## Workflow n8n

Il workflow automatizza lo Scenario C:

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

<p align="center"><img src="n8n/docs/workflow_n8n_diagram.png" alt="Diagramma del workflow n8n: 16 nodi e 3 rami" width="380"></p>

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

### Esempio di output

Estratti del file generato dallo script (dati sintetici).

![Riepilogo KPI mensili](docs/img/riepilogo-kpi-mensili.png)

![Benchmark annuale dei negozi](docs/img/benchmark-annuale.png)

![Trend mensile del fatturato](docs/img/trend-mensile.png)

![Anomalie e allerte](docs/img/anomalie.png)

![Piano di intervento](docs/img/piano-di-intervento.png)

Il testo di ogni intervento è calcolato dai dati; le citazioni tra virgolette sono note del negozio presenti nel file di input.

I valori della colonna «Best practice» del benchmark sono riferimenti indicativi, non derivano da una fonte citata.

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

## Test

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```

I test (cartella `tests/`) verificano i totali per negozio, i KPI derivati, le soglie, la generazione del file con 5 fogli che i testi di «Interventi Consigliati» siano calcolati dai dati e non scritti a mano e che i tre xlsx dei negozi coincidano con quelli rigenerati da `dati/parametri/`. Sono eseguiti anche da GitHub Actions (`.github/workflows/tests.yml`) su Python 3.9 e 3.12.

---

## Limiti noti

- I dati sono sintetici e generati con un assistente AI: i risultati mostrano il funzionamento degli strumenti, non fatti reali.
- Nei file xlsx le note della colonna «Note Anomalie» sono testo di scenario, inserite a mano. Lo script le cita come «Nota del negozio» e non le usa come misure.
- Nella nota di dicembre del negozio A compare una perdita stimata di 180.000 EUR che non è ricavabile dai dati.
- «LFL % Medio» del benchmark è la media dei valori mensili, non il confronto sul totale annuo (A -5,5%, B -5,0%, C -1,8% sul totale).
- La stima di 2 ore di lavoro manuale non è una misura.

---

## About

**Che cosa risolve.** Chi segue più negozi rifà ogni settimana lo stesso lavoro: raccogliere i file, ricalcolare i KPI, cercare a mano le anomalie. Il progetto mostra tre modi per automatizzarlo e aiuta a scegliere quello adatto alla dimensione del team, con pro e contro e una raccomandazione finale.

**Per chi è.** Per chi lavora in analisi retail o controllo di gestione e vuole confrontare Excel con Power Query, Power BI e Python con n8n; per chi valuta la mia impostazione di lavoro su un caso completo, dai dati al report via email.

**Che cosa è e che cosa non è.** Solo lo Scenario C è implementato (script e workflow verificati: lo script gira sui tre file inclusi e produce il file consolidato). Gli Scenari A e B sono guide. Non è un prodotto in uso presso un'azienda e i dati sono simulati.

**Cosa dimostra tecnicamente:**

| Competenza                   | Dove si vede                                                                |
| ---------------------------- | --------------------------------------------------------------------------- |
| Python (pandas, openpyxl)    | `script/analisi_kpi.py` — circa 600 righe, 5 fogli di output, argomento CLI |
| Data modeling retail         | 16 KPI mensili per negozio, 3 scenari di crisi + crisi comune, soglie configurabili |
| Excel (Power Query, formule) | 3 file xlsx con 87 formule ciascuno, 0 errori, codice colore standard       |
| Automazione n8n              | Workflow 16 nodi, 3 rami, parsing stdout strutturato, storico datato        |
| Visualizzazione              | Diagramma del workflow (PNG 2421×4221 px) + sorgente Mermaid                |
| Struttura repository         | pyproject.toml, Makefile, setup.bat/ps1/sh, .gitignore                      |

**Autore:** Pietro Cammise — Data & BI Analyst · Java & AI Developer

CV: [auticad.github.io/cv_cammise](https://auticad.github.io/cv_cammise) · Portfolio: [auticad.github.io/CV-Portfolio-Web](https://auticad.github.io/CV-Portfolio-Web/) · GitHub: [Auticad](https://github.com/Auticad) · LinkedIn: [pietrocammise](https://www.linkedin.com/in/pietrocammise) · Email: pietro_cam@hotmail.com

---

## Licenza

[MIT](LICENSE) — libero da usare, modificare e distribuire con attribuzione.
