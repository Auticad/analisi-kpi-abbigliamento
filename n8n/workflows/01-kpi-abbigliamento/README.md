# Workflow: KPI Abbigliamento — Analisi Automatizzata

## Panoramica

Questo workflow n8n automatizza l'intero ciclo di analisi KPI per i tre punti vendita:

1. **Trigger** — schedulato ogni lunedì alle 07:00, oppure manuale
2. **Acquisizione file** — legge i 3 file xlsx dalla cartella `dati/`
3. **Validazione** — verifica presenza file, struttura colonne, valori fuori range
4. **Analisi anomalie** — confronta i valori con le soglie configurate
5. **Intervento Power Query** — se i file hanno problemi strutturali, genera un messaggio dettagliato su cosa correggere manualmente in Power Query/Excel
6. **Esecuzione script Python** — lancia `analisi_kpi.py` e genera il file consolidato
7. **Notifica** — invia email con riepilogo anomalie e link al file di output

## File del workflow

| File | Descrizione |
|---|---|
| `kpi_abbigliamento.json` | Workflow n8n da importare |
| `README.md` | Questa documentazione |

## Prerequisiti

- n8n installato (self-hosted o cloud)
- Node: **Execute Command** abilitato (richiede `executableAllowed: true` in env)
- Python 3.9+ installato sul server n8n
- Percorso cartella `dati/` configurato nelle variabili del workflow
- Nodo Email (SMTP) configurato nelle credenziali n8n

## Come importare

1. Apri n8n → Menu laterale → Workflows → Import from File
2. Seleziona `kpi_abbigliamento.json`
3. Configura le variabili nella sezione `Set Variables` (primo nodo)
4. Salva e attiva il workflow

## Variabili da configurare

```
DATA_DIR         = /percorso/assoluto/Analisi_KPI_abbigliamento/dati
SCRIPT_PATH      = /percorso/assoluto/Analisi_KPI_abbigliamento/script/analisi_kpi.py
EMAIL_RECIPIENT  = email@destinatario.it
SOGLIA_LFL       = -0.05
SOGLIA_MARGINE   = 0.25
SOGLIA_ROTAZIONE = 4.0
```

## Struttura dei nodi (v1.1)

```
[Schedule Trigger]
      |
[Set Variables]
      |
[Genera Nome File Output]   <-- NUOVO: crea analisi_consolidata_YYYYMMDD.xlsx
      |
[Check Files Exist] --> [Error: File Mancante] --> [Email Errore]
      |
[Validate Structure] --> [Parse Validation] --> [Structure OK?]
      |                                               |
      |                               [Genera Istruzioni Power Query] --> [Email PQ]
      |
[Esegui Script Python --output /dati/analisi_consolidata_YYYYMMDD.xlsx]
      |
[Parse Script Output]   <-- estrae OUTPUT_BASENAME dallo stdout
      |
[Componi Report Email]
      |
[Invia Report Email]
```

## Gestione dello storico file

A partire dalla versione 1.1, ogni esecuzione produce un file con nome datato:

```
dati/
  analisi_consolidata_20260106.xlsx   <- lunedì 6 gennaio
  analisi_consolidata_20260113.xlsx   <- lunedì 13 gennaio
  analisi_consolidata_20260120.xlsx   <- lunedì 20 gennaio
  ...
```

Nessun file viene mai sovrascritto. Per pulizia periodica dello storico,
aggiungere un nodo Execute Command a fine workflow che elimina i file più
vecchi di N settimane:

```bash
find /dati/ -name "analisi_consolidata_*.xlsx" -mtime +90 -delete
```

## Note operative

- Se un file xlsx manca o è corrotto, il workflow si ferma e invia una notifica con il nome del file atteso
- Le istruzioni Power Query vengono generate solo se la struttura del file non è quella attesa
- Lo script Python riceve il percorso datato tramite `--output`: non hardcoda mai il nome file
- Per aggiungere un quarto negozio: aggiungere il file nella cartella e modificare la validazione nel nodo `Validate Structure`
