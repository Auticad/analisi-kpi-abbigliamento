# -*- coding: utf-8 -*-
"""
analisi_kpi.py
==============
Scenario C — Analisi KPI Abbigliamento con Python
Legge i 3 file xlsx dei punti vendita e produce un file consolidato
con analisi, benchmark e segnalazione anomalie.

Prerequisiti:
    pip install pandas openpyxl xlsxwriter

Uso:
    python analisi_kpi.py
    python analisi_kpi.py --output /percorso/analisi_consolidata_20260604.xlsx

Output:
    analisi_consolidata_YYYYMMDD.xlsx  (nella cartella dati/)
    Il nome include la data di esecuzione per mantenere uno storico.
    Se viene passato --output, usa il percorso specificato (usato da n8n).
"""

import os
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from datetime import datetime

# ── ARGOMENTI CLI ────────────────────────────────────────────────────────────
def get_output_arg():
    """
    Legge l'argomento --output/-o da sys.argv senza argparse.
    Compatibile con chiamate da n8n (Execute Command) e da terminale.
    Uso: python analisi_kpi.py --output /percorso/file_20260604.xlsx
    """
    argv = sys.argv[1:]
    for i, arg in enumerate(argv):
        if arg in ("--output", "-o") and i + 1 < len(argv):
            return argv[i + 1]
        if arg.startswith("--output="):
            return arg.split("=", 1)[1]
    return None

# ── CONFIG ──────────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "..", "dati")

# Il nome di default include la data: analisi_consolidata_YYYYMMDD.xlsx
_today = datetime.now().strftime("%Y%m%d")
OUTPUT_FILE_DEFAULT = os.path.join(DATA_DIR, f"analisi_consolidata_{_today}.xlsx")

FILES = {
    "Negozio A - Centro":     "Negozio_A_Centro.xlsx",
    "Negozio B - Periferia":  "Negozio_B_Periferia.xlsx",
    "Negozio C - Outlet":     "Negozio_C_Outlet.xlsx",
}

MONTHS = ["Gennaio","Febbraio","Marzo","Aprile","Maggio","Giugno",
          "Luglio","Agosto","Settembre","Ottobre","Novembre","Dicembre"]

# Soglie di allerta (configurabili)
SOGLIE = {
    "lfl_min":            -0.05,   # LFL peggiore di -5%: allerta
    "conv_min":           0.15,    # Tasso conversione < 15%: allerta
    "margine_min":        0.25,    # Margine lordo < 25%: allerta
    "margine_critico":    0.15,    # Margine lordo < 15%: critico
    "rotazione_min":      4.0,     # Rotazione stock < 4x/anno: allerta
    "sconto_max":         0.30,    # Sconto medio > 30%: allerta
    "fatt_ora_min":       100.0,   # Fatturato/ora < 100 EUR: allerta
}

# ── PALETTE ─────────────────────────────────────────────────────────────────
C_H_BG = "1F3864"; C_H_FG = "FFFFFF"
C_OK   = "E2EFDA"; C_WARN = "FFF2CC"; C_ALERT = "FFE0CC"; C_CRIT = "FFCCCC"
C_ALT  = "EDF2FA"
C_IN   = "0000FF"; C_FM   = "000000"; C_RED  = "C00000"; C_GRN  = "375623"

def tb(color="BFBFBF"):
    s = Side(style='thin', color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def hdr(ws, row, col, text, bg=C_H_BG, fg=C_H_FG, size=10, wrap=True):
    c = ws.cell(row, col)
    c.value = text
    c.font = Font(name="Arial", bold=True, color=fg, size=size)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    c.border = tb()
    return c

def cel(ws, row, col, value, fg=C_FM, bold=False, nf="General",
        ha="right", bg=None, size=9, italic=False, wrap=False):
    c = ws.cell(row, col)
    c.value = value
    c.font = Font(name="Arial", color=fg, bold=bold, size=size, italic=italic)
    c.alignment = Alignment(horizontal=ha, vertical="center", wrap_text=wrap)
    c.number_format = nf
    c.border = tb()
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    return c

def kpi_color(kpi, value):
    """Restituisce il colore di background in base al KPI e al valore."""
    s = SOGLIE
    if kpi == "LFL %":
        if value < s["lfl_min"]: return C_ALERT
        if value < 0: return C_WARN
        return C_OK
    if kpi == "Tasso Conv. %":
        if value < s["conv_min"]: return C_ALERT
        return C_OK
    if kpi == "Margine Lordo %":
        if value < s["margine_critico"]: return C_CRIT
        if value < s["margine_min"]: return C_ALERT
        return C_OK
    if kpi == "Rotazione Stock":
        if value < s["rotazione_min"]: return C_ALERT
        return C_OK
    if kpi == "Sconto %":
        if value > s["sconto_max"]: return C_ALERT
        return C_OK
    if kpi == "Fatt/Ora":
        if value < s["fatt_ora_min"]: return C_WARN
        return C_OK
    return None

# ── LETTURA DATI ─────────────────────────────────────────────────────────────
def load_store(path, store_name):
    """Legge il foglio KPI_Mensili dal file xlsx e restituisce un DataFrame."""
    try:
        df = pd.read_excel(path, sheet_name=0, header=1, nrows=12)
    except Exception as e:
        print(f"  ERRORE lettura {path}: {e}")
        return None

    # Rinomina colonne attese
    col_map = {
        df.columns[0]:  "Mese",
        df.columns[1]:  "Fatturato",
        df.columns[2]:  "Fatturato_PY",
        df.columns[4]:  "Scontrini",
        df.columns[5]:  "Ingressi",
        df.columns[8]:  "UPT",
        df.columns[10]: "Sconto_pct",
        df.columns[11]: "Margine_pct",
        df.columns[12]: "Stock",
        df.columns[14]: "Ore",
        df.columns[16]: "Resi_pct",
    }
    if len(df.columns) > 17:
        col_map[df.columns[17]] = "Note"
    df = df.rename(columns=col_map)

    # Calcola KPI derivati
    df["LFL_pct"]      = (df["Fatturato"] - df["Fatturato_PY"]) / df["Fatturato_PY"]
    df["Conv_pct"]     = df["Scontrini"] / df["Ingressi"]
    df["Scontrino_M"]  = df["Fatturato"] / df["Scontrini"]
    df["Rotazione"]    = df["Fatturato"] * 12 / df["Stock"]
    df["Fatt_ora"]     = df["Fatturato"] / df["Ore"]
    df["Negozio"]      = store_name
    df["Mese_num"]     = range(1, 13)
    return df

# ── SHEET: RIEPILOGO MENSILE PER NEGOZIO ────────────────────────────────────
def sheet_mensile(wb, df_all):
    ws = wb.create_sheet("Riepilogo Mensile")
    ws.sheet_view.showGridLines = False

    # Titolo
    ws.merge_cells("A1:Q1")
    c = ws["A1"]
    c.value = "RIEPILOGO KPI MENSILI — TUTTI I PUNTI VENDITA 2025"
    c.font = Font(name="Arial", bold=True, size=13, color=C_H_FG)
    c.fill = PatternFill("solid", fgColor=C_H_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    stores = df_all["Negozio"].unique()
    cols_kpi = ["Fatturato","LFL_pct","Conv_pct","Scontrino_M",
                "Sconto_pct","Margine_pct","Stock","Rotazione","Fatt_ora"]
    kpi_labels = ["Fatturato (EUR)","LFL %","Conv. %","Scontr. Medio",
                  "Sconto %","Margine %","Stock","Rotazione","Fatt/Ora"]
    nfmts = ["#,##0","0.0%","0.0%","#,##0.00","0.0%","0.0%","#,##0","0.0","#,##0.00"]
    kpi_names = ["LFL %","Tasso Conv. %","Margine Lordo %","Rotazione Stock","Sconto %","Fatt/Ora"]
    kpi_check_map = {
        "LFL_pct":    "LFL %",
        "Conv_pct":   "Tasso Conv. %",
        "Margine_pct":"Margine Lordo %",
        "Rotazione":  "Rotazione Stock",
        "Sconto_pct": "Sconto %",
        "Fatt_ora":   "Fatt/Ora",
    }

    # Header riga 2
    hdr(ws,2,1,"Mese")
    col = 2
    for store in stores:
        ws.merge_cells(start_row=2, start_column=col,
                       end_row=2, end_column=col+len(cols_kpi)-1)
        hdr(ws,2,col,store,bg="2E4057")
        for ki,lbl in enumerate(kpi_labels):
            hdr(ws,3,col+ki,lbl,bg="3B5068",size=8)
        col += len(cols_kpi)
    ws.row_dimensions[2].height = 32
    ws.row_dimensions[3].height = 38

    # Dati mensili
    for mi, month in enumerate(MONTHS):
        er = mi + 4
        ws.row_dimensions[er].height = 18
        bg_row = C_ALT if mi % 2 == 0 else "FFFFFF"
        cel(ws,er,1,month,bold=True,ha="left",bg=bg_row,fg=C_FM)
        col = 2
        for store in stores:
            df_s = df_all[df_all["Negozio"]==store].sort_values("Mese_num")
            row = df_s.iloc[mi]
            for ki,(kpi_col,nf) in enumerate(zip(cols_kpi,nfmts)):
                val = row[kpi_col]
                kpi_name = kpi_check_map.get(kpi_col, None)
                bg = kpi_color(kpi_name, val) if kpi_name else bg_row
                cel(ws,er,col+ki,val,nf=nf,bg=bg or bg_row)
            col += len(cols_kpi)

    # Totale/Media
    tr = 16
    cel(ws,tr,1,"MEDIA ANNUA",bold=True,ha="left",bg="D9E1F2",fg=C_FM)
    col = 2
    for store in stores:
        df_s = df_all[df_all["Negozio"]==store]
        avgs = {
            "Fatturato":  df_s["Fatturato"].sum(),
            "LFL_pct":    df_s["LFL_pct"].mean(),
            "Conv_pct":   df_s["Conv_pct"].mean(),
            "Scontrino_M":df_s["Scontrino_M"].mean(),
            "Sconto_pct": df_s["Sconto_pct"].mean(),
            "Margine_pct":df_s["Margine_pct"].mean(),
            "Stock":      df_s["Stock"].mean(),
            "Rotazione":  df_s["Rotazione"].mean(),
            "Fatt_ora":   df_s["Fatt_ora"].mean(),
        }
        for ki,(kpi_col,nf) in enumerate(zip(cols_kpi,nfmts)):
            val = avgs[kpi_col]
            kpi_name = kpi_check_map.get(kpi_col, None)
            bg = kpi_color(kpi_name, val) if kpi_name else "D9E1F2"
            c = cel(ws,tr,col+ki,val,bold=True,nf=nf,bg=bg or "D9E1F2")
        col += len(cols_kpi)

    # Larghezze colonne
    ws.column_dimensions["A"].width = 14
    base_widths = [12,9,9,12,9,10,11,10,11]
    col = 2
    for store in stores:
        for ki,w in enumerate(base_widths):
            ws.column_dimensions[get_column_letter(col+ki)].width = w
        col += len(cols_kpi)

    ws.freeze_panes = "B4"
    return ws

# ── SHEET: ANOMALIE ──────────────────────────────────────────────────────────
def sheet_anomalie(wb, df_all):
    ws = wb.create_sheet("Anomalie e Allerte")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "ANOMALIE E ALLERTE KPI — ANALISI 2025"
    c.font = Font(name="Arial", bold=True, size=13, color=C_H_FG)
    c.fill = PatternFill("solid", fgColor="C00000")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    heads = ["Negozio","Mese","KPI","Valore","Soglia","Tipo Allerta"]
    for ci,h in enumerate(heads,1):
        hdr(ws,2,ci,h)

    row = 3
    for store in df_all["Negozio"].unique():
        df_s = df_all[df_all["Negozio"]==store].sort_values("Mese_num")
        for mi, r in df_s.iterrows():
            month = MONTHS[int(r["Mese_num"])-1]
            checks = [
                ("LFL %",         r["LFL_pct"],    SOGLIE["lfl_min"],       "LFL negativo >5%"),
                ("Tasso Conv. %",  r["Conv_pct"],   SOGLIE["conv_min"],       "Conversione bassa"),
                ("Margine %",      r["Margine_pct"],SOGLIE["margine_critico"],"Margine CRITICO"),
                ("Margine %",      r["Margine_pct"],SOGLIE["margine_min"],    "Margine sotto soglia"),
                ("Rotazione Stock",r["Rotazione"],  SOGLIE["rotazione_min"],  "Rotazione stock lenta"),
                ("Sconto %",       r["Sconto_pct"], SOGLIE["sconto_max"],     "Sconto eccessivo"),
                ("Fatt/Ora",       r["Fatt_ora"],   SOGLIE["fatt_ora_min"],   "Produttivita bassa"),
            ]
            for kpi,val,soglia,tipo in checks:
                is_alert = False
                if kpi in ("Rotazione Stock","Fatt/Ora","Tasso Conv. %"):
                    is_alert = (val < soglia)
                elif kpi == "Sconto %":
                    is_alert = (val > soglia)
                elif kpi == "LFL %":
                    is_alert = (val < soglia)
                elif kpi == "Margine %" and tipo == "Margine CRITICO":
                    is_alert = (val < SOGLIE["margine_critico"])
                elif kpi == "Margine %" and tipo == "Margine sotto soglia":
                    is_alert = (SOGLIE["margine_critico"] <= val < SOGLIE["margine_min"])

                if is_alert:
                    if "CRITICO" in tipo:
                        bg = C_CRIT; label = "CRITICO"
                    else:
                        bg = C_ALERT; label = "ALLERTA"

                    cel(ws,row,1,store,ha="left",bg=bg,bold=True,fg="922B21")
                    cel(ws,row,2,month,ha="left",bg=bg)
                    cel(ws,row,3,kpi,ha="left",bg=bg)

                    nf = "0.0%" if "%" in kpi else "0.0"
                    cel(ws,row,4,val,nf=nf,bg=bg)
                    cel(ws,row,5,soglia,nf=nf,bg=bg)
                    cel(ws,row,6,label,ha="center",bg=bg,bold=True,fg="922B21")
                    row += 1

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 18
    ws.freeze_panes = "A3"
    return ws

# ── SHEET: BENCHMARK ────────────────────────────────────────────────────────
def sheet_benchmark(wb, df_all):
    ws = wb.create_sheet("Benchmark Negozi")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = "BENCHMARK ANNUALE — CONFRONTO TRA PUNTI VENDITA"
    c.font = Font(name="Arial", bold=True, size=13, color=C_H_FG)
    c.fill = PatternFill("solid", fgColor=C_H_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    kpis = [
        ("Fatturato Totale (EUR)",  "Fatturato",    "SUM",  "#,##0"),
        ("Fatturato PY (EUR)",      "Fatturato_PY", "SUM",  "#,##0"),
        ("LFL % Medio",             "LFL_pct",      "MEAN", "0.0%"),
        ("Conv. Rate Medio %",      "Conv_pct",      "MEAN", "0.0%"),
        ("Scontrino Medio (EUR)",   "Scontrino_M",  "MEAN", "#,##0.00"),
        ("UPT Medio",               "UPT",           "MEAN", "0.00"),
        ("Sconto Medio %",          "Sconto_pct",    "MEAN", "0.0%"),
        ("Margine Lordo Medio %",   "Margine_pct",   "MEAN", "0.0%"),
        ("Stock Medio (EUR)",       "Stock",         "MEAN", "#,##0"),
        ("Rotazione Stock Media",   "Rotazione",     "MEAN", "0.0"),
        ("Ore Lavorate Totali",     "Ore",           "SUM",  "#,##0"),
        ("Fatturato/Ora Medio",     "Fatt_ora",      "MEAN", "#,##0.00"),
        ("Resi Medio %",            "Resi_pct",      "MEAN", "0.0%"),
    ]
    kpi_check_map = {
        "LFL_pct":"LFL %","Conv_pct":"Tasso Conv. %","Margine_pct":"Margine Lordo %",
        "Rotazione":"Rotazione Stock","Sconto_pct":"Sconto %","Fatt_ora":"Fatt/Ora"
    }

    stores = list(df_all["Negozio"].unique())

    # Headers
    hdr(ws,2,1,"KPI",bg=C_H_BG)
    for si,store in enumerate(stores,2):
        hdr(ws,2,si,store,bg="2E4057")
    hdr(ws,2,len(stores)+2,"Best Practice\nRiferimento",bg="375623",fg="FFFFFF")
    ws.row_dimensions[2].height = 32

    benchmarks = {
        "Fatturato Totale (EUR)":  "—",
        "Fatturato PY (EUR)":      "—",
        "LFL % Medio":             "> 0% (crescita)",
        "Conv. Rate Medio %":      "> 20%",
        "Scontrino Medio (EUR)":   "Dipende dal posizionamento",
        "UPT Medio":               "> 2.0",
        "Sconto Medio %":          "< 20% (fashion std)",
        "Margine Lordo Medio %":   "> 55% (abbigliamento)",
        "Stock Medio (EUR)":       "—",
        "Rotazione Stock Media":   "> 6x/anno",
        "Ore Lavorate Totali":     "—",
        "Fatturato/Ora Medio":     "> 120 EUR/ora",
        "Resi Medio %":            "< 3%",
    }

    for ri,(label,col,agg,nf) in enumerate(kpis):
        er = ri + 3
        bg = C_ALT if ri % 2 == 0 else "FFFFFF"
        cel(ws,er,1,label,ha="left",bold=True,bg=bg,fg=C_FM)
        for si,store in enumerate(stores):
            df_s = df_all[df_all["Negozio"]==store]
            val = df_s[col].sum() if agg=="SUM" else df_s[col].mean()
            kpi_name = kpi_check_map.get(col,None)
            cell_bg = kpi_color(kpi_name, val) if kpi_name else bg
            cel(ws,er,si+2,val,nf=nf,bg=cell_bg or bg)
        bench = benchmarks.get(label,"—")
        cel(ws,er,len(stores)+2,bench,ha="center",bg="E2EFDA",fg="375623",
            italic=True,size=8,wrap=True)

    ws.column_dimensions["A"].width = 26
    for ci in range(2, len(stores)+3):
        ws.column_dimensions[get_column_letter(ci)].width = 22
    ws.freeze_panes = "B3"
    return ws

# ── SHEET: ANDAMENTO MENSILE (dati per grafici manuali) ──────────────────────
def sheet_trend(wb, df_all):
    ws = wb.create_sheet("Trend Mensile")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:N1")
    c = ws["A1"]
    c.value = "TREND MENSILE — DATI PER GRAFICI"
    c.font = Font(name="Arial", bold=True, size=12, color=C_H_FG)
    c.fill = PatternFill("solid", fgColor=C_H_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")

    stores = list(df_all["Negozio"].unique())
    # Fatturato mensile per negozio
    row = 2
    hdr(ws,row,1,"FATTURATO MENSILE (EUR)")
    hdr(ws,row,2,"Mese")
    for si,store in enumerate(stores,3):
        hdr(ws,row,si,store)
    row = 3
    for mi in range(12):
        cel(ws,row,1,"",bg=C_ALT if mi%2==0 else "FFFFFF")
        cel(ws,row,2,MONTHS[mi],ha="left",bg=C_ALT if mi%2==0 else "FFFFFF",bold=True)
        for si,store in enumerate(stores):
            df_s = df_all[df_all["Negozio"]==store].sort_values("Mese_num")
            val = df_s.iloc[mi]["Fatturato"]
            cel(ws,row,si+3,val,nf="#,##0",bg=C_ALT if mi%2==0 else "FFFFFF")
        row += 1

    # Grafico fatturato
    chart = BarChart()
    chart.type = "col"
    chart.title = "Fatturato Mensile per Negozio"
    chart.y_axis.title = "EUR"
    chart.x_axis.title = "Mese"
    chart.width = 22; chart.height = 14
    chart.x_axis.delete = False  # openpyxl >= 3.1 nasconde gli assi di default
    chart.y_axis.delete = False
    chart.legend.position = "b"
    cats = Reference(ws, min_col=2, min_row=3, max_row=14)
    for si in range(len(stores)):
        data_ref = Reference(ws, min_col=si+3, min_row=2, max_row=14)
        s = chart.series[si] if si < len(chart.series) else None
        chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "A16")

    # LFL %
    row2 = 35
    hdr(ws,row2,1,"LFL % MENSILE")
    hdr(ws,row2,2,"Mese")
    for si,store in enumerate(stores,3):
        hdr(ws,row2,si,store)
    for mi in range(12):
        er = row2 + mi + 1
        cel(ws,er,1,"",bg=C_ALT if mi%2==0 else "FFFFFF")
        cel(ws,er,2,MONTHS[mi],ha="left",bg=C_ALT if mi%2==0 else "FFFFFF",bold=True)
        for si,store in enumerate(stores):
            df_s = df_all[df_all["Negozio"]==store].sort_values("Mese_num")
            val = df_s.iloc[mi]["LFL_pct"]
            bg = C_ALERT if val < -0.05 else (C_WARN if val < 0 else C_OK)
            cel(ws,er,si+3,val,nf="0.0%",bg=bg)

    for ci in range(1,7):
        ws.column_dimensions[get_column_letter(ci)].width = 22
    ws.freeze_panes = "B3"
    return ws

# ── INTERVENTI: TESTI CALCOLATI DAI DATI ─────────────────────────────────────
def _eur(x):
    return f"{x:,.0f}".replace(",", ".")

def _pct(x, dec=1):
    return f"{x * 100:.{dec}f}%".replace(".", ",")

def _spct(x, dec=0):
    """Variazione percentuale con segno esplicito."""
    return ("+" if x > 0 else "") + _pct(x, dec)

def _num(x, dec=1):
    return f"{x:.{dec}f}".replace(".", ",")

def _mese(df, idx):
    return str(df.loc[idx, "Mese"])[:3].lower()

def _nota(df, prefisso):
    """Nota testuale del negozio per il mese indicato (colonna Note Anomalie), se presente."""
    if "Note" not in df.columns:
        return ""
    riga = df[df["Mese"].astype(str).str.lower().str.startswith(prefisso)]
    if riga.empty or not isinstance(riga.iloc[0]["Note"], str):
        return ""
    return f' Nota del negozio ({prefisso[:3]}): "{riga.iloc[0]["Note"]}"'

def _primo_negativo(df):
    neg = df[df["LFL_pct"] < 0]
    return _mese(df, neg.index[0]) if not neg.empty else "-"

def costruisci_interventi(df_all):
    """Elenco (negozio, problema, azione, priorita). Ogni cifra e' calcolata dai dati."""
    out = []
    s = SOGLIE
    negozi = {str(n): g.reset_index(drop=True) for n, g in df_all.groupby("Negozio", sort=False)}

    def trova(lettera):
        for nome, g in negozi.items():
            if nome.startswith(f"Negozio {lettera}"):
                return nome, g
        return None, None

    nome, g = trova("A")
    if g is not None:
        i_max, i_rmin, i_mmin, i_smax = g["Stock"].idxmax(), g["Rotazione"].idxmin(), g["Margine_pct"].idxmin(), g["Sconto_pct"].idxmax()
        out.append((nome,
            f"STOCK: giacenza da {_eur(g.loc[0,'Stock'])} EUR (gen) a {_eur(g.loc[i_max,'Stock'])} EUR ({_mese(g,i_max)}), "
            f"{_spct(g.loc[i_max,'Stock']/g.loc[0,'Stock']-1)}. Rotazione da {_num(g.loc[0,'Rotazione'])}x (gen) a "
            f"{_num(g.loc[i_rmin,'Rotazione'])}x ({_mese(g,i_rmin)}); media annua {_num(g['Rotazione'].mean())}x.",
            "1. Campagna saldi mirati sulle categorie a lenta rotazione\n2. Blocco ordini nuova collezione fino a smaltimento\n3. Trasferimento stock verso negozi con rotazione piu alta\n4. Revisione OTB (Open-To-Buy) per stagione successiva","ALTA"))
        out.append((nome,
            f"MARGINE: da {_pct(g.loc[0,'Margine_pct'],0)} (gen) a {_pct(g.loc[i_mmin,'Margine_pct'],0)} ({_mese(g,i_mmin)}). "
            f"Sconto massimo {_pct(g.loc[i_smax,'Sconto_pct'],0)} ({_mese(g,i_smax)}).",
            "1. Analisi SKU per SKU degli articoli scontati\n2. Definire prezzo minimo di vendita per categoria\n3. Costruire pricing ladder chiaro (no sconto casuale)","MEDIA"))
        i_cmin = g["Conv_pct"].idxmin()
        conv_txt = ("nessuna soglia violata" if g["Conv_pct"].min() >= s["conv_min"] else "soglia violata")
        out.append((nome,
            f"LFL: {_pct(g.iloc[-1]['LFL_pct'])} a {_mese(g,len(g)-1)}, negativo da {_primo_negativo(g)}. "
            f"Conversione minima {_pct(g.loc[i_cmin,'Conv_pct'])} ({_mese(g,i_cmin)}): {conv_txt}.",
            "1. Revisione visual merchandising e layout negozio\n2. Azione clienteling su top customers\n3. Analisi orari peak traffic per ottimizzare presidio staff","MEDIA"))

    nome, g = trova("B")
    if g is not None:
        base = g.loc[:4, "Ore"].mean()
        i_omin = g["Ore"].idxmin()
        out.append((nome,
            f"PERSONALE: ore da {_num(base,0)} (media gen-mag) a {_eur(g.loc[i_omin,'Ore'])} ({_mese(g,i_omin)}), "
            f"{_pct(g.loc[i_omin,'Ore']/base-1,0)}.{_nota(g,'giu')}",
            "1. Piano di retention urgente: analisi gap salariale\n2. Cross-training per coprire assenze\n3. Revisione turni su base dati traffic (non distribuzione uniforme)\n4. KPI individuali per rilevare cali produttivita precoce","ALTA"))
        sotto = g[g["Fatt_ora"] < s["fatt_ora_min"]]
        elenco = ", ".join(f"{_mese(g,i)} ({_num(v)})" for i, v in sotto["Fatt_ora"].items()) or "nessun mese"
        out.append((nome,
            f"PRODUTTIVITA: fatturato/ora sotto la soglia di {_eur(s['fatt_ora_min'])} EUR in: {elenco}. "
            f"Da giu la media sale a {_num(g.loc[5:,'Fatt_ora'].mean())} EUR perche le ore calano piu del fatturato.",
            "1. Formazione tecnica prodotto per nuovi assunti\n2. Script vendita standard per gestione obiezioni\n3. Obiettivo minimo fatturato/ora: 100 EUR","MEDIA"))
        gap = (g.loc[5:, "Fatturato_PY"] - g.loc[5:, "Fatturato"]).sum()
        out.append((nome,
            f"LFL: {_pct(g.iloc[-2]['LFL_pct'],0)} a nov, {_pct(g.iloc[-1]['LFL_pct'],0)} a dic. "
            f"Mancato fatturato da giu a dic rispetto all'anno precedente: {_eur(gap)} EUR.",
            "1. Piano recupero H1 2026: obiettivo LFL >= 0%\n2. Evento in-store fidelizzazione clienti storici\n3. Monitoraggio settimanale (non mensile) finche LFL non torna positivo","MEDIA"))

    nome, g = trova("C")
    if g is not None:
        i_smax, i_max = g["Sconto_pct"].idxmax(), g["Stock"].idxmax()
        out.append((nome,
            f"MARGINE: tra {_pct(g['Margine_pct'].min(),0)} e {_pct(g['Margine_pct'].max(),0)} in tutto l'anno "
            f"(media {_pct(g['Margine_pct'].mean())}); soglia minima {_pct(s['margine_min'],0)}. "
            f"Sconto fino a {_pct(g.loc[i_smax,'Sconto_pct'],0)} ({_mese(g,i_smax)}).",
            "1. Revisione urgente politica sconti: tetto massimo 30%\n2. Introduzione fascia prodotto premium (meno sconto, piu margine)\n3. Rinegoziazione condizioni di acquisto con fornitori\n4. Valutare riposizionamento parziale del negozio","CRITICA"))
        out.append((nome,
            f"STOCK: da {_eur(g.loc[0,'Stock'])} EUR (gen) a {_eur(g.loc[i_max,'Stock'])} EUR ({_mese(g,i_max)}), "
            f"{_spct(g.loc[i_max,'Stock']/g.loc[0,'Stock']-1)}; rotazione media {_num(g['Rotazione'].mean())}x.{_nota(g,'apr')}",
            "1. ABC analysis del catalogo: eliminare la coda C\n2. Selezione in acquisto basata su sell-through storico\n3. Target sell-through >= 75% entro fine stagione","ALTA"))
        i_lmin = g["LFL_pct"].idxmin()
        out.append((nome,
            f"LFL: negativo da {_primo_negativo(g)}, minimo {_pct(g.loc[i_lmin,'LFL_pct'])} ({_mese(g,i_lmin)}).{_nota(g,'ott')}",
            "1. Differenziare offerta vs online: esperienza, servizio, unicita\n2. Click & collect o ritiro in negozio se gestionale lo supporta\n3. Analisi sovrapposizione assortimento con principali e-tailer","MEDIA"))

    if len(negozi) > 1:
        dettaglio = ", ".join(f"{n.split(' - ')[0].replace('Negozio ','')} da {_primo_negativo(g)}" for n, g in negozi.items())
        out.append(("TUTTI I NEGOZI",
            f"CRISI COMUNE: LFL negativo in tutti e {len(negozi)} i negozi ({dettaglio}).",
            "1. Task force condivisa sui best practice tra negozi\n2. Identificare il negozio con recovery piu rapido e replicare il modello\n3. Revisione piano commerciale Q4 prima della chiusura anno","ALTA"))
        conv = df_all.loc[df_all["Conv_pct"].idxmin()]
        stato = "nessuna soglia violata" if df_all["Conv_pct"].min() >= s["conv_min"] else "soglia violata"
        out.append(("TUTTI I NEGOZI",
            f"CONVERSIONE: minimo della rete {_pct(conv['Conv_pct'])} ({conv['Negozio']}, {str(conv['Mese'])[:3].lower()}): {stato}.",
            "1. Mantenere il monitoraggio mensile\n2. Analizzare i dati dei contapersone se la conversione scende sotto soglia","BASSA"))
    return out

# ── SHEET: INTERVENTI CONSIGLIATI ────────────────────────────────────────────
def sheet_interventi(wb, df_all):
    ws = wb.create_sheet("Interventi Consigliati")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = "PIANO DI INTERVENTO — RACCOMANDAZIONI PER NEGOZIO"
    c.font = Font(name="Arial", bold=True, size=13, color=C_H_FG)
    c.fill = PatternFill("solid", fgColor=C_H_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    hdr(ws,2,1,"Negozio"); hdr(ws,2,2,"Problema Rilevato")
    hdr(ws,2,3,"Azione Consigliata"); hdr(ws,2,4,"Priorita")

    interventi = costruisci_interventi(df_all)

    prio_bg = {"CRITICA": C_CRIT, "ALTA": C_ALERT, "MEDIA": C_WARN, "BASSA": C_OK}

    for ri,(neg,prob,azione,prio) in enumerate(interventi):
        er = ri + 3
        ws.row_dimensions[er].height = 70
        bg = prio_bg.get(prio, "FFFFFF")
        cel(ws,er,1,neg,ha="left",bold=True,bg=bg,fg=C_FM,wrap=True)
        cel(ws,er,2,prob,ha="left",bg=bg,size=8,wrap=True)
        cel(ws,er,3,azione,ha="left",bg=bg,size=8,wrap=True)
        cel(ws,er,4,prio,ha="center",bold=True,bg=bg,
            fg=C_RED if prio in ("CRITICA","ALTA") else C_FM)

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 50
    ws.column_dimensions["D"].width = 12
    ws.freeze_panes = "A3"
    return ws

# ── MAIN ────────────────────────────────────────────────────────────────────
# -- MAIN --------------------------------------------------------------------
def main():
    # Argomento --output/-o: percorso file di output (passato da n8n)
    # Se omesso: usa nome con data corrente (analisi_consolidata_YYYYMMDD.xlsx)
    cli_output = get_output_arg()
    output_file = cli_output if cli_output else OUTPUT_FILE_DEFAULT

    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    run_ts = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    output_basename = os.path.basename(output_file)
    sep = "=" * 60

    print("")
    print(sep)
    print("  ANALISI KPI ABBIGLIAMENTO - Scenario C (Python)")
    print("  " + run_ts)
    print("  Output: " + output_basename)
    print(sep)
    print("")

    dfs = []
    for store_name, filename in FILES.items():
        path = os.path.join(DATA_DIR, filename)
        if not os.path.exists(path):
            print("  File non trovato: " + path)
            continue
        print("  Caricamento: " + filename)
        df = load_store(path, store_name)
        if df is not None:
            dfs.append(df)
            tot = df["Fatturato"].sum()
            print("    OK -- " + str(len(df)) + " righe, fatturato totale: EUR " + "{:,.0f}".format(tot))

    if not dfs:
        print("\nNessun file caricato. Interruzione.")
        sys.exit(1)

    df_all = pd.concat(dfs, ignore_index=True)
    print("\n  Totale righe caricate: " + str(len(df_all)))
    print("  Negozi: " + str(list(df_all["Negozio"].unique())))
    print("")

    print("  Costruzione file di output...")
    wb = openpyxl.Workbook()
    del wb["Sheet"]

    sheet_mensile(wb, df_all)
    print("    [OK] Riepilogo Mensile")
    sheet_anomalie(wb, df_all)
    print("    [OK] Anomalie e Allerte")
    sheet_benchmark(wb, df_all)
    print("    [OK] Benchmark Negozi")
    sheet_trend(wb, df_all)
    print("    [OK] Trend Mensile")
    sheet_interventi(wb, df_all)
    print("    [OK] Interventi Consigliati")

    wb.save(output_file)
    print("")
    print("  Output salvato: " + output_file)
    # Righe parsabili da n8n per estrarre il nome file
    print("  OUTPUT_FILE=" + output_file)
    print("  OUTPUT_BASENAME=" + output_basename)
    print(sep)
    print("")


if __name__ == "__main__":
    main()
