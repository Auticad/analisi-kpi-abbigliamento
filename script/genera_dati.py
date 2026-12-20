"""Genera i tre file xlsx dei negozi (dati sintetici) dalle tabelle in dati/parametri/.

Le tabelle sono la fonte dei dati di input: un file CSV per negozio con i valori mensili
(le colonne in blu nel foglio) e negozi.json con titoli e scheda INFO. Il resto del foglio
(KPI calcolati, totali, formattazione) e' prodotto con le stesse regole dei file originali,
quindi rigenerare senza cambiare le tabelle restituisce file equivalenti a quelli in dati/.

Uso:
    python script/genera_dati.py                      # scrive in dati/
    python script/genera_dati.py --output-dir /tmp/x  # scrive altrove
    python script/genera_dati.py --no-ricalcolo       # salta il ricalcolo con LibreOffice

Se LibreOffice e' installato le formule vengono ricalcolate, cosi' i file hanno anche i
valori in cache (come gli originali). Senza LibreOffice Excel le calcola all'apertura.
"""
import csv
import json
import os
import shutil
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "..", "dati")
PARAM_DIR = os.path.join(DATA_DIR, "parametri")

NEGOZI = ["a", "b", "c"]  # negozio_a.csv, negozio_b.csv, negozio_c.csv

INTESTAZIONI = [
    "Mese", "Fatturato (EUR)", "Fatturato PY (EUR)", "LFL %", "N. Scontrini", "N. Ingressi",
    "Tasso Conv. %", "Scontrino Medio", "UPT", "Prezzo Med. Unit.", "Sconto %",
    "Margine Lordo %", "Stock Fine Periodo", "Rotazione Stock", "Ore Lavorate", "Fatt/Ora",
    "Resi %", "Note Anomalie",
]

# colonne di input (blu) -> campo del CSV
INPUT = {
    2: "fatturato", 3: "fatturato_py", 5: "scontrini", 6: "ingressi", 9: "upt",
    11: "sconto", 12: "margine", 13: "stock", 15: "ore", 17: "resi",
}

# sfondo dei mesi in crisi (come nella legenda del foglio): arancio = crisi specifica del negozio,
# giallo = crisi comune (LFL negativo su tutti i negozi), rosso = crisi grave (margine < 15%)
COLORI_STATO = {"specifica": "FFFFE0CC", "combinata": "FFFFF2CC"}
COLORE_CRISI_GRAVE = "FFFFCCCC"
SOGLIA_MARGINE_GRAVE = 0.15
ZEBRA = ("FFEDF2FA", "FFFFFFFF")  # righe dispari, righe pari
BLU_SCURO = "FF1F3864"
GRIGIO = "FFBFBFBF"

# formato numerico e colore del testo (blu = input, nero = formula) per colonna
FORMATO = {
    2: ("#,##0", "FF0000FF"), 3: ("#,##0", "FF0000FF"), 4: ("0.0%", "FF000000"),
    5: ("#,##0", "FF0000FF"), 6: ("#,##0", "FF0000FF"), 7: ("0.0%", "FF000000"),
    8: ("#,##0.00", "FF000000"), 9: ("0.00", "FF0000FF"), 10: ("#,##0.00", "FF000000"),
    11: ("0.0%", "FF0000FF"), 12: ("0.0%", "FF0000FF"), 13: ("#,##0", "FF0000FF"),
    14: ("0.0", "FF000000"), 15: ("#,##0", "FF0000FF"), 16: ("#,##0.00", "FF000000"),
    17: ("0.0%", "FF0000FF"),
}
# riga dei totali: SUM o AVERAGE (colonne M e R senza formula)
TOTALI = {
    2: "SUM", 3: "SUM", 4: "AVERAGE", 5: "SUM", 6: "SUM", 7: "AVERAGE", 8: "AVERAGE",
    9: "AVERAGE", 10: "AVERAGE", 11: "AVERAGE", 12: "AVERAGE", 14: "AVERAGE", 15: "SUM",
    16: "AVERAGE", 17: "AVERAGE",
}
LARGHEZZE = {"A": 14, "D": 9, "E": 11, "H": 14, "I": 7, "J": 14, "K": 10, "L": 12,
             "M": 16, "O": 12, "P": 14, "Q": 9, "R": 38}

# oltre questa lunghezza la nota (colonna R, 8 pt) va a capo e la riga viene alzata
SOGLIA_NOTA_LUNGA = 52

_lato = Side(style="thin", color=GRIGIO)
_BORDO = Border(left=_lato, right=_lato, top=_lato, bottom=_lato)


def _fill(rgb):
    return PatternFill("solid", fgColor=rgb)


def colore_riga(stato, margine):
    """Sfondo di un mese: rosso se il margine e' sotto soglia, altrimenti in base allo stato.

    Restituisce None per i mesi normali (si usano allora le righe alterne).
    """
    if margine < SOGLIA_MARGINE_GRAVE:
        return COLORE_CRISI_GRAVE
    return COLORI_STATO.get(stato)


def _numero(testo):
    """'870' -> 870, '2.1' -> 2.1 (intero se non ha decimali)."""
    x = float(testo)
    return int(x) if x == int(x) and "." not in testo else x


def leggi_parametri(chiave):
    with open(os.path.join(PARAM_DIR, f"negozio_{chiave}.csv"), encoding="utf-8", newline="") as f:
        righe = list(csv.DictReader(f))
    if len(righe) != 12:
        raise ValueError(f"negozio_{chiave}.csv: servono 12 mesi, trovati {len(righe)}")
    for r in righe:
        for campo in INPUT.values():
            r[campo] = _numero(r[campo])
    return righe


def _bordo_unito(ws, col_prima, col_ultima, riga):
    """Bordi di una cella unita: sopra/sotto su tutte, lati solo agli estremi."""
    for c in range(col_prima, col_ultima + 1):
        ws.cell(riga, c).border = Border(
            left=_lato if c == col_prima else None,
            right=_lato if c == col_ultima else None,
            top=_lato, bottom=_lato,
        )


def _foglio_kpi(ws, meta, righe):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B3"
    for col, w in LARGHEZZE.items():
        ws.column_dimensions[col].width = w

    # titolo
    ws.merge_cells("A1:R1")
    ws["A1"] = meta["titolo"]
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color="FFFFFFFF")
    ws["A1"].fill = _fill(BLU_SCURO)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    _bordo_unito(ws, 1, 18, 1)
    ws.row_dimensions[1].height = 27.75

    # intestazioni
    for c, testo in enumerate(INTESTAZIONI, start=1):
        cella = ws.cell(2, c, testo)
        cella.font = Font(name="Arial", size=9, bold=True, color="FFFFFFFF")
        cella.fill = _fill(BLU_SCURO)
        cella.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cella.border = _BORDO
    ws.row_dimensions[2].height = 42

    # dati
    for i, r in enumerate(righe):
        riga = 3 + i
        colore = colore_riga(r["stato"], r["margine"]) or ZEBRA[0 if riga % 2 == 1 else 1]
        valori = {1: r["mese"], 4: f"=(B{riga}-C{riga})/C{riga}", 7: f"=E{riga}/F{riga}",
                  8: f"=B{riga}/E{riga}", 10: f"=H{riga}/I{riga}", 14: f"=B{riga}*12/M{riga}",
                  16: f"=B{riga}/O{riga}", 18: r["nota"] or None}
        for col, campo in INPUT.items():
            valori[col] = r[campo]
        for c in range(1, 19):
            cella = ws.cell(riga, c, valori.get(c))
            cella.fill = _fill(colore)
            cella.border = _BORDO
            if c == 1:
                cella.font = Font(name="Arial", size=9, bold=True, color="FF000000")
                cella.alignment = Alignment(horizontal="left", vertical="center")
            elif c == 18:
                cella.font = Font(name="Arial", size=8, color="FF000000")
                cella.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                nf, rgb = FORMATO[c]
                cella.number_format = nf
                cella.font = Font(name="Arial", size=9, color=rgb)
                cella.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[riga].height = 19.4 if len(r["nota"]) > SOGLIA_NOTA_LUNGA else 15

    # totali
    ws.row_dimensions[15].height = 15
    for c in range(1, 19):
        cella = ws.cell(15, c)
        cella.fill = _fill("FFD9E1F2")
        cella.border = _BORDO
        if c == 1:
            cella.value = "TOTALE / MEDIA"
            cella.font = Font(name="Arial", size=9, bold=True, color="FF000000")
            cella.alignment = Alignment(horizontal="left", vertical="center")
        elif c in TOTALI:
            col = get_column_letter(c)
            cella.value = f"={TOTALI[c]}({col}3:{col}14)"
            cella.number_format = FORMATO[c][0]
            cella.font = Font(name="Arial", size=9, bold=True, color="FF000000")
            cella.alignment = Alignment(horizontal="right", vertical="center")

    # legenda
    ws["A17"] = "LEGENDA"
    ws["A17"].font = Font(name="Arial", size=9, bold=True)
    legenda = [
        (18, "Crisi specifica negozio", "FFB8560A", "FFFFE0CC"),
        (19, "Crisi comune - LFL negativo", "FF7D6608", "FFFFF2CC"),
        (20, "Crisi grave - margine < 15%", "FF922B21", "FFFFCCCC"),
    ]
    for riga, testo, col_testo, col_fill in legenda:
        ws.merge_cells(f"A{riga}:F{riga}")
        ws[f"A{riga}"] = testo
        ws[f"A{riga}"].font = Font(name="Arial", size=9, bold=True, color=col_testo)
        ws[f"A{riga}"].fill = _fill(col_fill)
        _bordo_unito(ws, 1, 6, riga)
    for riga in (17, 18, 19, 20):
        ws.row_dimensions[riga].height = 15


def _foglio_info(ws, meta):
    i = meta["info"]
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 60
    ws.merge_cells("A1:B1")
    ws["A1"] = "SCHEDA INFORMATIVA"
    ws["A1"].font = Font(name="Arial", size=14, bold=True, color="FFFFFFFF")
    ws["A1"].fill = _fill(BLU_SCURO)
    righe = [
        ("Negozio", i["negozio"]), ("Crisi specifica", i["crisi_specifica"]),
        ("Periodo crisi spec.", i["periodo_crisi_specifica"]),
        ("Crisi comune (tutti)", i["crisi_comune"]),
        ("Periodo crisi comune", i["periodo_crisi_comune"]),
        ("Periodo dati", i["periodo_dati"]), ("Valuta", i["valuta"]), (None, None),
        ("CODICI COLORE", None),
        ("Testo BLU", "Dato grezzo / input"), ("Testo NERO", "Formula calcolata"),
        ("Sfondo arancio", "Mese in crisi specifica"), ("Sfondo giallo", "Mese in crisi comune"),
        ("Sfondo rosso", "Crisi grave (margine<15%)"),
    ]
    for n, (a, b) in enumerate(righe, start=2):
        ws.cell(n, 1, a).font = Font(name="Arial", size=9, bold=True)
        ws.cell(n, 2, b).font = Font(name="Arial", size=9)
    ws.row_dimensions[1].height = 17.35
    for n in range(2, 16):
        ws.row_dimensions[n].height = 15


def genera_negozio(chiave, meta, cartella_output):
    righe = leggi_parametri(chiave)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = meta["titolo_foglio"]
    _foglio_kpi(ws, meta, righe)
    _foglio_info(wb.create_sheet("INFO"), meta)
    percorso = os.path.join(cartella_output, meta["file"])
    wb.save(percorso)
    return percorso


def ricalcola_con_libreoffice(percorso):
    """Ricalcola le formule con LibreOffice (se installato) e salva i valori in cache.

    openpyxl scrive le formule senza il risultato: Excel le calcola all'apertura, ma strumenti
    che leggono il file senza calcolare (Power Query, pandas) vedrebbero celle vuote.
    Restituisce True se il ricalcolo e' riuscito.
    """
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    with tempfile.TemporaryDirectory() as tmp, tempfile.TemporaryDirectory() as profilo:
        cmd = [soffice, f"-env:UserInstallation=file://{profilo}", "--headless",
               "--convert-to", "xlsx", "--outdir", tmp, percorso]
        try:
            subprocess.run(cmd, check=True, capture_output=True, timeout=120)
        except (subprocess.SubprocessError, OSError):
            return False
        ricalcolato = os.path.join(tmp, os.path.basename(percorso))
        if not os.path.exists(ricalcolato):
            return False
        shutil.move(ricalcolato, percorso)
    return True


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    cartella = DATA_DIR
    for i, a in enumerate(argv):
        if a == "--output-dir" and i + 1 < len(argv):
            cartella = argv[i + 1]
        elif a.startswith("--output-dir="):
            cartella = a.split("=", 1)[1]
    os.makedirs(cartella, exist_ok=True)
    with open(os.path.join(PARAM_DIR, "negozi.json"), encoding="utf-8") as f:
        meta = json.load(f)
    ricalcola = "--no-ricalcolo" not in argv
    for chiave in NEGOZI:
        percorso = genera_negozio(chiave, meta[chiave], cartella)
        esito = ""
        if ricalcola:
            esito = " (valori calcolati)" if ricalcola_con_libreoffice(percorso) else (
                " (formule senza valori in cache: LibreOffice non disponibile)")
        print("  scritto:", percorso + esito)


if __name__ == "__main__":
    main()
