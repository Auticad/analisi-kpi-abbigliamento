"""Test del generatore dei dati sintetici (script/genera_dati.py).

Garanzia principale: rigenerare i tre file dalle tabelle in dati/parametri/ produce file
equivalenti a quelli versionati in dati/ (valori, formule, formati, colori, bordi, celle
unite, larghezze, altezze, riquadri bloccati). Se qualcuno modifica a mano un xlsx o una
tabella senza aggiornare l'altro, questi test falliscono.
"""
import json
import os
import shutil

import openpyxl
import pytest

from script import genera_dati as g

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATI = os.path.join(ROOT, "dati")
FILE_NEGOZI = ["Negozio_A_Centro.xlsx", "Negozio_B_Periferia.xlsx", "Negozio_C_Outlet.xlsx"]
TOLLERANZA_ALTEZZA = 1.0  # pt: il ricalcolo con LibreOffice arrotonda 19.4 -> 18.75


def _colore(c):
    if c is None:
        return None
    return c.rgb if c.type == "rgb" else (c.type, c.theme if c.type == "theme" else c.indexed)


def _stile(cella, in_unione):
    f, fl, a, b = cella.font, cella.fill, cella.alignment, cella.border
    bordi = None
    if not in_unione:  # nelle celle unite i bordi interni non sono significativi
        bordi = tuple(
            (getattr(b, lato).style, _colore(getattr(b, lato).color))
            for lato in ("left", "right", "top", "bottom")
        )
    return {
        "valore": cella.value,
        "font": (f.name, f.sz, bool(f.b), _colore(f.color)),
        "fill": (fl.fill_type, _colore(fl.fgColor) if fl.fill_type else None),
        "formato": cella.number_format,
        "allineamento": (a.horizontal or "general", a.vertical or "bottom", bool(a.wrap_text)),
        "bordi": bordi,
    }


def _differenze(percorso_a, percorso_b):
    """Elenco leggibile delle differenze tra due xlsx (vuoto se equivalenti)."""
    wa, wb = openpyxl.load_workbook(percorso_a), openpyxl.load_workbook(percorso_b)
    out = []
    if wa.sheetnames != wb.sheetnames:
        return [f"fogli: {wa.sheetnames} != {wb.sheetnames}"]
    for nome in wa.sheetnames:
        a, b = wa[nome], wb[nome]
        for etichetta, x, y in [
            ("celle unite", sorted(map(str, a.merged_cells.ranges)), sorted(map(str, b.merged_cells.ranges))),
            ("riquadri bloccati", a.freeze_panes, b.freeze_panes),
            ("griglia", a.sheet_view.showGridLines is not False, b.sheet_view.showGridLines is not False),
            ("larghezze colonne",
             {k: round(v.width, 2) for k, v in a.column_dimensions.items()},
             {k: round(v.width, 2) for k, v in b.column_dimensions.items()}),
        ]:
            if x != y:
                out.append(f"[{nome}] {etichetta}: {x} != {y}")
        ha = {k: v.height for k, v in a.row_dimensions.items() if v.height}
        hb = {k: v.height for k, v in b.row_dimensions.items() if v.height}
        if ha.keys() != hb.keys() or any(abs(ha[k] - hb[k]) > TOLLERANZA_ALTEZZA for k in ha):
            out.append(f"[{nome}] altezze righe: {ha} != {hb}")
        unite = [r for r in a.merged_cells.ranges]
        for riga in range(1, max(a.max_row, b.max_row) + 1):
            for col in range(1, max(a.max_column, b.max_column) + 1):
                ca, cb = a.cell(riga, col), b.cell(riga, col)
                in_unione = any(ca.coordinate in r for r in unite)
                sa, sb = _stile(ca, in_unione), _stile(cb, in_unione)
                if sa != sb:
                    campi = [k for k in sa if sa[k] != sb[k]]
                    out.append(f"[{nome}] {ca.coordinate}: {campi} {[(sa[k], sb[k]) for k in campi]}")
    return out


@pytest.fixture(scope="module")
def rigenerati(tmp_path_factory):
    cartella = tmp_path_factory.mktemp("rigenerati")
    g.main(["--output-dir", str(cartella), "--no-ricalcolo"])
    return cartella


@pytest.mark.parametrize("nome_file", FILE_NEGOZI)
def test_file_rigenerato_equivale_all_originale(rigenerati, nome_file):
    diff = _differenze(os.path.join(DATI, nome_file), os.path.join(str(rigenerati), nome_file))
    assert diff == [], "\n".join(diff[:15])


def test_i_tre_file_attesi_sono_generati(rigenerati):
    assert sorted(f for f in os.listdir(str(rigenerati)) if f.endswith(".xlsx")) == sorted(FILE_NEGOZI)


def test_nomi_file_in_negozi_json_coincidono_con_quelli_in_dati():
    with open(os.path.join(DATI, "parametri", "negozi.json"), encoding="utf-8") as f:
        meta = json.load(f)
    assert sorted(m["file"] for m in meta.values()) == sorted(FILE_NEGOZI)


def test_modifica_di_una_tabella_si_riflette_nel_file(tmp_path, monkeypatch):
    """Cambiando un valore nel CSV cambia il file generato (la tabella e' la vera fonte)."""
    param = tmp_path / "parametri"
    shutil.copytree(os.path.join(DATI, "parametri"), str(param))
    csv_a = param / "negozio_a.csv"
    testo = csv_a.read_text(encoding="utf-8")
    righe = testo.splitlines()
    campi = righe[1].split(",")
    assert campi[0] == "Gennaio" and campi[1] != "999999"
    campi[1] = "999999"
    righe[1] = ",".join(campi)
    csv_a.write_text("\n".join(righe) + "\n", encoding="utf-8")
    monkeypatch.setattr(g, "PARAM_DIR", str(param))
    out = tmp_path / "out"
    g.main(["--output-dir", str(out), "--no-ricalcolo"])
    ws = openpyxl.load_workbook(str(out / FILE_NEGOZI[0])).worksheets[0]
    assert ws["B3"].value == 999999
    assert ws["B15"].value == "=SUM(B3:B14)"


def test_tabella_con_mesi_mancanti_viene_rifiutata(tmp_path, monkeypatch):
    param = tmp_path / "parametri"
    shutil.copytree(os.path.join(DATI, "parametri"), str(param))
    csv_b = param / "negozio_b.csv"
    righe = csv_b.read_text(encoding="utf-8").splitlines()
    csv_b.write_text("\n".join(righe[:-1]) + "\n", encoding="utf-8")
    monkeypatch.setattr(g, "PARAM_DIR", str(param))
    with pytest.raises(ValueError, match="12 mesi"):
        g.leggi_parametri("b")


@pytest.mark.skipif(not (shutil.which("soffice") or shutil.which("libreoffice")), reason="LibreOffice non installato")
def test_con_libreoffice_i_valori_calcolati_coincidono_con_gli_originali(tmp_path):
    g.main(["--output-dir", str(tmp_path)])
    for nome in FILE_NEGOZI:
        a = openpyxl.load_workbook(os.path.join(DATI, nome), data_only=True).worksheets[0]
        b = openpyxl.load_workbook(str(tmp_path / nome), data_only=True).worksheets[0]
        for riga in range(3, 16):
            for col in range(2, 18):
                va, vb = a.cell(riga, col).value, b.cell(riga, col).value
                if isinstance(va, (int, float)):
                    assert vb == pytest.approx(va, rel=1e-9), f"{nome} {a.cell(riga, col).coordinate}"


# --- colori delle righe: la regola dipende da stato e margine ---------------------------------

ARANCIO, GIALLO, ROSSO = "FFFFE0CC", "FFFFF2CC", "FFFFCCCC"


@pytest.mark.parametrize("stato, margine, atteso", [
    ("normale", 0.50, None),        # nessuna crisi: sfondo a righe alterne
    ("specifica", 0.18, ARANCIO),   # crisi specifica del negozio
    ("combinata", 0.43, GIALLO),    # crisi comune (LFL negativo), margine sano
    ("combinata", 0.14, ROSSO),     # margine sotto il 15%: crisi grave
    ("specifica", 0.12, ROSSO),     # la soglia di margine vince sullo stato
    ("combinata", 0.15, GIALLO),    # a 15% esatto non e' ancora grave
    ("normale", 0.10, ROSSO),
])
def test_colore_riga_segue_stato_e_margine(stato, margine, atteso):
    assert g.colore_riga(stato, margine) == atteso


def _colori_righe(percorso):
    ws = openpyxl.load_workbook(percorso).worksheets[0]
    return {ws.cell(r, 1).value: ws.cell(r, 1).fill.fgColor.rgb for r in range(3, 15)}


def test_il_rosso_compare_solo_dove_il_margine_e_sotto_il_15_per_cento(rigenerati):
    for nome, chiave in zip(FILE_NEGOZI, g.NEGOZI):
        margini = {r["mese"]: r["margine"] for r in g.leggi_parametri(chiave)}
        rossi = {m for m, rgb in _colori_righe(os.path.join(str(rigenerati), nome)).items() if rgb == ROSSO}
        assert rossi == {m for m, v in margini.items() if v < 0.15}, nome


def test_negozi_a_e_b_non_hanno_righe_rosse_e_hanno_giallo_da_luglio(rigenerati):
    for nome in FILE_NEGOZI[:2]:
        colori = _colori_righe(os.path.join(str(rigenerati), nome))
        assert ROSSO not in colori.values(), nome
        assert [colori[m] for m in ("Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre")] == [GIALLO] * 6
