"""Test dello script di analisi KPI (Scenario C).

I dati di input sono sintetici (vedi README, sezione "Dati sintetici"):
i valori attesi qui sotto sono quelli dei tre file in dati/.
"""
import copy
import os
import subprocess
import sys

import openpyxl
import pandas as pd
import pytest

from script import analisi_kpi as k

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FOGLI_ATTESI = [
    "Riepilogo Mensile",
    "Anomalie e Allerte",
    "Benchmark Negozi",
    "Trend Mensile",
    "Interventi Consigliati",
]


@pytest.fixture(scope="module")
def df_all():
    dfs = [
        k.load_store(os.path.join(k.DATA_DIR, nome_file), negozio)
        for negozio, nome_file in k.FILES.items()
    ]
    return pd.concat(dfs, ignore_index=True)


def _testi(df):
    """Testo 'problema rilevato' di ogni intervento, per negozio."""
    return [(neg, problema) for neg, problema, _az, _prio in k.costruisci_interventi(df)]


def _testo_negozio(df, prefisso, parola):
    for neg, problema in _testi(df):
        if neg.startswith(prefisso) and problema.startswith(parola):
            return problema
    raise AssertionError(f"intervento {prefisso} / {parola} non trovato")


# ── caricamento dati ────────────────────────────────────────────────────────
def test_fatturato_annuo_per_negozio(df_all):
    tot = df_all.groupby("Negozio", sort=False)["Fatturato"].sum().tolist()
    assert tot == [1_082_000, 812_000, 986_000]


def test_dodici_mesi_per_negozio(df_all):
    assert len(df_all) == 36
    assert (df_all.groupby("Negozio")["Mese_num"].count() == 12).all()


def test_kpi_derivati_coerenti_con_le_formule(df_all):
    r = df_all.iloc[0]
    assert r["Rotazione"] == pytest.approx(r["Fatturato"] * 12 / r["Stock"])
    assert r["Fatt_ora"] == pytest.approx(r["Fatturato"] / r["Ore"])
    assert r["Conv_pct"] == pytest.approx(r["Scontrini"] / r["Ingressi"])
    assert r["LFL_pct"] == pytest.approx((r["Fatturato"] - r["Fatturato_PY"]) / r["Fatturato_PY"])


def test_file_di_input_contengono_formule_e_nessun_errore():
    for nome_file in k.FILES.values():
        path = os.path.join(k.DATA_DIR, nome_file)
        formule = errori = 0
        for ws in openpyxl.load_workbook(path):
            for riga in ws.iter_rows():
                for c in riga:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        formule += 1
                    if isinstance(c.value, str) and c.value.startswith("#"):
                        errori += 1
        assert formule > 0, nome_file
        assert errori == 0, nome_file


# ── soglie ──────────────────────────────────────────────────────────────────
def test_soglie_documentate_nel_readme():
    assert k.SOGLIE["lfl_min"] == -0.05
    assert k.SOGLIE["conv_min"] == 0.15
    assert k.SOGLIE["margine_min"] == 0.25
    assert k.SOGLIE["sconto_max"] == 0.30
    assert k.SOGLIE["fatt_ora_min"] == 100.0


# ── interventi: i numeri devono venire dai dati ─────────────────────────────
def test_interventi_numeri_negozio_a(df_all):
    t = _testo_negozio(df_all, "Negozio A", "STOCK")
    assert "82.000" in t and "172.000" in t and "+110%" in t
    assert "4,0x" in t  # rotazione minima di agosto


def test_interventi_numeri_negozio_b(df_all):
    t = _testo_negozio(df_all, "Negozio B", "LFL")
    assert "58.000" in t  # mancato fatturato giu-dic vs anno precedente
    p = _testo_negozio(df_all, "Negozio B", "PRODUTTIVITA")
    assert "gen" in p and "feb" in p  # sotto soglia solo a gennaio e febbraio
    assert "giu" not in p.split("Da giu")[0]


def test_interventi_numeri_negozio_c(df_all):
    t = _testo_negozio(df_all, "Negozio C", "MARGINE")
    assert "16,6%" in t and "48%" in t


def test_nessuna_frase_fissa_contraddice_i_dati(df_all):
    vietate = ["-15%", "5,3x", "da 53%", "89 (giu)", "79 (ago)"]
    for _neg, problema in _testi(df_all):
        for v in vietate:
            assert v not in problema, (v, problema)


def test_note_qualitative_sono_citate_come_note_del_negozio(df_all):
    t = _testo_negozio(df_all, "Negozio B", "PERSONALE")
    assert "Nota del negozio" in t


def test_interventi_cambiano_se_cambiano_i_dati(df_all):
    modificato = copy.deepcopy(df_all)
    maschera = modificato["Negozio"].str.startswith("Negozio A")
    modificato.loc[maschera, "Stock"] = modificato.loc[maschera, "Stock"] * 2
    prima = _testo_negozio(df_all, "Negozio A", "STOCK")
    dopo = _testo_negozio(modificato, "Negozio A", "STOCK")
    assert prima != dopo
    assert "164.000" in dopo


def test_soglia_conversione_viene_segnalata_solo_se_violata(df_all):
    base = [p for _n, p in _testi(df_all) if p.startswith("CONVERSIONE")][0]
    assert "nessuna soglia violata" in base
    peggiorato = copy.deepcopy(df_all)
    peggiorato.loc[peggiorato.index[0], "Conv_pct"] = 0.05  # sotto la soglia del 15%
    nuovo = [p for _n, p in _testi(peggiorato) if p.startswith("CONVERSIONE")][0]
    assert "soglia violata" in nuovo and "nessuna" not in nuovo


# ── esecuzione completa ─────────────────────────────────────────────────────
def test_script_produce_il_file_con_cinque_fogli(tmp_path):
    out = tmp_path / "analisi_test.xlsx"
    res = subprocess.run(
        [sys.executable, os.path.join(ROOT, "script", "analisi_kpi.py"), "--output", str(out)],
        capture_output=True,
        text=True,
        cwd=ROOT,
    )
    assert res.returncode == 0, res.stderr
    assert "OUTPUT_FILE=" in res.stdout and "OUTPUT_BASENAME=analisi_test.xlsx" in res.stdout
    assert openpyxl.load_workbook(out).sheetnames == FOGLI_ATTESI


def test_grafico_trend_ha_assi_visibili(tmp_path):
    out = tmp_path / "grafico.xlsx"
    subprocess.run(
        [sys.executable, os.path.join(ROOT, "script", "analisi_kpi.py"), "--output", str(out)],
        check=True,
        capture_output=True,
        cwd=ROOT,
    )
    grafici = openpyxl.load_workbook(out)["Trend Mensile"]._charts
    assert grafici, "nessun grafico nel foglio Trend Mensile"
    for g in grafici:
        assert g.x_axis.delete is False and g.y_axis.delete is False
