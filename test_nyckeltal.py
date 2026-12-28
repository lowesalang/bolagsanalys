"""
Tester för nyckeltal.py. Kräver ingen internetanslutning: datan byggs här.

    python test_nyckeltal.py

Facit för Lifco är kontrollerat mot bolagets årsredovisning 2025 (se README).
"""
import math
import tempfile
from pathlib import Path

import pandas as pd

from nyckeltal import Data, berakna

AR = pd.to_datetime(["2022-12-31", "2023-12-31", "2024-12-31", "2025-12-31"])


def gora_data(inc_rader, bal_rader, info=None, ar=AR):
    inc = pd.DataFrame(inc_rader, index=ar).T
    bal = pd.DataFrame(bal_rader, index=ar).T
    standard = {"symbol": "TEST", "longName": "Testbolag", "quoteType": "EQUITY",
                "currency": "SEK", "financialCurrency": "SEK", "marketCap": 131_177_660_416}
    standard.update(info or {})
    return Data("TEST", inc, bal, standard, "2026-12-03", "test")


def lifco(**andringar):
    inc = {"Total Revenue": [21552e6, 24454e6, 26137e6, 28251e6],
           "EBITDA": [5121e6, 6282e6, 6654e6, 7021e6],
           "Net Income": [2784e6, 3274e6, 3301e6, 3633e6]}
    bal = {"Stockholders Equity": [13238e6, 15212e6, 18257e6, 19137e6],
           "Total Debt": [8263e6, 9521e6, 10356e6, 10964e6],
           "Capital Lease Obligations": [1040e6, 1179e6, 1207e6, 1316e6],
           "Cash And Cash Equivalents": [1703e6, 1591e6, 1517e6, 1878e6],
           "Minority Interest": [101e6, 119e6, 152e6, 140e6]}
    for falt in andringar:          # lifco(EBITDA=None) tar bort fältet
        inc.pop(falt, None)
        bal.pop(falt, None)
    return inc, bal


def v(analys, namn):
    return analys.get(namn).varde


def nara(a, b, tol=1e-3):
    return abs(a - b) < tol


# ---------- Testfall ----------

def test_lifco_facit():
    a = berakna(gora_data(*lifco()))
    assert nara(v(a, "Omsättningstillväxt, senaste år"), 0.0809)
    assert nara(v(a, "Omsättning, CAGR"), 0.0944)
    assert nara(v(a, "EBITDA-marginal"), 0.2485)
    assert nara(v(a, "ROE"), 0.1943)
    assert nara(v(a, "P/E"), 36.107)
    assert nara(v(a, "Nettoskuld/EBITDA (inkl. leasing)"), 1.2941)
    assert nara(v(a, "Nettoskuld/EBITDA (exkl. leasing)"), 1.1067)
    assert nara(v(a, "EV/EBITDA"), 19.998)


def test_uttrakning_och_excelformel_foljer_samma_mall():
    b = berakna(gora_data(*lifco())).get("EBITDA-marginal")
    assert b.utrakning() == "7 021,0 / 28 251,0 = 0,2485"
    assert b.excelformel(["A1", "A2"]) == "=A1/A2"


def lifco_utan_ebitda_rad():
    """Som Yahoo levererar datan sedan december 2026: ingen EBITDA-rad, men EBIT
    och avskrivningar. Beloppen är Lifcos faktiska enligt Yahoo."""
    inc, bal = lifco(EBITDA=None)
    inc["EBIT"] = [3970e6, 4800e6, 4970e6, 5164e6]
    inc["Reconciled Depreciation"] = [1151e6, 1482e6, 1684e6, 1857e6]
    return inc, bal


def test_ebitda_raknas_fran_ebit_och_avskrivningar():
    a = berakna(gora_data(*lifco_utan_ebitda_rad()))
    b = a.get("EBITDA-marginal")
    assert nara(b.varde, 0.2485)                  # samma som med Yahoos gamla EBITDA-rad
    assert b.indata[0].namn == "EBITDA (EBIT + avskrivningar)"
    assert "EBIT" in b.indata[0].kalltext() and "5 164,0" in b.indata[0].kalltext()
    assert nara(v(a, "EV/EBITDA"), 19.998)
    assert nara(v(a, "Nettoskuld/EBITDA (inkl. leasing)"), 1.2941)
    assert list(a.historik["EBITDA"].round(0)) == [5121, 6282, 6654, 7021]


def test_hog_roe_och_hogt_pe_far_not():
    inc, bal = lifco()
    inc["Net Income"] = [2784e6, 3274e6, 3301e6, 1000e6]        # P/E ca 131
    bal["Stockholders Equity"] = [1e9, 1e9, 1e9, 1e9]          # ROE 100 %
    a = berakna(gora_data(inc, bal))
    assert any("50 %" in n for n in a.get("ROE").noter)
    assert any("nära noll" in n for n in a.get("P/E").noter)


def test_forlustbolag_ger_inget_pe():
    inc, bal = lifco()
    inc["Net Income"] = [100e6, 50e6, 20e6, -300e6]
    a = berakna(gora_data(inc, bal))
    assert not a.get("P/E").beraknad
    assert "negativt" in a.get("P/E").orsak
    assert a.get("ROE").beraknad and v(a, "ROE") < 0      # negativ ROE är meningsfull


def test_bank_utan_ebitda():
    inc, bal = lifco(EBITDA=None)
    a = berakna(gora_data(inc, bal, {"sector": "Financial Services"}))
    for namn in ["EBITDA-marginal", "Nettoskuld/EBITDA (inkl. leasing)", "EV/EBITDA"]:
        assert not a.get(namn).beraknad
    assert a.get("ROE").beraknad and a.get("P/E").beraknad
    assert any("Financial Services" in w for w in a.varningar)


def test_annan_handelsvaluta_raknas_om():
    # Handlas i SEK, rapporterar i USD (som t.ex. Autoliv SDB). 10,5 SEK per USD.
    data = gora_data(*lifco(), {"financialCurrency": "USD", "_vaxelkurs": 10.5,
                                "_vaxelkurs_ticker": "USDSEK=X"})
    a = berakna(data)
    pe = a.get("P/E")
    assert nara(pe.varde, 36.107 / 10.5)
    assert pe.mall == "({0} / {2}) / {1}"
    assert any("växelkurs" in w for w in a.varningar)


def test_valuta_utan_vaxelkurs_ger_inget_pe():
    a = berakna(gora_data(*lifco(), {"financialCurrency": "USD"}))
    assert not a.get("P/E").beraknad and not a.get("EV/EBITDA").beraknad


def test_saknad_skuld_gissas_inte():
    a = berakna(gora_data(*lifco(**{"Total Debt": None})))
    assert not a.get("Nettoskuld/EBITDA (inkl. leasing)").beraknad
    assert "skuldfritt" in a.get("Nettoskuld/EBITDA (inkl. leasing)").orsak


def test_saknad_leasing_och_minoritet_antas_noll_med_not():
    a = berakna(gora_data(*lifco(**{"Capital Lease Obligations": None, "Minority Interest": None})))
    exkl = a.get("Nettoskuld/EBITDA (exkl. leasing)")
    assert nara(exkl.varde, v(a, "Nettoskuld/EBITDA (inkl. leasing)"))
    assert any("antas vara 0" in n for n in exkl.noter)


def test_negativt_eget_kapital():
    inc, bal = lifco()
    bal["Stockholders Equity"] = [-500e6, -400e6, -300e6, -200e6]
    assert not berakna(gora_data(inc, bal)).get("ROE").beraknad


def test_bara_ett_ar():
    ar = pd.to_datetime(["2025-12-31"])
    data = gora_data({"Total Revenue": [1e9], "EBITDA": [2e8], "Net Income": [1e8]},
                     {"Stockholders Equity": [5e8], "Total Debt": [1e8],
                      "Cash And Cash Equivalents": [5e7]}, ar=ar)
    a = berakna(data)
    assert not a.get("Omsättning, CAGR").beraknad
    assert not a.get("ROE").beraknad
    assert a.get("EBITDA-marginal").beraknad


def test_andrat_rakenskapsar_flaggas():
    ar = pd.to_datetime(["2022-12-31", "2023-12-31", "2024-12-31", "2025-06-30"])
    a = berakna(gora_data(*lifco(), ar=ar))
    assert any("dagar isär" in n for n in a.get("Omsättningstillväxt, senaste år").noter)


def test_excelexport_fungerar_i_alla_fall():
    from analys import exportera_excel
    fall = [gora_data(*lifco()),
            gora_data(*lifco_utan_ebitda_rad()),
            gora_data(*lifco(EBITDA=None), {"sector": "Financial Services"}),
            gora_data(*lifco(), {"financialCurrency": "USD", "_vaxelkurs": 10.5,
                                 "_vaxelkurs_ticker": "USDSEK=X"})]
    with tempfile.TemporaryDirectory() as mapp:
        for i, data in enumerate(fall):
            fil = Path(mapp) / f"t{i}.xlsx"
            exportera_excel(berakna(data), fil)
            assert fil.stat().st_size > 0


if __name__ == "__main__":
    tester = [(n, f) for n, f in globals().items() if n.startswith("test_")]
    fel = 0
    for namn, f in tester:
        try:
            f()
            print(f"OK    {namn}")
        except AssertionError as e:
            fel += 1
            print(f"FEL   {namn} {e}")
    print(f"\n{len(tester) - fel} av {len(tester)} tester gick igenom.")
    raise SystemExit(1 if fel else 0)
