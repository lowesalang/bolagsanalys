"""
Analys av ett valfritt bolag på Yahoo Finance.

    python analys.py                  frågar efter ticker eller bolagsnamn
    python analys.py LIFCO-B.ST       analyserar en ticker direkt
    python analys.py "volvo"          söker på namn och visar träffar
    python analys.py AAPL --uppdatera hämtar ny data i stället för sparad

Skriver ut nyckeltalen och, för varje tal, formeln, vilka Yahoo-fält och
perioder som användes och uträkningen med siffror. Sparar dessutom
rapporter/<ticker>.xlsx där varje nyckeltal är en Excelformel som pekar på
fliken Indata, som i sin tur pekar på Yahoos rådata. Klicka på en cell i
Excel för att följa talet hela vägen tillbaka till källan.
"""
import argparse
import sys
from pathlib import Path

from nyckeltal import DataFel, analysera, fmt_tal, sok

RAPPORTMAPP = Path("rapporter")
BRED = 78


# =====================================================================
# 1. Utskrift i terminalen
# =====================================================================

def _radbryt(text, indrag, bredd=BRED):
    """Bryter långa rader så att utskriften blir läsbar."""
    ord_, rader, rad_ = text.split(), [], ""
    for o in ord_:
        if rad_ and len(rad_) + 1 + len(o) > bredd - indrag:
            rader.append(rad_)
            rad_ = o
        else:
            rad_ = f"{rad_} {o}".strip()
    rader.append(rad_)
    return ("\n" + " " * indrag).join(rader)


def skriv_ut(a):
    info = a.data.info
    print("=" * BRED)
    print(f"{a.namn}  |  {a.data.ticker}  |  {info.get('exchange') or ''}")
    print(f"Rapportvaluta: {a.valuta or 'okänd'}   Handelsvaluta: {(info.get('currency') or 'okänd')}"
          f"   Sektor: {info.get('sector') or 'okänd'}")
    print(f"Data: Yahoo Finance via yfinance, hämtad {a.data.hamtad} ({a.data.kalla})")
    print("=" * BRED)

    if a.varningar:
        print("\nVARNINGAR")
        for v in a.varningar:
            print("  ! " + _radbryt(v, 4))

    print(f"\nNYCKELTAL (senaste räkenskapsår {a.senaste_ar})")
    for i, b in enumerate(a.berakningar, 1):
        print(f"  [{i}] {b.namn:<38}{b.visa():>14}")

    print("\nSPÅRNING")
    for i, b in enumerate(a.berakningar, 1):
        print("-" * BRED)
        print(f"[{i}] {b.namn} = {b.visa()}")
        print(f"    Formel:     {b.formel}")
        if b.indata:
            for j, d in enumerate(b.indata):
                etikett = "Indata:" if j == 0 else ""
                print(f"    {etikett:<12}{{{j}}} {d.namn:<30}{d.text():>16}")
                print(f"{'':20}{d.kalltext(a.data.hamtad)}")
        if b.beraknad:
            print(f"    Mall:       {b.mall}")
            print(f"    Uträkning:  {b.utrakning()}")
        else:
            print(f"    Ej beräknat: {_radbryt(b.orsak, 17)}")
        for n in b.noter:
            print(f"    Not:        {_radbryt(n, 16)}")
    print("-" * BRED)

    h = a.historik
    if not h.empty:
        print(f"\nHISTORIK (M{a.valuta})")
        print(f"  {'År':<12}{'Omsättning':>12}{'Tillväxt':>10}{'EBITDA':>11}"
              f"{'Marginal':>10}{'Nettores.':>11}{'ROE':>8}")
        for ar, r in h.iterrows():
            def p(x):
                return fmt_tal(x * 100, 1) + "%" if x == x else "-"
            def m(x):
                return fmt_tal(x, 0) if x == x else "-"
            print(f"  {ar:<12}{m(r['Omsättning']):>12}{p(r['Tillväxt']):>10}{m(r['EBITDA']):>11}"
                  f"{p(r['EBITDA-marginal']):>10}{m(r['Nettoresultat']):>11}{p(r['ROE']):>8}")


# =====================================================================
# 2. Excel med spårbara formler
# =====================================================================

def exportera_excel(a, fil):
    import xlsxwriter
    from xlsxwriter.utility import quote_sheetname, xl_rowcol_to_cell

    wb = xlsxwriter.Workbook(fil)
    F = {
        "titel": wb.add_format({"bold": True, "font_size": 14}),
        "rubrik": wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1, "text_wrap": True,
                                 "valign": "top"}),
        "text": wb.add_format({"text_wrap": True, "valign": "top"}),
        "kursiv": wb.add_format({"italic": True, "font_color": "#595959", "text_wrap": True}),
        "varning": wb.add_format({"font_color": "#9C0006", "text_wrap": True}),
        "procent": wb.add_format({"num_format": "0.0%", "valign": "top", "bold": True}),
        "multipel": wb.add_format({"num_format": '0.00"x"', "valign": "top", "bold": True}),
        "milj": wb.add_format({"num_format": "#,##0.0", "valign": "top"}),
        "kurs": wb.add_format({"num_format": "0.0000", "valign": "top"}),
        "ar": wb.add_format({"num_format": "0.00", "valign": "top"}),
        "hel": wb.add_format({"num_format": "#,##0"}),
        "pct": wb.add_format({"num_format": "0.0%"}),
    }
    ws_n = wb.add_worksheet("Nyckeltal")
    ws_i = wb.add_worksheet("Indata")
    ws_h = wb.add_worksheet("Historik")
    ws_r = wb.add_worksheet("Resultaträkning")
    ws_b = wb.add_worksheet("Balansräkning")
    ws_m = wb.add_worksheet("Marknadsdata")

    # --- Rådata exakt som Yahoo levererade den, äldsta året först ---
    def skriv_radata(ws, df, namn):
        ref = {}
        ws.write(0, 0, "Yahoo-fält", F["rubrik"])
        ws.set_column(0, 0, 48)
        if df.empty:
            ws.write(1, 0, "Ingen data från Yahoo.")
            return ref
        kolumner = sorted(df.columns)
        ws.set_column(1, len(kolumner), 18, F["hel"])
        for c, d in enumerate(kolumner, 1):
            ws.write(0, c, str(d.date()), F["rubrik"])
        for r, falt in enumerate(df.index, 1):
            ws.write(r, 0, falt)
            for c, d in enumerate(kolumner, 1):
                v = df.loc[falt, d]
                if hasattr(v, "iloc"):
                    v = v.iloc[0]
                if v == v and v is not None:
                    ws.write_number(r, c, float(v))
                    ref.setdefault((falt, d), quote_sheetname(namn) + "!" + xl_rowcol_to_cell(r, c, True, True))
        ws.freeze_panes(1, 1)
        return ref

    ref_inc = skriv_radata(ws_r, a.data.inc, "Resultaträkning")
    ref_bal = skriv_radata(ws_b, a.data.bal, "Balansräkning")

    # --- Marknadsdata ---
    info = a.data.info
    ref_info = {}
    ws_m.set_column(0, 0, 26)
    ws_m.set_column(1, 1, 22)
    ws_m.set_column(2, 2, 60)
    for c, t in enumerate(["Fält", "Värde", "Beskrivning"]):
        ws_m.write(0, c, t, F["rubrik"])
    rader = [(info.get("_borsvarde_kalla") or "marketCap", info.get("marketCap"),
              f"Börsvärde i {(info.get('currency') or '').upper()}, hämtat {a.data.hamtad}")]
    if info.get("_vaxelkurs_ticker"):
        rader.append((info["_vaxelkurs_ticker"], info.get("_vaxelkurs"),
                      f"Växelkurs, hämtad {a.data.hamtad}"))
    for k in ["currentPrice", "currency", "financialCurrency", "exchange", "quoteType", "sector", "industry"]:
        rader.append((k, info.get(k), ""))
    for r, (k, v, besk) in enumerate(rader, 1):
        ws_m.write(r, 0, k)
        if isinstance(v, (int, float)):
            ws_m.write_number(r, 1, float(v), F["hel"] if abs(v) > 1000 else F["kurs"])
        else:
            ws_m.write(r, 1, "" if v is None else str(v))
        ws_m.write(r, 2, besk)
        ref_info[k] = "Marknadsdata!" + xl_rowcol_to_cell(r, 1, True, True)

    # --- Indata: varje tal som används, en gång, med formel mot rådatan ---
    ws_i.set_column(0, 0, 5)
    ws_i.set_column(1, 1, 30)
    ws_i.set_column(2, 2, 14)
    ws_i.set_column(3, 3, 8)
    ws_i.set_column(4, 4, 58)
    ws_i.set_column(5, 5, 52)
    for c, t in enumerate(["Nr", "Post", "Värde", "Enhet", "Källa", "Används i"]):
        ws_i.write(0, c, t, F["rubrik"])

    unika = {}        # nyckel -> (rad, Indata, [nyckeltal])
    for b in a.berakningar:
        if not b.beraknad:
            continue
        for d in b.indata:
            k = d.kalla if d.kalla[0] != "antagande" else d.kalla + (d.namn,)
            if k not in unika:
                unika[k] = [len(unika) + 1, d, []]
            if b.namn not in unika[k][2]:
                unika[k][2].append(b.namn)

    cell_for = {}
    for k, (r, d, anvands) in unika.items():
        fmt = {"valuta": F["milj"], "kurs": F["kurs"], "år": F["ar"]}[d.typ]
        ws_i.write_number(r, 0, r)
        ws_i.write(r, 1, d.namn, F["text"])
        delning = "/1000000" if d.typ == "valuta" else ""
        kalla = d.kalla
        if kalla[0] == "inc" and (kalla[1], kalla[2]) in ref_inc:
            ws_i.write_formula(r, 2, f"={ref_inc[(kalla[1], kalla[2])]}{delning}", fmt, d.visat)
        elif kalla[0] == "inc_summa" and all((f, kalla[2]) in ref_inc for f, _ in kalla[1]):
            summa = "+".join(ref_inc[(f, kalla[2])] for f, _ in kalla[1])
            ws_i.write_formula(r, 2, f"=({summa}){delning}", fmt, d.visat)
        elif kalla[0] == "bal" and (kalla[1], kalla[2]) in ref_bal:
            ws_i.write_formula(r, 2, f"={ref_bal[(kalla[1], kalla[2])]}{delning}", fmt, d.visat)
        elif kalla[0] == "info" and kalla[1] in ref_info:
            ws_i.write_formula(r, 2, f"={ref_info[kalla[1]]}{delning}", fmt, d.visat)
        else:
            ws_i.write_number(r, 2, d.visat, fmt)
        ws_i.write(r, 3, d.enhet)
        ws_i.write(r, 4, d.kalltext(a.data.hamtad), F["text"])
        ws_i.write(r, 5, ", ".join(anvands), F["text"])
        cell_for[k] = "Indata!" + xl_rowcol_to_cell(r, 2, True, True)
    ws_i.freeze_panes(1, 0)

    # --- Nyckeltal: formler som pekar på Indata ---
    ws_n.set_column(0, 0, 34)
    ws_n.set_column(1, 1, 13)
    ws_n.set_column(2, 2, 44)
    ws_n.set_column(3, 3, 44)
    ws_n.set_column(4, 4, 70)
    ws_n.write(0, 0, f"{a.namn} ({a.data.ticker})", F["titel"])
    ws_n.write(1, 0, f"Rapportvaluta {a.valuta}, belopp i miljoner. Senaste räkenskapsår {a.senaste_ar}. "
                     f"Källa: Yahoo Finance via yfinance, hämtad {a.data.hamtad}.", F["kursiv"])
    ws_n.write(2, 0, "Klicka på ett värde i kolumn B för att se formeln. Den pekar på fliken Indata, "
                     "som i sin tur pekar på Yahoos rådata i flikarna Resultaträkning och Balansräkning.",
               F["kursiv"])
    for c, t in enumerate(["Nyckeltal", "Värde", "Formel", "Uträkning (miljoner)", "Kommentar"]):
        ws_n.write(4, c, t, F["rubrik"])
    r = 5
    for b in a.berakningar:
        ws_n.write(r, 0, b.namn, F["text"])
        if b.beraknad:
            celler = [cell_for[d.kalla if d.kalla[0] != "antagande" else d.kalla + (d.namn,)]
                      for d in b.indata]
            ws_n.write_formula(r, 1, b.excelformel(celler), F[b.format], b.varde)
            ws_n.write(r, 3, b.utrakning(), F["text"])
            ws_n.write(r, 4, " ".join(b.noter), F["text"])
        else:
            ws_n.write(r, 1, "ej beräknat", F["varning"])
            ws_n.write(r, 4, b.orsak, F["varning"])
        ws_n.write(r, 2, b.formel, F["text"])
        r += 1
    if a.varningar:
        r += 1
        ws_n.write(r, 0, "Varningar", F["rubrik"])
        for v in a.varningar:
            r += 1
            ws_n.merge_range(r, 0, r, 4, v, F["varning"])
            ws_n.set_row(r, 30)
    ws_n.activate()

    # --- Historik ---
    h = a.historik
    kol = list(h.columns)
    ws_h.write(0, 0, h.index.name, F["rubrik"])
    ws_h.set_column(0, 0, 18)
    ws_h.set_column(1, len(kol), 15)
    for c, k in enumerate(kol, 1):
        ws_h.write(0, c, k + ("" if k in ("Tillväxt", "EBITDA-marginal", "ROE") else f" (M{a.valuta})"),
                   F["rubrik"])
    for rr, (ar, rad_) in enumerate(h.iterrows(), 1):
        ws_h.write(rr, 0, ar)
        for c, k in enumerate(kol, 1):
            v = rad_[k]
            if v == v:
                ws_h.write_number(rr, c, float(v),
                                  F["pct"] if k in ("Tillväxt", "EBITDA-marginal", "ROE") else F["hel"])
    ws_h.write(len(h) + 2, 0, "Räknat med samma definitioner som på fliken Nyckeltal. "
                              "ROE kräver eget kapital året innan, så första året är tomt.", F["kursiv"])
    wb.close()


# =====================================================================
# 3. Val av bolag
# =====================================================================

def valj_ur_sok(text, interaktiv):
    traffar = [t for t in sok(text) if t[3] in ("EQUITY", "")]
    if not traffar:
        print(f"Inga aktier hittades för '{text}'.")
        return None
    print(f"\nTräffar för '{text}':")
    for i, (sym, namn, bors, _) in enumerate(traffar, 1):
        print(f"  {i}. {sym:<16}{namn[:40]:<42}{bors}")
    if not interaktiv:
        print("\nKör igen med en av tickrarna ovan, t.ex. python analys.py " + traffar[0][0])
        return None
    val = input("\nVälj nummer (Enter för att avbryta): ").strip()
    if val.isdigit() and 1 <= int(val) <= len(traffar):
        return traffar[int(val) - 1][0]
    return None


def kor(text, uppdatera, excel, interaktiv):
    try:
        a = analysera(text, uppdatera)
    except DataFel as e:
        print(f"\n'{text}' gav ingen data som ticker. Söker på bolagsnamn i stället ...")
        ticker = valj_ur_sok(text, interaktiv)
        if not ticker:
            print(f"\n{e}")
            return False
        try:
            a = analysera(ticker, uppdatera)
        except DataFel as e2:
            print(f"\n{e2}")
            return False

    skriv_ut(a)
    if excel:
        RAPPORTMAPP.mkdir(exist_ok=True)
        fil = RAPPORTMAPP / f"{a.data.ticker.replace('/', '_')}.xlsx"
        try:
            exportera_excel(a, fil)
            print(f"\nExcelrapport sparad: {fil}")
        except PermissionError:
            print(f"\nKunde inte spara {fil}. Är filen öppen i Excel? Stäng den och kör igen.")
    return True


def main():
    p = argparse.ArgumentParser(description="Nyckeltal med spårbara uträkningar för valfritt bolag.")
    p.add_argument("bolag", nargs="*", help="Ticker (t.ex. LIFCO-B.ST, AAPL) eller bolagsnamn")
    p.add_argument("--uppdatera", action="store_true", help="hämta ny data i stället för sparad")
    p.add_argument("--ingen-excel", action="store_true", help="skapa ingen Excelfil")
    arg = p.parse_args()

    if arg.bolag:
        ok = kor(" ".join(arg.bolag), arg.uppdatera, not arg.ingen_excel, interaktiv=False)
        sys.exit(0 if ok else 1)

    print("Skriv en ticker (t.ex. LIFCO-B.ST, VOLV-B.ST, AAPL) eller ett bolagsnamn.")
    while True:
        try:
            text = input("\nBolag (Enter för att avsluta): ").strip()
        except (EOFError, KeyboardInterrupt):
            break
        if not text:
            break
        kor(text, arg.uppdatera, not arg.ingen_excel, interaktiv=True)


if __name__ == "__main__":
    main()
