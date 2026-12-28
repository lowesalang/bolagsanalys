"""
Nyckeltal för valfritt bolag som finns på Yahoo Finance.

Varje nyckeltal returneras som en Berakning som innehåller:
  - formeln i ord,
  - exakt vilka Yahoo-fält och perioder som användes (Indata),
  - uträkningen med siffror insatta,
  - noter om datan och om när måttet inte är meningsfullt.

Samma formelmall används för att räkna i Python, skriva uträkningen i
terminalen och skriva formeln i Excel. De tre kan därför inte glida isär.
"""
import json
import math
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import pandas as pd

NAN = float("nan")
CACHE = Path("data")

# ---------- Yahoo-fält som verktyget läser ----------
# Samlade här så att det syns exakt vilka rader i Yahoos data som används.
OMSATTNING = "Total Revenue"
EBITDA = "EBITDA"                           # finns inte längre hos Yahoo för alla bolag
EBIT = "EBIT"                               # används för att räkna EBITDA när raden saknas
AVSKRIVNINGAR = "Reconciled Depreciation"   # Yahoos av- och avskrivningsrad
NETTORESULTAT = "Net Income"                # hänförligt till moderbolagets aktieägare
EGET_KAPITAL = "Stockholders Equity"        # hänförligt till moderbolagets aktieägare
TOTAL_SKULD = "Total Debt"                  # kort + lång räntebärande skuld inkl. leasing
LEASING = "Capital Lease Obligations"
KASSA = "Cash And Cash Equivalents"
KASSA_RESERV = "Cash Cash Equivalents And Short Term Investments"
MINORITET = "Minority Interest"
ANTAL_AKTIER = "Ordinary Shares Number"

INFO_NYCKLAR = ["symbol", "shortName", "longName", "exchange", "quoteType",
                "currency", "financialCurrency", "marketCap", "sector",
                "industry", "currentPrice", "regularMarketPrice"]


class DataFel(Exception):
    """Fel när data inte kan hämtas, t.ex. felaktig ticker."""


# =====================================================================
# 1. Datahämtning med cache
# =====================================================================

@dataclass
class Data:
    ticker: str
    inc: pd.DataFrame      # resultaträkning, en kolumn per räkenskapsår
    bal: pd.DataFrame      # balansräkning
    info: dict             # marknadsdata (börsvärde, valuta m.m.)
    hamtad: str            # datum då datan hämtades från Yahoo
    kalla: str             # "Yahoo Finance" eller "cache"


def _mappnamn(ticker):
    return CACHE / re.sub(r"[^A-Za-z0-9._-]", "_", ticker)


def _vaxelkurs(fran, till):
    """Hämtar dagens växelkurs, t.ex. USD -> SEK via Yahoos ticker USDSEK=X."""
    import yfinance as yf
    fx_ticker = f"{fran}{till}=X"
    try:
        kurs = yf.Ticker(fx_ticker).fast_info["last_price"]
    except Exception:
        kurs = None
    return fx_ticker, (float(kurs) if kurs else None)


def hamta_data(ticker, uppdatera=False):
    """Hämtar årsdata för en ticker. Sparar till data/<ticker>/ och läser
    därifrån nästa gång, eftersom Yahoo begränsar antalet anrop.
    uppdatera=True tvingar fram en ny hämtning."""
    ticker = ticker.strip().upper()
    mapp = _mappnamn(ticker)
    if not uppdatera and (mapp / "info.json").exists():
        return _las_cache(ticker, mapp)

    import yfinance as yf
    t = yf.Ticker(ticker)
    try:
        inc = t.income_stmt
        bal = t.balance_sheet
    except Exception as e:
        raise DataFel(f"Kunde inte hämta {ticker} från Yahoo ({e}). "
                      "Yahoo kan tillfälligt begränsa antalet anrop; vänta en stund.")
    if (inc is None or inc.empty) and (bal is None or bal.empty):
        raise DataFel(f"Yahoo har ingen årsredovisningsdata för '{ticker}'. "
                      "Kontrollera tickern på finance.yahoo.com (svenska aktier slutar "
                      "på .ST, t.ex. LIFCO-B.ST) och att datorn är ansluten till internet.")
    try:
        full_info = t.info or {}
    except Exception:
        full_info = {}
    info = {k: full_info.get(k) for k in INFO_NYCKLAR}
    info["symbol"] = info.get("symbol") or ticker

    if info.get("marketCap") is None:
        try:
            mc = t.fast_info["market_cap"]
            if mc:
                info["marketCap"] = float(mc)
                info["_borsvarde_kalla"] = "fast_info.market_cap"
        except Exception:
            pass

    # Om aktien handlas i en annan valuta än bolaget rapporterar i måste
    # börsvärdet räknas om innan det jämförs med resultatet.
    handel = info.get("currency")
    rapport = info.get("financialCurrency") or handel
    if handel and rapport and handel.upper() != rapport.upper():
        info["_vaxelkurs_ticker"], info["_vaxelkurs"] = _vaxelkurs(rapport.upper(), handel.upper())

    data = Data(ticker, inc if inc is not None else pd.DataFrame(),
                bal if bal is not None else pd.DataFrame(),
                info, str(date.today()), "Yahoo Finance")
    _spara_cache(mapp, data)
    return data


def _spara_cache(mapp, data):
    mapp.mkdir(parents=True, exist_ok=True)
    for namn, df in (("resultatrakning.csv", data.inc), ("balansrakning.csv", data.bal)):
        if not df.empty:
            df.to_csv(mapp / namn, encoding="utf-8")
    with open(mapp / "info.json", "w", encoding="utf-8") as f:
        json.dump({"hamtad": data.hamtad, "info": data.info}, f, ensure_ascii=False, indent=2)


def _las_cache(ticker, mapp):
    def las(namn):
        fil = mapp / namn
        if not fil.exists():
            return pd.DataFrame()
        df = pd.read_csv(fil, index_col=0, encoding="utf-8")
        df.columns = pd.to_datetime(df.columns)
        return df
    with open(mapp / "info.json", encoding="utf-8") as f:
        sparat = json.load(f)
    return Data(ticker, las("resultatrakning.csv"), las("balansrakning.csv"),
                sparat["info"], sparat["hamtad"], "cache")


def sok(text, antal=8):
    """Söker efter bolag på namn via Yahoo. Returnerar (ticker, namn, börs, typ)."""
    import yfinance as yf
    try:
        traffar = yf.Search(text, max_results=antal, news_count=0,
                            lists_count=0, raise_errors=False).quotes
    except Exception:
        return []
    return [(q["symbol"], q.get("shortname") or q.get("longname") or "",
             q.get("exchDisp") or q.get("exchange") or "", q.get("quoteType") or "")
            for q in traffar if q.get("symbol")]


# =====================================================================
# 2. Byggstenar för spårbara beräkningar
# =====================================================================

def rad(df, namn):
    """Hämtar en rad, t.ex. 'Total Revenue', som en Series sorterad äldst först
    och utan tomma år. Saknas raden returneras en tom Series."""
    if df is None or df.empty or namn not in df.index:
        return pd.Series(dtype=float)
    s = df.loc[namn]
    if isinstance(s, pd.DataFrame):          # dubblettrad i Yahoos data
        s = s.iloc[0]
    s = pd.to_numeric(s, errors="coerce").dropna()
    s.index = pd.to_datetime(s.index)
    return s.sort_index()


def senaste(s, standard=NAN):
    return s.iloc[-1] if len(s) > 0 else standard


def fmt_tal(x, dec=1):
    """Svenskt talformat: 28 251,0"""
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return "saknas"
    return f"{x:,.{dec}f}".replace(",", " ").replace(".", ",")


@dataclass
class Indata:
    namn: str          # t.ex. "Omsättning, år t"
    varde: float       # i hela valutaenheter för typen "valuta"
    kalla: tuple       # ("inc"/"bal", fält, datum) | ("info", nyckel) | ("ar", d0, d1) | ("antagande", text)
    typ: str = "valuta"   # "valuta", "kurs" eller "år"
    valuta: str = ""

    @property
    def visat(self):
        """Värdet så som det används i formeln: miljoner för belopp."""
        return self.varde / 1e6 if self.typ == "valuta" else self.varde

    @property
    def enhet(self):
        return {"valuta": f"M{self.valuta}", "år": "år"}.get(self.typ, "")

    def tal(self):
        """Bara siffran, t.ex. '28 251,0'."""
        if self.typ == "år" and float(self.visat).is_integer():
            return str(int(self.visat))
        return fmt_tal(self.visat, {"valuta": 1, "kurs": 4, "år": 2}[self.typ])

    def text(self):
        return f"{self.tal()} {self.enhet}".strip()

    def kalltext(self, hamtad=""):
        k = self.kalla
        if k[0] == "inc":
            return f'Resultaträkning, "{k[1]}", {k[2].date()}'
        if k[0] == "bal":
            return f'Balansräkning, "{k[1]}", {k[2].date()}'
        if k[0] == "inc_summa":
            delar = " + ".join(f'"{f}" {fmt_tal(v / 1e6, 1)}' for f, v in k[1])
            return f"Resultaträkning, {k[2].date()}: {delar}"
        if k[0] == "info":
            return f'Marknadsdata, "{k[1]}", hämtad {hamtad}'
        if k[0] == "ar":
            return f"Beräknat: tid mellan {k[1].date()} och {k[2].date()}"
        return f"Antagande: {k[1]}"


@dataclass
class Berakning:
    namn: str
    format: str            # "procent" eller "multipel"
    formel: str            # formeln i ord
    mall: str              # formelmall med {0}, {1} ... som pekar på indata
    indata: list = field(default_factory=list)
    varde: float = NAN
    orsak: str = ""        # varför nyckeltalet inte kunde räknas
    noter: list = field(default_factory=list)

    @property
    def beraknad(self):
        return not self.orsak and not math.isnan(self.varde)

    def saknas(self, orsak):
        self.orsak = orsak
        self.varde = NAN
        return self

    def rakna(self):
        """Räknar ut värdet ur mallen. ^ betyder upphöjt till, som i Excel."""
        uttryck = self.mall.replace("^", "**").format(*[repr(float(i.visat)) for i in self.indata])
        try:
            v = eval(uttryck, {"__builtins__": {}}, {})
        except ZeroDivisionError:
            return self.saknas("Division med noll.")
        if isinstance(v, complex):
            return self.saknas("Uträkningen ger inget reellt tal.")
        self.varde = float(v)
        return self

    def utrakning(self):
        """Mallen med siffror insatta, t.ex. '7 021,0 / 28 251,0 = 0,2485'."""
        text = self.mall.format(*[i.tal() for i in self.indata])
        if self.beraknad:
            text += f" = {fmt_tal(self.varde, 4)}"
        return text

    def excelformel(self, celler):
        """Mallen med cellreferenser, t.ex. '=Indata!$D$3/Indata!$D$4'."""
        return "=" + self.mall.replace(" ", "").format(*celler)

    def visa(self):
        if not self.beraknad:
            return "ej beräknat"
        if self.format == "procent":
            return fmt_tal(self.varde * 100, 1) + " %"
        return fmt_tal(self.varde, 2) + "x"


# =====================================================================
# 3. Nyckeltalen
# =====================================================================

EBITDA_SAKNAS = ("Yahoo redovisar varken EBITDA eller EBIT och avskrivningar för bolaget. "
                 "Vanligt för banker och försäkringsbolag, där måttet ändå inte är meningsfullt.")
EBITDA_NOT = ("Yahoo levererar ingen EBITDA-rad för bolaget, så EBITDA räknas som "
              f'"{EBIT}" + "{AVSKRIVNINGAR}". För Lifco 2022-2025 gav det exakt samma belopp '
              "som Yahoos tidigare EBITDA-rad.")


def ebitda_serie(inc):
    """EBITDA per år. Använder Yahoos EBITDA-rad om den finns, annars EBIT +
    avskrivningar. Returnerar (serie, metod) där metod är "rad", "summa" eller None."""
    s = rad(inc, EBITDA)
    if len(s):
        return s, "rad"
    ebit, avskr = rad(inc, EBIT), rad(inc, AVSKRIVNINGAR)
    gemensamma = ebit.index.intersection(avskr.index)
    if len(gemensamma):
        return ebit[gemensamma] + avskr[gemensamma], "summa"
    return pd.Series(dtype=float), None


def ebitda_indata(inc, d, valuta):
    """EBITDA för datum d som en Indata. Vid summa syns båda beloppen i källan."""
    s, metod = ebitda_serie(inc)
    if metod == "rad":
        return Indata("EBITDA", s[d], ("inc", EBITDA, d), valuta=valuta)
    ebit, avskr = rad(inc, EBIT)[d], rad(inc, AVSKRIVNINGAR)[d]
    return Indata("EBITDA (EBIT + avskrivningar)", ebit + avskr,
                  ("inc_summa", ((EBIT, float(ebit)), (AVSKRIVNINGAR, float(avskr))), d),
                  valuta=valuta)

def _ettars_kontroll(b, d0, d1):
    dagar = (d1 - d0).days
    if abs(dagar - 365) > 20:
        b.noter.append(f"Perioderna ligger {dagar} dagar isär, inte tolv månader "
                       "(t.ex. ändrat räkenskapsår). Jämförelsen blir missvisande.")


def b_tillvaxt(inc, valuta):
    b = Berakning("Omsättningstillväxt, senaste år", "procent",
                  "Omsättning (år t) / Omsättning (år t-1) - 1", "{0} / {1} - 1")
    s = rad(inc, OMSATTNING)
    if len(s) < 2:
        return b.saknas(f'Kräver minst två år av "{OMSATTNING}". Yahoo har {len(s)}.')
    d0, d1 = s.index[-2], s.index[-1]
    b.indata = [Indata("Omsättning, år t", s[d1], ("inc", OMSATTNING, d1), valuta=valuta),
                Indata("Omsättning, år t-1", s[d0], ("inc", OMSATTNING, d0), valuta=valuta)]
    _ettars_kontroll(b, d0, d1)
    if s[d0] <= 0:
        return b.saknas("Föregående års omsättning är noll eller negativ.")
    b.noter.append("Yahoo skiljer inte på organisk och förvärvad tillväxt.")
    return b.rakna()


def b_cagr(inc, valuta):
    b = Berakning("Omsättning, CAGR", "procent",
                  "(Omsättning sista år / Omsättning första år)^(1 / antal år) - 1",
                  "({0} / {1})^(1 / {2}) - 1")
    s = rad(inc, OMSATTNING)
    if len(s) < 2:
        return b.saknas(f'Kräver minst två år av "{OMSATTNING}". Yahoo har {len(s)}.')
    d0, d1 = s.index[0], s.index[-1]
    ar = round((d1 - d0).days / 365.25, 2)
    if abs(ar - round(ar)) < 0.05:
        ar = float(round(ar))
    b.indata = [Indata("Omsättning, sista år", s[d1], ("inc", OMSATTNING, d1), valuta=valuta),
                Indata("Omsättning, första år", s[d0], ("inc", OMSATTNING, d0), valuta=valuta),
                Indata("Antal år", ar, ("ar", d0, d1), typ="år")]
    if s[d0] <= 0 or s[d1] <= 0:
        return b.saknas("CAGR kräver positiv omsättning både första och sista året.")
    b.noter.append(f"CAGR över {b.indata[2].tal()} år ({d0.year}-{d1.year}). "
                   "Yahoo ger bara cirka fyra års historik.")
    return b.rakna()


def b_ebitda_marginal(inc, valuta):
    b = Berakning("EBITDA-marginal", "procent", "EBITDA / Omsättning", "{0} / {1}")
    (e, metod), o = ebitda_serie(inc), rad(inc, OMSATTNING)
    if e.empty:
        return b.saknas(EBITDA_SAKNAS)
    gemensamma = e.index.intersection(o.index)
    if gemensamma.empty:
        return b.saknas("EBITDA och omsättning saknas för samma år.")
    d = gemensamma[-1]
    b.indata = [ebitda_indata(inc, d, valuta),
                Indata("Omsättning", o[d], ("inc", OMSATTNING, d), valuta=valuta)]
    if metod == "summa":
        b.noter.append(EBITDA_NOT)
    if o[d] <= 0:
        return b.saknas("Omsättningen är noll eller negativ.")
    if d != o.index[-1]:
        b.noter.append(f"EBITDA saknas för {o.index[-1].date()}, därför används {d.date()}.")
    b.noter.append("Yahoos EBITDA justeras inte för jämförelsestörande poster och kan "
                   "skilja sig från bolagets egen definition.")
    return b.rakna()


def b_roe(inc, bal, valuta):
    b = Berakning("ROE", "procent",
                  "Nettoresultat / ((Eget kapital år t + Eget kapital år t-1) / 2)",
                  "{0} / (({1} + {2}) / 2)")
    nr, ek = rad(inc, NETTORESULTAT), rad(bal, EGET_KAPITAL)
    gemensamma = nr.index.intersection(ek.index)
    if gemensamma.empty:
        return b.saknas(f'"{NETTORESULTAT}" och "{EGET_KAPITAL}" saknas för samma år.')
    d1 = gemensamma[-1]
    tidigare = ek.index[ek.index < d1]
    if tidigare.empty:
        return b.saknas("Eget kapital för året innan saknas, så genomsnittet kan inte räknas.")
    d0 = tidigare[-1]
    b.indata = [Indata("Nettoresultat", nr[d1], ("inc", NETTORESULTAT, d1), valuta=valuta),
                Indata("Eget kapital, år t", ek[d1], ("bal", EGET_KAPITAL, d1), valuta=valuta),
                Indata("Eget kapital, år t-1", ek[d0], ("bal", EGET_KAPITAL, d0), valuta=valuta)]
    _ettars_kontroll(b, d0, d1)
    if ek[d1] + ek[d0] <= 0:
        return b.saknas("Genomsnittligt eget kapital är noll eller negativt. ROE är då inte meningsfullt.")
    b.noter.append("Täljare och nämnare avser båda moderbolagets aktieägare (exkl. minoritet).")
    b.rakna()
    if b.beraknad and b.varde > 0.5:
        b.noter.append("ROE över 50 % beror oftast på ett litet eget kapital, t.ex. efter stora "
                       "återköp eller utdelningar, snarare än på exceptionell lönsamhet.")
    return b


def _borsvarde(info, valuta_rapport):
    """Indata för börsvärdet, plus växelkurs om valutorna skiljer sig.
    Returnerar (lista med indata, felmeddelande)."""
    mc = info.get("marketCap")
    handel = (info.get("currency") or valuta_rapport or "").upper()
    if mc is None:
        return [], "Yahoo anger inget börsvärde för tickern."
    nyckel = info.get("_borsvarde_kalla") or "marketCap"
    delar = [Indata(f"Börsvärde ({handel})", float(mc), ("info", nyckel), valuta=handel)]
    if valuta_rapport and handel != valuta_rapport:
        kurs = info.get("_vaxelkurs")
        if not kurs:
            return delar, (f"Aktien handlas i {handel} men bolaget rapporterar i {valuta_rapport}, "
                           "och växelkursen kunde inte hämtas.")
        delar.append(Indata(f"Växelkurs {valuta_rapport}/{handel}", float(kurs),
                            ("info", info["_vaxelkurs_ticker"]), typ="kurs"))
    return delar, ""


def b_pe(inc, info, valuta, hamtad):
    b = Berakning("P/E", "multipel", "Börsvärde / Nettoresultat", "{0} / {1}")
    mc, fel = _borsvarde(info, valuta)
    nr = rad(inc, NETTORESULTAT)
    if nr.empty:
        return b.saknas(f'Yahoo redovisar inget "{NETTORESULTAT}".')
    d = nr.index[-1]
    b.indata = mc[:1] + [Indata("Nettoresultat", nr[d], ("inc", NETTORESULTAT, d), valuta=valuta)] + mc[1:]
    if fel:
        return b.saknas(fel)
    if len(mc) == 2:
        b.formel = "(Börsvärde / växelkurs) / Nettoresultat"
        b.mall = "({0} / {2}) / {1}"
    if nr[d] <= 0:
        return b.saknas("Nettoresultatet är noll eller negativt. P/E är då inte meningsfullt.")
    try:
        manader = round((pd.Timestamp(hamtad) - d).days / 30.44)
        b.noter.append(f"Börsvärdet är från {hamtad}, nettoresultatet avser räkenskapsåret "
                       f"som slutade {d.date()} ({manader} månader tidigare).")
    except (ValueError, TypeError):
        pass
    b.rakna()
    if b.beraknad and b.varde > 100:
        b.noter.append("P/E över 100 betyder oftast att vinsten är nära noll det året. "
                       "Måttet säger då lite om värderingen.")
    return b


def _balansdatum(bal):
    for falt in (TOTAL_SKULD, EGET_KAPITAL):
        s = rad(bal, falt)
        if len(s):
            return s.index[-1]
    return pd.to_datetime(bal.columns).max()


def _balanspost(bal, falt, d, namn, valuta, reserv=None, antag_noll=False):
    """Hämtar en balanspost på datum d. Returnerar (Indata eller None, not)."""
    for f in [falt] + ([reserv] if reserv else []):
        s = rad(bal, f)
        if d in s.index:
            not_ = f'"{falt}" saknas, därför används "{f}".' if f != falt else ""
            return Indata(namn, s[d], ("bal", f, d), valuta=valuta), not_
    if antag_noll:
        return (Indata(namn, 0.0, ("antagande", f'"{falt}" saknas i Yahoo, antas vara 0'),
                       valuta=valuta),
                f'"{falt}" saknas i Yahoo och antas vara 0. Kontrollera i årsredovisningen.')
    return None, ""


def _skuldposter(inc, bal, valuta):
    """Gemensamma indata för skuld- och EV-mått. Returnerar (poster, felmeddelande)."""
    e, metod = ebitda_serie(inc)
    if e.empty:
        return None, EBITDA_SAKNAS
    if bal is None or bal.empty:
        return None, "Balansräkning saknas."
    d_bal = _balansdatum(bal)
    p = {"ebitda": ebitda_indata(inc, e.index[-1], valuta),
         "noter": [EBITDA_NOT] if metod == "summa" else []}
    p["skuld"], _ = _balanspost(bal, TOTAL_SKULD, d_bal, "Total skuld inkl. leasing", valuta)
    p["kassa"], p["not_kassa"] = _balanspost(bal, KASSA, d_bal, "Kassa", valuta,
                                             reserv=KASSA_RESERV, antag_noll=True)
    p["leasing"], p["not_leasing"] = _balanspost(bal, LEASING, d_bal, "Leasingskuld", valuta,
                                                 antag_noll=True)
    p["minoritet"], p["not_minoritet"] = _balanspost(bal, MINORITET, d_bal, "Minoritetsintresse",
                                                     valuta, antag_noll=True)
    if e.index[-1] != d_bal:
        p["noter"].append(f"EBITDA avser {e.index[-1].date()} men balansposterna {d_bal.date()}.")
    if p["skuld"] is None:
        return p, (f'"{TOTAL_SKULD}" saknas för {d_bal.date()}. Det kan betyda att bolaget är '
                   "skuldfritt eller att data saknas; kontrollera årsredovisningen.")
    if e.iloc[-1] <= 0:
        return p, "EBITDA är noll eller negativ. Kvoten är då inte meningsfull."
    return p, ""


def b_nettoskuld(inc, bal, valuta, inkl_leasing):
    if inkl_leasing:
        b = Berakning("Nettoskuld/EBITDA (inkl. leasing)", "multipel",
                      "(Total skuld - Kassa) / EBITDA", "({0} - {1}) / {2}")
    else:
        b = Berakning("Nettoskuld/EBITDA (exkl. leasing)", "multipel",
                      "(Total skuld - Leasingskuld - Kassa) / EBITDA", "({0} - {3} - {1}) / {2}")
    p, fel = _skuldposter(inc, bal, valuta)
    if p is None:
        return b.saknas(fel)
    poster = [p["skuld"], p["kassa"], p["ebitda"]] + ([] if inkl_leasing else [p["leasing"]])
    b.indata = [i for i in poster if i is not None]
    b.noter += [n for n in [p["not_kassa"], "" if inkl_leasing else p["not_leasing"]] + p["noter"] if n]
    if fel:
        return b.saknas(fel)
    b.noter.append("Yahoos skulddata saknar t.ex. skulder för köpoptioner vid förvärv och "
                   "kan sakna pensionsskulder, så bolagets egen nettoskuld kan vara högre.")
    b.rakna()
    if b.beraknad and b.varde < 0:
        b.noter.append("Negativ nettoskuld betyder att bolaget har nettokassa.")
    return b


def b_ev_ebitda(inc, bal, info, valuta):
    b = Berakning("EV/EBITDA", "multipel",
                  "(Börsvärde + Total skuld - Kassa + Minoritet) / EBITDA",
                  "({0} + {1} - {2} + {3}) / {4}")
    mc, fel_mc = _borsvarde(info, valuta)
    p, fel = _skuldposter(inc, bal, valuta)
    if p is None:
        return b.saknas(fel)
    poster = mc[:1] + [p["skuld"], p["kassa"], p["minoritet"], p["ebitda"]] + mc[1:]
    b.indata = [i for i in poster if i is not None]
    b.noter += [n for n in [p["not_kassa"], p["not_minoritet"]] + p["noter"] if n]
    if fel_mc or fel:
        return b.saknas(fel_mc or fel)
    if len(mc) == 2:
        b.formel = "(Börsvärde / växelkurs + Total skuld - Kassa + Minoritet) / EBITDA"
        b.mall = "({0} / {5} + {1} - {2} + {3}) / {4}"
    b.noter.append("Minoriteten läggs till eftersom EBITDA omfattar hela dotterbolagen.")
    return b.rakna()


# =====================================================================
# 4. Hela analysen för ett bolag
# =====================================================================

@dataclass
class Analys:
    data: Data
    valuta: str                       # rapportvaluta
    berakningar: list
    varningar: list
    historik: pd.DataFrame

    @property
    def namn(self):
        i = self.data.info
        return i.get("longName") or i.get("shortName") or self.data.ticker

    @property
    def senaste_ar(self):
        s = rad(self.data.inc, OMSATTNING)
        return str(s.index[-1].date()) if len(s) else "saknas"

    def get(self, namn):
        return next(b for b in self.berakningar if b.namn == namn)


def _varningar(data, valuta):
    v = []
    info = data.info
    if info.get("quoteType") and info["quoteType"] != "EQUITY":
        v.append(f"Tickern är av typen {info['quoteType']}, inte en aktie. Nyckeltalen kan sakna mening.")
    if info.get("sector") == "Financial Services":
        v.append("Bolaget tillhör sektorn Financial Services. För banker och försäkringsbolag "
                 "är EBITDA, nettoskuld och EV-mått i regel inte meningsfulla; använd ROE och P/E.")
    handel = info.get("currency") or ""
    if handel and handel != handel.upper():
        v.append(f"Handelsvalutan anges som '{handel}' (t.ex. pence). Kontrollera att börsvärdet "
                 "är i rätt enhet innan du använder P/E och EV/EBITDA.")
    if handel and valuta and handel.upper() != valuta:
        kurs = info.get("_vaxelkurs")
        v.append(f"Aktien handlas i {handel.upper()} men bolaget rapporterar i {valuta}. "
                 + (f"Börsvärdet räknas om med dagens växelkurs ({fmt_tal(kurs, 4)})."
                    if kurs else "Växelkursen kunde inte hämtas."))
    if info.get("_borsvarde_kalla"):
        v.append("Börsvärdet saknades i info och har hämtats från fast_info.")

    # Rimlighetskontroll av börsvärdet: kurs x antal aktier i balansräkningen.
    kurs = info.get("currentPrice") or info.get("regularMarketPrice")
    aktier = senaste(rad(data.bal, ANTAL_AKTIER))
    mc = info.get("marketCap")
    if kurs and mc and not math.isnan(aktier) and aktier > 0:
        avvikelse = mc / (kurs * aktier) - 1
        if abs(avvikelse) > 0.10:
            v.append(f"Börsvärdet avviker {fmt_tal(avvikelse * 100, 0)} % från kurs x antal aktier "
                     "i balansräkningen. Det kan bero på flera aktieslag, återköp, nyemission "
                     "eller att kursen anges i en annan enhet. Kontrollera börsvärdet.")
    if rad(data.inc, OMSATTNING).empty:
        v.append(f'Yahoo saknar "{OMSATTNING}" för bolaget.')
    if data.kalla == "cache":
        v.append(f"Datan är sparad från {data.hamtad}. Kör med --uppdatera för färsk data.")
    return v


def _historik(inc, bal):
    """Nyckeltal per år, räknade med samma definitioner som ovan."""
    serier = {"Omsättning": rad(inc, OMSATTNING), "EBITDA": ebitda_serie(inc)[0],
              "Nettoresultat": rad(inc, NETTORESULTAT), "Eget kapital": rad(bal, EGET_KAPITAL)}
    h = pd.DataFrame({k: s for k, s in serier.items() if len(s)}, dtype=float)
    for k in serier:
        if k not in h:
            h[k] = NAN
    h = h[list(serier)] / 1e6
    h["Tillväxt"] = h["Omsättning"].pct_change(fill_method=None)
    h["EBITDA-marginal"] = h["EBITDA"] / h["Omsättning"]
    snitt_ek = (h["Eget kapital"] + h["Eget kapital"].shift(1)) / 2
    h["ROE"] = (h["Nettoresultat"] / snitt_ek).where(snitt_ek > 0)
    h.index = [str(d.date()) for d in h.index]
    h.index.name = "Räkenskapsår slut"
    return h


def berakna(data):
    """Räknar alla nyckeltal för redan hämtad data."""
    valuta = (data.info.get("financialCurrency") or data.info.get("currency") or "").upper()
    inc, bal, info = data.inc, data.bal, data.info
    berakningar = [
        b_tillvaxt(inc, valuta),
        b_cagr(inc, valuta),
        b_ebitda_marginal(inc, valuta),
        b_roe(inc, bal, valuta),
        b_pe(inc, info, valuta, data.hamtad),
        b_nettoskuld(inc, bal, valuta, inkl_leasing=True),
        b_nettoskuld(inc, bal, valuta, inkl_leasing=False),
        b_ev_ebitda(inc, bal, info, valuta),
    ]
    return Analys(data, valuta, berakningar, _varningar(data, valuta), _historik(inc, bal))


def analysera(ticker, uppdatera=False):
    return berakna(hamta_data(ticker, uppdatera))


# Kortnamn som jämförelsetabellen använder (samma kolumner som tidigare).
KOLUMNER = {
    "Omsättningstillväxt, senaste år": "Tillväxt senaste år",
    "Omsättning, CAGR": "CAGR",
    "EBITDA-marginal": "EBITDA-marginal",
    "ROE": "ROE",
    "P/E": "P/E",
    "Nettoskuld/EBITDA (inkl. leasing)": "Nettoskuld/EBITDA (inkl. leasing)",
    "Nettoskuld/EBITDA (exkl. leasing)": "Nettoskuld/EBITDA (exkl. leasing)",
    "EV/EBITDA": "EV/EBITDA",
}


def nyckeltal(ticker, uppdatera=False):
    """En rad per bolag för jämförelsetabellen i jamforelse.py."""
    a = analysera(ticker, uppdatera)
    rad_ = {"Ticker": a.data.ticker, "Senaste räkenskapsår": a.senaste_ar}
    for b in a.berakningar:
        rad_[KOLUMNER[b.namn]] = b.varde
    return rad_
