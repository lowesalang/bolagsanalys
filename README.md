# Bolagsanalys

Ett Pythonverktyg som hämtar finansiell data för valfritt börsbolag på Yahoo Finance, räknar nyckeltal och visar hur varje tal är uträknat: formel, exakt vilka fält och perioder i Yahoos data som används och uträkningen med siffror. Verktyget kan också jämföra flera bolag och skapa en Excelrapport med diagram och en regelbaserad sammanfattning.

## Analysera ett bolag

```
python analys.py LIFCO-B.ST        # ticker
python analys.py volvo             # bolagsnamn: visar träffar att välja bland
python analys.py                   # frågar efter bolag
python analys.py AAPL --uppdatera  # hämta ny data i stället för sparad
```

Utdrag ur utskriften för Lifco:

```
[3] EBITDA-marginal = 24,9 %
    Formel:     EBITDA / Omsättning
    Indata:     {0} EBITDA (EBIT + avskrivningar)    7 021,0 MSEK
                    Resultaträkning, 2025-12-31: "EBIT" 5 164,0 + "Reconciled Depreciation" 1 857,0
                {1} Omsättning                       28 251,0 MSEK
                    Resultaträkning, "Total Revenue", 2025-12-31
    Mall:       {0} / {1}
    Uträkning:  7 021,0 / 28 251,0 = 0,2485
```

Programmet sparar också `rapporter/<ticker>.xlsx`. Där är varje nyckeltal en Excelformel som pekar på fliken **Indata**, som i sin tur pekar på Yahoos rådata i flikarna **Resultaträkning** och **Balansräkning**. Ett tal kan alltså följas cell för cell från nyckeltal till källa.

## Så fungerar spårbarheten

Varje nyckeltal har en formelmall, till exempel `({0} - {1}) / {2}`, där `{0}`, `{1}` och `{2}` pekar på namngivna indata. Samma mall används till tre saker:

1. uträkningen i Python,
2. uträkningen med siffror i terminalen,
3. formeln i Excel.

Därför kan de tre inte visa olika resultat. Att Excel räknar fram samma värden som Python ur rådatan har kontrollerats genom att räkna om rapporten i LibreOffice.

## Nyckeltal och definitioner

| Nyckeltal | Definition | Yahoo-fält |
|---|---|---|
| Omsättningstillväxt | Omsättning år t / år t-1 - 1 | `Total Revenue` |
| CAGR | (sista år / första år)^(1/antal år) - 1 | `Total Revenue` |
| EBITDA-marginal | EBITDA / omsättning | `EBITDA` (se nedan), `Total Revenue` |
| ROE | Nettoresultat / genomsnittligt eget kapital | `Net Income`, `Stockholders Equity` |
| P/E | Börsvärde / nettoresultat | `marketCap`, `Net Income` |
| Nettoskuld/EBITDA inkl. leasing | (Total skuld - kassa) / EBITDA | `Total Debt`, `Cash And Cash Equivalents` |
| Nettoskuld/EBITDA exkl. leasing | (Total skuld - leasing - kassa) / EBITDA | även `Capital Lease Obligations` |
| EV/EBITDA | (Börsvärde + total skuld - kassa + minoritet) / EBITDA | även `Minority Interest` |

## Metodval

- **ROE:** Nettoresultat och eget kapital avser båda moderbolagets aktieägare, så täljare och nämnare har samma avgränsning.
- **EBITDA:** Yahoo levererar sedan december 2026 ingen EBITDA-rad för många bolag. Verktyget använder raden `EBITDA` om den finns och räknar annars EBIT + `Reconciled Depreciation`. För Lifco 2022–2025 gav det exakt samma belopp som Yahoos tidigare EBITDA-rad. Yahoos `Normalized EBITDA` används inte, eftersom den är justerad för engångsposter enligt Yahoos egen bedömning.
- **Nettoskuld** redovisas med och utan leasingskulder, eftersom EBITDA enligt IFRS 16 räknas före leasingkostnader.
- **EV** inkluderar minoritetsintressen, eftersom EBITDA omfattar hela dotterbolagen.
- **Valuta:** Om aktien handlas i en annan valuta än bolaget rapporterar i räknas börsvärdet om med dagens växelkurs, och växelkursen visas som en egen indatapost.
- **Måtten räknas bara när de är meningsfulla.** P/E räknas inte vid förlust, ROE inte vid negativt eget kapital och skuldmåtten inte vid negativ EBITDA. Verktyget skriver då ut orsaken i stället för ett missvisande tal. ROE över 50 % och P/E över 100 får en förklarande not.
- **Ingen gissning av skulder.** Saknas `Total Debt` räknas inga skuldmått, eftersom det kan betyda både skuldfritt och saknad data. Saknas leasing, kassa eller minoritet antas de vara 0, och det framgår av utskriften.
- **Ingen sammanvägd poäng** i jämförelsen. En låg multipel betyder att aktien är billig, inte att bolaget är bättre.

## Jämföra flera bolag

```
python jamforelse.py                                  # exemplet med serieförvärvare
python jamforelse.py VOLV-B.ST SCA-B.ST ESSITY-B.ST   # valfria bolag
python rapport.py                                     # Excelrapport med diagram
```

Exemplet jämför fem svenska serieförvärvare: Lifco, Indutrade, Addtech, Lagercrantz och Storskogen.

## Filer

| Fil | Innehåll |
|---|---|
| `analys.py` | Analys av ett bolag med spårbara uträkningar och Excelexport |
| `nyckeltal.py` | Datahämtning med cache och alla nyckeltalsdefinitioner |
| `test_nyckeltal.py` | Tester, bland annat förlustbolag, bank, annan valuta och saknade fält |
| `jamforelse.py` | Jämför flera bolag mot gruppens median, sparar `jamforelse.csv` |
| `sammanfattning.py` | Regelbaserad sammanfattning |
| `rapport.py` | Excelrapport för jämförelsen |
| `kontroll.py` | Avstämning mot årsredovisning |
| `hamta.py` | Utforskning av rådata från Yahoo |
| `bolagsanalys.xlsx` | Exempelrapport för jämförelsen |

## Kom igång

```
pip install -r requirements.txt
python test_nyckeltal.py
python analys.py LIFCO-B.ST
```

Hämtad data sparas i mappen `data/` och återanvänds, eftersom Yahoo begränsar antalet anrop.

## Avstämning mot årsredovisning (Lifco 2025, MSEK)

| Post | Verktyget | Lifco | Kommentar |
|---|---|---|---|
| Nettoomsättning | 28 251 | 28 251 | Stämmer |
| Eget kapital | 19 137 | 19 137 | Stämmer |
| EBITDA | 7 021 | 7 089 | Lifco definierar EBITDA före förvärvskostnader, vilket sannolikt förklarar skillnaden |
| Räntebärande nettoskuld | 7 770 | 7 801 | Skillnaden motsvarar pensionsskulden |
| Total nettoskuld | 9 086 | 12 048 | Yahoo saknar skulder för sälj- och köpoptioner vid förvärv (2 930) |

**Slutsats:** Yahoos data räcker för att screena bolag, men underskattar skuldsättningen i förvärvsdrivna bolag. Med Lifcos egen definition blir nettoskuld/EBITDA 1,7 i stället för 1,3.

## Begränsningar

- Endast cirka fyra års historik.
- Ingen uppdelning mellan organisk och förvärvad tillväxt, vilket är centralt för serieförvärvare.
- Ingen justering för jämförelsestörande poster.
- P/E bygger på dagens börsvärde och senaste helårsresultat, så vinsten kan vara upp till ett år gammal.
- EBITDA-, skuld- och EV-mått är inte meningsfulla för banker och försäkringsbolag. Verktyget varnar för bolag i sektorn Financial Services.
- Yahoos fältdefinitioner kan skilja sig mellan bolag och redovisningsstandarder (IFRS och US GAAP).
- För bolag med eget finansbolag, till exempel Volvo, ingår finansbolagets upplåning i Yahoos skuld, medan kundfordringarna som den finansierar inte dras av. Nettoskuld/EBITDA och EV/EBITDA blir då missvisande höga.

## Datakälla

Yahoo Finance via biblioteket yfinance. Det är ett inofficiellt API som kan ändras eller begränsas utan förvarning.
