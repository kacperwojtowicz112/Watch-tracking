"""
Przeglądarka zegarków: filtry i historia cen na danych z historia_cen.xlsx.

Na komputerze:  dwuklik w aplikacja.cmd (w folderze głównym projektu)
                albo: streamlit run aplikacja/app.py
Online:         Streamlit Community Cloud z repozytorium na GitHubie, plik aplikacji aplikacja/app.py.
                Biblioteki bierze z aplikacja/requirements.txt (obok tego pliku).

Aplikacja tylko czyta historia_cen.xlsx z folderu głównego, niczego w nim nie zmienia. Na komputerze nowe
dane po przebiegu porownaj_zegarki.py pojawiają się same, a online - po wysłaniu pliku na GitHuba.
"""

import html
import re
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl import load_workbook

FOLDER = Path(__file__).resolve().parent.parent     # folder główny projektu (aplikacja/ leży w nim)
PLIK = FOLDER / "historia_cen.xlsx"
LINK = re.compile(r'HYPERLINK\("([^"]+)"', re.I)
OPINIE = ["SUPER", "TAK", "RACZEJ TAK", "RACZEJ NIE", "NIE", "BRAK OFERTY"]

st.set_page_config(page_title="Zegarki – ceny i okazje", page_icon="⌚", layout="wide")


# --- wygląd (kolory i czcionki motywu są w .streamlit/config.toml) ---------------------------------

GRANAT, MOSIADZ, ZIELONY, CZERWONY, SZARY = "#1C2433", "#9A6B1F", "#1E7B34", "#B3261E", "#6B7280"
# te same kolory co opinie w Excelu (KOLORY w opinie.py)
KOLORY_OPINII = {"SUPER": "#00B050", "TAK": "#A9D08E", "RACZEJ TAK": "#E2EFDA", "RACZEJ NIE": "#FFE699",
                 "NIE": "#F8CBAD", "BRAK OFERTY": "#E5E7EB"}
ZNACZEK_OPINII = {"SUPER": "green", "TAK": "green", "RACZEJ TAK": "blue", "RACZEJ NIE": "orange", "NIE": "red"}

st.html("""<style>
.hero {background: linear-gradient(135deg, #1C2433 0%, #2C3A55 100%); border-radius: 1rem;
       padding: 1.5rem 2rem 1.4rem; margin-bottom: .4rem;}
.hero .kicker {color: #D4A853; letter-spacing: .18em; font-size: .72rem; font-weight: 600; text-transform: uppercase;}
.hero .tytul {font-family: Fraunces, serif; color: #F4EFE6; font-size: 2.3rem; font-weight: 600; line-height: 1.15;
              margin: .25rem 0 .45rem;}
.hero .opis {color: #C9CFDB; font-size: .95rem;}
.hero .opis b {color: #F4EFE6; font-weight: 600;}
.karta .marka {color: #9A6B1F; letter-spacing: .12em; font-size: .7rem; font-weight: 700; text-transform: uppercase;}
.karta .model {font-family: Fraunces, serif; font-size: 1.12rem; font-weight: 600; line-height: 1.25; min-height: 2.8rem;
               margin: .15rem 0 .35rem; color: #1C2433;}
.karta .cena {font-size: 1.55rem; font-weight: 700; color: #1C2433;}
.karta .roznica {display: inline-block; margin-left: .45rem; padding: .05rem .45rem; border-radius: .4rem;
                 background: #E3F1E6; color: #1E7B34; font-size: .85rem; font-weight: 700; vertical-align: middle;}
.karta .meta {color: #6B7280; font-size: .82rem; margin-top: .2rem;}
.model-naglowek .marka {color: #9A6B1F; letter-spacing: .14em; font-size: .75rem; font-weight: 700; text-transform: uppercase;}
.model-naglowek .nazwa {font-family: Fraunces, serif; font-size: 1.9rem; font-weight: 600; color: #1C2433; line-height: 1.2;}
.stopka {color: #6B7280; font-size: .8rem; text-align: center; margin-top: 2rem;}
</style>""")


def zl(wartosc):
    """1234.5 -> '1 235 zł'; brak -> '–'."""
    return f"{wartosc:,.0f} zł".replace(",", "\u00a0") if pd.notna(wartosc) else "–"


def kolor_procentu(wartosc):
    """Zielony tekst dla obniżki (minus), czerwony dla podwyżki."""
    if pd.isna(wartosc) or abs(wartosc) < 0.5:
        return ""
    return f"color: {ZIELONY if wartosc < 0 else CZERWONY}; font-weight: 600"


def pokoloruj(tabela, procenty_minus=(), procenty_plus=(), slowa=None):
    """Kolory w tabeli: opinia jak w Excelu; procenty_minus - minus jest dobry (taniej), procenty_plus - plus jest
    dobry (np. obniżka w %); slowa - {kolumna: {wartość: kolor tekstu}}. Formaty liczb zostają z column_config,
    ale tylko w kolumnach, które mają w nim format - inaczej Streamlit pokazuje tekst ze Stylera."""
    styl = tabela.style.format(na_rep="")
    if "Opinia" in tabela.columns:
        styl = styl.map(lambda v: f"background-color: {KOLORY_OPINII[v]}; color: {GRANAT}; font-weight: 600"
                        if v in KOLORY_OPINII else "", subset=["Opinia"])
    for kolumna in procenty_minus:
        if kolumna in tabela.columns:
            styl = styl.map(kolor_procentu, subset=[kolumna])
    for kolumna in procenty_plus:
        if kolumna in tabela.columns:
            styl = styl.map(lambda v: kolor_procentu(-v) if pd.notna(v) else "", subset=[kolumna])
    for kolumna, kolory in (slowa or {}).items():
        if kolumna in tabela.columns:
            styl = styl.map(lambda v, k=kolory: f"color: {k[v]}; font-weight: 600" if v in k else "", subset=[kolumna])
    return styl


# --- dane ------------------------------------------------------------------

def adres(wartosc):
    """Adres z formuły =HYPERLINK("...") albo zwykłego tekstu."""
    if isinstance(wartosc, str):
        trafienie = LINK.search(wartosc)
        if trafienie:
            return trafienie[1]
        if wartosc.startswith("http"):
            return wartosc
    return None


def jest(wartosc):
    """Niepusta wartość (None i NaN z pandas to brak)."""
    return wartosc is not None and not (isinstance(wartosc, float) and pd.isna(wartosc)) and bool(str(wartosc).strip())


def tekst_wierszy(tabela, kolumny):
    """Kolumny złączone w jeden tekst na wiersz, małymi literami (puste komórki pomijane)."""
    return tabela[kolumny].apply(lambda w: " ".join(str(v) for v in w if jest(v)).lower(), axis=1)


def liczba(wartosc):
    """Pierwsza liczba z tekstu, np. '40/42' -> 40.0; liczby bez zmian."""
    if isinstance(wartosc, (int, float)):
        return float(wartosc)
    trafienie = re.search(r"\d+(?:[.,]\d+)?", str(wartosc or ""))
    return float(trafienie[0].replace(",", ".")) if trafienie else None


def rodzaj_mechanizmu(opis):
    opis = str(opis or "").lower()
    if "automat" in opis or "automatic" in opis:
        return "Automat"
    if "ręczn" in opis or "naciąg" in opis or "manual" in opis or "handaufzug" in opis:
        return "Naciąg ręczny"
    if "solar" in opis or "eco-drive" in opis or "słone" in opis:
        return "Kwarc solarny"
    if "kwarc" in opis or "quartz" in opis:
        return "Kwarc"
    return "Inny / nie podano"


def arkusz(skoroszyt, nazwa):
    wiersze = list(skoroszyt[nazwa].iter_rows(values_only=True))
    if not wiersze:
        return pd.DataFrame()
    naglowek = wiersze[0]
    kolumny = [i for i, n in enumerate(naglowek) if n]
    dane = [[w[i] if i < len(w) else None for i in kolumny] for w in wiersze[1:] if w and any(v is not None for v in w)]
    return pd.DataFrame(dane, columns=[naglowek[i] for i in kolumny])


@st.cache_data(show_spinner="Wczytuję historia_cen.xlsx…")
def wczytaj(chwila_zmiany):
    skoroszyt = load_workbook(PLIK, read_only=True)
    try:
        zegarki = arkusz(skoroszyt, "Zegarki")
        warianty = arkusz(skoroszyt, "Warianty")
        sklepy = arkusz(skoroszyt, "Sklepy")
        historie = [arkusz(skoroszyt, n) for n in skoroszyt.sheetnames if n == "Historia" or n.startswith("Historia ")]
    finally:
        skoroszyt.close()
    historia = pd.concat(historie, ignore_index=True) if historie else pd.DataFrame()

    z = zegarki
    z["Rodzina"] = (z["Marka"].astype(str) + " " + z["Model"].astype(str)).str.strip()
    z["Link"] = z["Link"].map(adres)
    z["Średnica"] = z["Średnica (mm)"].map(liczba)
    z["Rodzaj mechanizmu"] = z["Mechanizm"].map(rodzaj_mechanizmu)
    opinia = z["Opinia: czy wart tej ceny"].fillna("").astype(str)
    z["Opinia"] = opinia.str.split(":").str[0].str.strip().replace("", "brak")
    z["Uzasadnienie opinii"] = opinia.str.partition(":")[2].str.strip()
    for kolumna in ("Cena regularna", "Najniższa cena teraz", "Najniższa cena w historii", "Średnia cena w historii",
                    "Ocena (1–5)"):
        z[kolumna] = pd.to_numeric(z[kolumna], errors="coerce")
    z["Wobec regularnej"] = (z["Najniższa cena teraz"] / z["Cena regularna"] - 1) * 100     # minus: taniej
    z["Śledzony"] = z["Śledzony"].fillna("").astype(str).str.lower().eq("tak")

    jako_tekst = lambda v: str(v) if jest(v) else None     # numery bywają liczbami (np. Junghans 27437100)
    for kolumna in ("Model", "Wariant (numer)"):
        z[kolumna] = z[kolumna].map(jako_tekst)

    w = warianty
    w["Link"] = w["Link"].map(adres)
    for kolumna in ("Model", "Inne numery"):
        w[kolumna] = w[kolumna].map(jako_tekst)
    for kolumna in ("Cena regularna", "Najniższa cena teraz", "Rabat", "Najniższa cena w historii", "Liczba sklepów"):
        w[kolumna] = pd.to_numeric(w[kolumna], errors="coerce")
    w["Rabat"] = w["Rabat"] * 100

    if not historia.empty:
        historia["Cena"] = pd.to_numeric(historia["Cena"], errors="coerce")
        for kolumna in ("Od", "Do"):
            historia[kolumna] = pd.to_datetime(historia[kolumna], errors="coerce")
        historia["Link"] = historia["Link"].map(lambda v: adres(v) or v)
        historia["Model"] = historia["Model"].map(jako_tekst)
    return z, w, sklepy, historia


KUPNA = {"dostępny", "nie podano"}      # oferty, które da się kupić (BRAK i "link nieaktualny" się nie liczą)
WALUTA = re.compile(r"cena ([\d\s.,]+?) ([A-Z]{3})\b")


def kwota_w_walucie(uwagi):
    """('1050.00', 'EUR') z uwag typu 'cena 1 050.00 EUR  kurs ...'; None dla cen w złotych."""
    trafienie = WALUTA.search(str(uwagi or ""))
    return (re.sub(r"\s", "", trafienie[1]), trafienie[2]) if trafienie else None


def zmiana_ceny(teraz, wtedy, uwagi_teraz, uwagi_wtedy, jest_przed, nowa, znowu, zniknela):
    """Rodzaj zmiany między dwoma stanami (ceny kupna: liczba albo NaN, gdy nie da się kupić)."""
    if pd.notna(teraz) and pd.notna(wtedy):
        if teraz == wtedy:
            return None
        waluta = kwota_w_walucie(uwagi_teraz)
        if waluta and waluta == kwota_w_walucie(uwagi_wtedy):
            return "tylko kurs waluty"
        return "taniej" if teraz < wtedy else "drożej"
    if pd.notna(teraz):
        return znowu if jest_przed else nowa
    if pd.notna(wtedy):
        return zniknela
    return None


@st.cache_data(show_spinner=False)
def zmiany_od_wczoraj(chwila_zmiany, _historia, _warianty):
    """Stan z ostatniego dnia sprawdzeń porównany ze stanem sprzed tego dnia.

    Wiersz historii to okres stałej ceny oferty (wariant, sklep, link) od Od do Do. Stan "przed" oferty to jej ostatni
    okres zaczęty przed północą dnia ostatniego sprawdzenia, stan "teraz" - jej ostatni okres w ogóle. Oferta, której dziś
    nie sprawdzono (np. sklep zablokował skrypt), ma oba stany te same, więc nie pokazuje fałszywej zmiany.
    Błędy pobierania pomijamy: nie mówią nic o cenie. Tabele bez podkreślnika w nazwie nie są haszowane:
    pamięć podręczną odświeża chwila_zmiany (czas zapisu pliku).
    """
    historia, warianty = _historia, _warianty
    if historia.empty:
        return None
    h = historia[historia["Od"].notna() & historia["Model"].notna() & historia["Sklep"].notna()
                 & ~historia["Dostępność"].astype(str).str.lower().eq("błąd")].copy()
    if h.empty:
        return None
    h["Do"] = h["Do"].fillna(h["Od"])
    ostatnie = h["Do"].max()
    dzien = ostatnie.normalize()
    h["kupna"] = h["Cena"].where(h["Dostępność"].astype(str).str.lower().isin(KUPNA))
    h["Rodzina"] = h["Model"].map(dict(zip(warianty["Model"].astype(str), warianty["Rodzina"])))
    h = h.sort_values(["Od", "Do"], kind="stable")
    klucz = ["Model", "Sklep", "Link"]     # jeden wariant bywa w sklepie pod kilkoma linkami (np. pasek i bransoleta)
    teraz = h.groupby(klucz, dropna=False).tail(1)
    przed = h[h["Od"] < dzien].groupby(klucz, dropna=False).tail(1)

    # oferty: pary, których stan zaczął się w dniu ostatniego sprawdzenia
    o = teraz[teraz["Od"] >= dzien].merge(
        przed[klucz + ["Od", "kupna", "Uwagi"]], on=klucz, how="left", suffixes=("", " przed"))
    o["Zmiana"] = [zmiana_ceny(a, b, ua, ub, pd.notna(od), "nowa oferta", "znowu dostępna", "niedostępna")
                   for a, b, ua, ub, od in zip(o["kupna"], o["kupna przed"], o["Uwagi"], o["Uwagi przed"], o["Od przed"])]
    o = o[o["Zmiana"].notna()].rename(columns={"kupna przed": "Było", "kupna": "Jest"})
    o["Różnica"] = o["Jest"] - o["Było"]
    o["Różnica %"] = o["Różnica"] / o["Było"] * 100

    # modele: najniższa cena kupna w rodzinie przed i teraz
    def najtansze(stan):
        stan = stan[stan["kupna"].notna() & stan["Rodzina"].notna()]
        return stan.loc[stan.groupby("Rodzina")["kupna"].idxmin(), ["Rodzina", "Model", "Sklep", "kupna", "Uwagi", "Link"]]

    m = najtansze(teraz).merge(najtansze(przed), on="Rodzina", how="outer", suffixes=("", " przed"))
    ta_sama = m["Sklep"] == m["Sklep przed"]    # ten sam sklep i ta sama kwota w walucie = zmienił się tylko kurs
    m["Zmiana"] = [zmiana_ceny(a, b, ua if ts else None, ub if ts else None, False,
                               "pojawił się w sprzedaży", "pojawił się w sprzedaży", "zniknął ze sprzedaży")
                   for a, b, ua, ub, ts in zip(m["kupna"], m["kupna przed"], m["Uwagi"], m["Uwagi przed"], ta_sama)]
    m = m[m["Zmiana"].notna()].rename(columns={"kupna przed": "Było", "kupna": "Jest"})
    m["Różnica"] = m["Jest"] - m["Było"]
    m["Różnica %"] = m["Różnica"] / m["Było"] * 100
    return {"ostatnie": ostatnie, "poprzednie": h.loc[h["Do"] < dzien, "Do"].max(), "modele": m, "oferty": o}


@st.cache_data(show_spinner=False)
def wczesniejsze_ceny(chwila_zmiany, _historia, _warianty):
    """Najniższa cena kupna przed dniem ostatniego sprawdzenia - dla modelu (klucz Rodzina) i wariantu (klucz Model):
    tabela z kolumną "Wcześniej najniżej". Pod kluczem Link: najwyższa cena kupna, jaką miała każda oferta
    (dzięki temu "bywał droższy" nie bierze się z tego, że w pierwszych dniach sprawdzano mniej sklepów)."""
    if _historia.empty:
        return None
    h = _historia[_historia["Od"].notna() & _historia["Cena"].notna() & _historia["Model"].notna()
                  & _historia["Dostępność"].astype(str).str.lower().isin(KUPNA)].copy()
    if h.empty:
        return None
    h["Do"] = h["Do"].fillna(h["Od"])
    dzis = h["Do"].max().normalize()
    h["Rodzina"] = h["Model"].map(dict(zip(_warianty["Model"].astype(str), _warianty["Rodzina"])))
    najdrozej = h.loc[h.groupby("Link")["Cena"].idxmax()].set_index("Link")
    wynik = {"Link": pd.DataFrame({"Ta oferta wcześniej": najdrozej["Cena"], "Kiedy droższa": najdrozej["Od"].dt.normalize()})}
    przed = h[h["Od"] < dzis]           # okresy zaczęte przed tym dniem: te ceny były już wcześniej
    for klucz in ("Rodzina", "Model"):
        wynik[klucz] = przed.dropna(subset=[klucz]).groupby(klucz)["Cena"].min().rename("Wcześniej najniżej").to_frame()
    return wynik


DNI_SREDNIEJ = 30


@st.cache_data(show_spinner=False)
def srednia_na_co_dzien(chwila_zmiany, _historia, _warianty, dni=DNI_SREDNIEJ):
    """Za ile model dało się kupić na co dzień: średnia z najniższych cen kupna z każdego dnia ostatnich `dni` dni.
    Okres Od-Do liczy się do każdego dnia, który obejmuje; dni bez żadnej oferty do kupienia się pomija.
    Kolumna "Średnia cena w historii" z Excela tego nie mówi: uśrednia wszystkie warianty i sklepy, także drogie."""
    h = _historia
    if h.empty:
        return None
    h = h[h["Od"].notna() & h["Cena"].notna() & h["Model"].notna()
          & h["Dostępność"].astype(str).str.lower().isin(KUPNA)].copy()
    if h.empty:
        return None
    h["Do"] = h["Do"].fillna(h["Od"])
    ostatni = h["Do"].max().normalize()
    od = ostatni - pd.Timedelta(days=dni - 1)
    h = h[h["Do"] >= od]
    h["Rodzina"] = h["Model"].map(dict(zip(_warianty["Model"].astype(str), _warianty["Rodzina"])))
    h = h.dropna(subset=["Rodzina"])
    h["dzien"] = [pd.date_range(max(p.normalize(), od), k.normalize()) for p, k in zip(h["Od"], h["Do"])]
    dzienne = h.explode("dzien").groupby(["Rodzina", "dzien"])["Cena"].min().groupby(level=0)
    return pd.DataFrame({"Średnia na co dzień": dzienne.mean(), "Dni średniej": dzienne.size()})


def wybor(etykieta, wartosci, klucz):
    opcje = sorted({str(v) for v in wartosci if v is not None and str(v).strip() and str(v) != "nan"})
    return st.multiselect(etykieta, opcje, key=klucz, placeholder="wszystkie")


def zakres(etykieta, seria, klucz, krok=1.0, format_="%d"):
    seria = seria.dropna()
    if seria.empty:
        return None
    dol, gora = float(seria.min()), float(seria.max())
    if dol == gora:
        return dol, gora
    return st.slider(etykieta, dol, gora, (dol, gora), step=krok, format=format_, key=klucz)


def w_zakresie(seria, przedzial, puste_tez=False):
    if przedzial is None:
        return pd.Series(True, index=seria.index)
    wynik = seria.between(*przedzial)
    return wynik | seria.isna() if puste_tez else wynik


if not PLIK.exists():
    st.error(f"Nie ma pliku {PLIK.name} w folderze głównym projektu.")
    st.stop()

zegarki, warianty, sklepy, historia = wczytaj(PLIK.stat().st_mtime)
zwykle = srednia_na_co_dzien(PLIK.stat().st_mtime, historia, warianty)
if zwykle is None:
    zwykle = pd.DataFrame(columns=["Średnia na co dzień", "Dni średniej"], dtype=float)
zegarki = zegarki.join(zwykle, on="Rodzina")
zegarki["Wobec zwykłej"] = (zegarki["Najniższa cena teraz"] / zegarki["Średnia na co dzień"] - 1) * 100   # minus: taniej
# całe procenty (+ 0.0 zamienia -0 na 0), żeby drobne różnice nie wyglądały jak "-0%"
for _kolumna in ("Wobec zwykłej", "Wobec regularnej"):
    zegarki[_kolumna] = pd.to_numeric(zegarki[_kolumna], errors="coerce").round(0) + 0.0


# --- panel boczny: filtry zegarków ---------------------------------------------------

with st.sidebar:
    st.markdown("## :material/tune: Filtry")
    szukaj = st.text_input("Szukaj", placeholder="marka, model, numer, uwagi…", icon=":material/search:")
    with st.expander("Zegarek", icon=":material/watch:", expanded=True):
        marki = wybor("Marka", zegarki["Marka"], "marka")
        style = wybor("Styl", zegarki["Styl"], "styl")
        mechanizmy = wybor("Mechanizm", zegarki["Rodzaj mechanizmu"], "mechanizm")
        srednica = zakres("Średnica (mm)", zegarki["Średnica"], "srednica", 0.5, "%.1f")
    with st.expander("Cena", icon=":material/payments:", expanded=True):
        cena = zakres("Najniższa cena teraz (zł)", zegarki["Najniższa cena teraz"], "cena", 50.0)
        bez_oferty = st.checkbox("Pokaż też modele bez oferty", value=False)
        regularna = zakres("Cena regularna (zł)", zegarki["Cena regularna"], "regularna", 50.0)
        rabat = st.slider("Wobec ceny regularnej najwyżej (%)", -80, 50, 50, step=5,
                          help="Np. -20: tylko modele co najmniej 20% tańsze niż cena regularna")
        sklepy_wybor = wybor("Najtańszy sklep", zegarki["Sklep"], "sklep")
    with st.expander("Ocena i opinia", icon=":material/star:"):
        opinie = st.multiselect("Opinia skryptu", [o for o in OPINIE if o in set(zegarki["Opinia"])]
                                + sorted(set(zegarki["Opinia"]) - set(OPINIE)), placeholder="wszystkie")
        werdykty = wybor("Werdykt w cenie regularnej", zegarki["Werdykt w cenie regularnej"], "werdykt")
        ocena = st.slider("Ocena co najmniej", 1, 5, 1)
    tylko_dostepne = st.toggle("Tylko dostępne teraz")
    tylko_sledzone = st.toggle("Tylko śledzone")
    st.space("small")
    if st.button("Wczytaj plik od nowa", icon=":material/refresh:", width="stretch"):
        st.cache_data.clear()
        st.rerun()

maska = pd.Series(True, index=zegarki.index)
if szukaj:
    tekst = tekst_wierszy(zegarki, ["Rodzina", "Wariant (numer)", "Dlaczego warto / uwagi", "Styl", "Mechanizm"])
    for slowo in szukaj.lower().split():
        maska &= tekst.str.contains(slowo, regex=False)
for kolumna, wybrane in (("Marka", marki), ("Styl", style), ("Rodzaj mechanizmu", mechanizmy), ("Opinia", opinie),
                         ("Werdykt w cenie regularnej", werdykty), ("Sklep", sklepy_wybor)):
    if wybrane:
        maska &= zegarki[kolumna].astype(str).isin(wybrane)
maska &= w_zakresie(zegarki["Najniższa cena teraz"], cena, puste_tez=bez_oferty)
if not bez_oferty:
    maska &= zegarki["Najniższa cena teraz"].notna()
maska &= w_zakresie(zegarki["Cena regularna"], regularna, puste_tez=True)
maska &= w_zakresie(zegarki["Średnica"], srednica, puste_tez=True)
if ocena > 1:       # modele bez oceny (dawni kandydaci) znikają dopiero przy ostrzejszym filtrze
    maska &= zegarki["Ocena (1–5)"] >= ocena
if rabat < 50:
    maska &= zegarki["Wobec regularnej"] <= rabat
if tylko_dostepne:
    maska &= zegarki["Dostępność"].astype(str).str.lower().eq("dostępny")
if tylko_sledzone:
    maska &= zegarki["Śledzony"]
wynik = zegarki[maska]


# --- nagłówek ------------------------------------------------------------------

ostatnie = max([d for d in (pd.to_datetime(zegarki["Ostatnie sprawdzenie"], errors="coerce").max(),
                            historia["Do"].max() if "Do" in historia else pd.NaT) if pd.notna(d)], default=pd.NaT)
liczba_sklepow = int(sklepy["Sprawdzać"].astype(str).str.lower().eq("tak").sum()) if "Sprawdzać" in sklepy else 0
st.html(f"""<div class="hero">
  <div class="kicker">Porównywarka cen zegarków</div>
  <div class="tytul">Zegarki – ceny i okazje</div>
  <div class="opis">{len(zegarki)} modeli{f" · {liczba_sklepow} sklepów" if liczba_sklepow else ""}
  {f" · ostatnie sprawdzenie <b>{ostatnie:%d.%m.%Y, %H:%M}</b>" if pd.notna(ostatnie) else ""}
  · przed zakupem sprawdź cenę na stronie sklepu</div>
</div>""")

z_cena = wynik["Najniższa cena teraz"].dropna()
OKAZJA = -3.0       # %: tyle co najmniej taniej niż zwykle, żeby model trafił do okazji
taniej_niz_zwykle = wynik[(wynik["Wobec zwykłej"] <= OKAZJA) & (wynik["Dni średniej"] >= 3)]
with st.container(horizontal=True):
    st.metric("Modele po filtrach", f"{len(wynik)} z {len(zegarki)}", border=True, icon=":material/filter_alt:")
    st.metric("Z ofertą teraz", len(z_cena), border=True, icon=":material/storefront:")
    st.metric("Najtańszy", zl(z_cena.min()) if len(z_cena) else "–", border=True, icon=":material/sell:")
    st.metric("Taniej niż zwykle", len(taniej_niz_zwykle), border=True, icon=":material/trending_down:",
              help=f"Modele o co najmniej {-OKAZJA:.0f}% tańsze niż średnia na co dzień")
    st.metric("SUPER / TAK", f"{(wynik['Opinia'] == 'SUPER').sum()} / {(wynik['Opinia'] == 'TAK').sum()}",
              border=True, icon=":material/thumb_up:")


def karta_okazji(model):
    """Karta modelu z ceną dużo niższą niż zwykle."""
    with st.container(border=True):
        st.html(f"""<div class="karta">
          <div class="marka">{html.escape(str(model['Marka']))}</div>
          <div class="model">{html.escape(str(model['Model']))}</div>
          <div><span class="cena">{zl(model['Najniższa cena teraz'])}</span>
               <span class="roznica">{model['Wobec zwykłej']:+.0f}%</span></div>
          <div class="meta">zwykle ok. {zl(model['Średnia na co dzień'])}<br>{html.escape(str(model['Sklep']))}</div>
        </div>""")
        if jest(model["Link"]):
            st.link_button("Zobacz ofertę", model["Link"], icon=":material/open_in_new:", width="stretch")


okazje = taniej_niz_zwykle.sort_values("Wobec zwykłej").head(4)
if len(okazje):
    st.markdown("#### :material/local_fire_department: Okazje dnia")
    st.caption(f"Najmocniej przecenione wobec średniej na co dzień (po filtrach). Wszystkie w zakładce Zegarki "
               "po sortowaniu „Wobec zwykłej”.")
    for kolumna, (_, model) in zip(st.columns(4), okazje.iterrows()):
        with kolumna:
            karta_okazji(model)

st.space("small")
zakladka_z, zakladka_zm, zakladka_n, zakladka_m, zakladka_w, zakladka_s = st.tabs(
    [":material/watch: Zegarki", ":material/compare_arrows: Zmiany od wczoraj",
     ":material/military_tech: Najniżej w historii", ":material/info: Szczegóły modelu",
     ":material/list: Wszystkie warianty", ":material/store: Sklepy"])


# --- zakładka: zegarki ------------------------------------------------------------

FORMAT_ZL = st.column_config.NumberColumn(format="%.0f zł")

with zakladka_z:
    s1, s2 = st.columns([1, 3], vertical_alignment="bottom")
    sortowanie = s1.selectbox("Sortuj według", ["Najniższa cena teraz", "Wobec zwykłej", "Wobec regularnej",
                                                "Średnia na co dzień", "Ocena (1–5)", "Cena regularna", "Marka",
                                                "Średnica"], key="sort")
    rosnaco = sortowanie in ("Najniższa cena teraz", "Wobec zwykłej", "Wobec regularnej", "Średnia na co dzień",
                             "Cena regularna", "Marka", "Średnica")
    dni_historii = int(zwykle["Dni średniej"].max()) if len(zwykle) else 0
    s2.caption(f"„Średnia na co dzień”: średnia z najniższych cen, za które model dało się kupić w kolejnych dniach "
               f"(ostatnie {DNI_SREDNIEJ} dni; teraz najwyżej z {dni_historii} dni). „Wobec zwykłej”: dzisiejsza cena "
               f"w porównaniu z tą średnią; :green[minus] - dziś taniej niż zwykle, :red[plus] - drożej.")
    kolumny = ["Marka", "Model", "Najniższa cena teraz", "Średnia na co dzień", "Wobec zwykłej", "Cena regularna",
               "Wobec regularnej", "Opinia", "Sklep", "Dostępność", "Link", "Wariant (numer)", "Ocena (1–5)",
               "Styl", "Mechanizm", "Średnica", "Najniższa cena w historii", "Dni średniej", "Wariantów", "Śledzony",
               "Ostatnie sprawdzenie", "Uzasadnienie opinii", "Dlaczego warto / uwagi"]
    st.dataframe(
        pokoloruj(wynik.sort_values(sortowanie, ascending=rosnaco, na_position="last")[kolumny],
                  procenty_minus=["Wobec zwykłej", "Wobec regularnej"]),
        hide_index=True, width="stretch", height=620,
        column_config={
            "Marka": st.column_config.TextColumn(pinned=True),
            "Model": st.column_config.TextColumn(pinned=True),
            "Najniższa cena teraz": FORMAT_ZL, "Cena regularna": FORMAT_ZL, "Najniższa cena w historii": FORMAT_ZL,
            "Średnia na co dzień": st.column_config.NumberColumn(
                format="%.0f zł", help="Średnia z najniższych cen kupna z każdego dnia (ostatnie 30 dni)"),
            "Wobec zwykłej": st.column_config.NumberColumn(
                format="%+.0f%%", help="Dzisiejsza cena wobec średniej na co dzień; minus: taniej niż zwykle, "
                                       "plus: drożej"),
            "Dni średniej": st.column_config.NumberColumn(format="%d", help="Z ilu dni jest średnia na co dzień"),
            "Wariantów": st.column_config.NumberColumn(format="%d"),
            "Wobec regularnej": st.column_config.NumberColumn(
                format="%+.0f%%", help="Dzisiejsza cena wobec ceny regularnej; minus: taniej, plus: drożej"),
            "Link": st.column_config.LinkColumn("Link", display_text="otwórz"),
            "Ocena (1–5)": st.column_config.NumberColumn("Ocena", format="%d ★"),
            "Średnica": st.column_config.NumberColumn("Średnica", format="%.1f mm"),
            "Ostatnie sprawdzenie": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
            "Śledzony": st.column_config.CheckboxColumn(),
        })
    st.download_button("Pobierz wynik jako CSV", wynik[kolumny].to_csv(index=False, sep=";").encode("utf-8-sig"),
                       "zegarki_filtr.csv", "text/csv", icon=":material/download:")


# --- zakładka: zmiany od wczoraj ----------------------------------------------------------

FORMAT_ROZNICA = st.column_config.NumberColumn("Różnica", format="%+.0f zł")
FORMAT_ROZNICA_PROC = st.column_config.NumberColumn("Różnica %", format="%+.1f%%")
KOLEJNOSC_ZMIAN = {"taniej": 0, "pojawił się w sprzedaży": 1, "nowa oferta": 1, "znowu dostępna": 1, "drożej": 2,
                   "zniknął ze sprzedaży": 3, "niedostępna": 3, "tylko kurs waluty": 4}
KOLORY_ZMIAN = {"taniej": ZIELONY, "pojawił się w sprzedaży": "#1F4E79", "nowa oferta": "#1F4E79",
                "znowu dostępna": "#1F4E79", "drożej": CZERWONY, "zniknął ze sprzedaży": SZARY, "niedostępna": SZARY,
                "tylko kurs waluty": SZARY}

with zakladka_zm:
    zmiany = zmiany_od_wczoraj(PLIK.stat().st_mtime, historia, warianty)
    if zmiany is None:
        st.info("Brak historii cen do porównania.")
    else:
        st.caption(f"Ostatnie sprawdzenie: {zmiany['ostatnie']:%d.%m.%Y %H:%M}. Porównanie ze stanem sprzed tego dnia"
                   + (f" (poprzednie sprawdzenie: {zmiany['poprzednie']:%d.%m.%Y %H:%M})" if pd.notna(zmiany["poprzednie"]) else "")
                   + ". Sklepy, których dziś nie udało się sprawdzić, liczą się z ostatnią znaną ceną, więc nie dają "
                     "fałszywych zmian.")
        u1, u2 = st.columns(2)
        wg_filtrow = u1.checkbox("Tylko modele z filtrów po lewej", key="zm_filtry")
        z_kursem = u2.checkbox("Pokaż zmiany wynikające tylko z kursu walut", key="zm_kurs",
                               help="Ceny ze sklepów zagranicznych przeliczamy po dziennym kursie NBP, więc "
                                    "zmieniają się o grosze, choć sklep ceny nie ruszył.")

        def przytnij(tabela):
            if wg_filtrow:
                tabela = tabela[tabela["Rodzina"].isin(set(wynik["Rodzina"]))]
            if not z_kursem:
                tabela = tabela[tabela["Zmiana"] != "tylko kurs waluty"]
            return tabela.assign(_k=tabela["Zmiana"].map(KOLEJNOSC_ZMIAN)).sort_values(
                ["_k", "Różnica %", "Rodzina"], na_position="last").drop(columns="_k")

        modele_zm, oferty_zm = przytnij(zmiany["modele"]), przytnij(zmiany["oferty"])
        policz = modele_zm["Zmiana"].value_counts()
        with st.container(horizontal=True):
            st.metric("Modele taniej", int(policz.get("taniej", 0)), border=True, icon=":material/arrow_downward:")
            st.metric("Modele drożej", int(policz.get("drożej", 0)), border=True, icon=":material/arrow_upward:")
            st.metric("Pojawiły się w sprzedaży", int(policz.get("pojawił się w sprzedaży", 0)), border=True,
                      icon=":material/add_circle:")
            st.metric("Zniknęły ze sprzedaży", int(policz.get("zniknął ze sprzedaży", 0)), border=True,
                      icon=":material/remove_circle:")

        st.subheader("Modele: zmiana najniższej ceny")
        if modele_zm.empty:
            st.info("Najniższe ceny modeli się nie zmieniły.")
        else:
            st.dataframe(
                pokoloruj(modele_zm[["Zmiana", "Rodzina", "Było", "Jest", "Różnica", "Różnica %", "Sklep", "Link",
                                     "Model", "Sklep przed"]],
                          procenty_minus=["Różnica", "Różnica %"], slowa={"Zmiana": KOLORY_ZMIAN}),
                hide_index=True, width="stretch",
                column_config={"Rodzina": "Model", "Było": FORMAT_ZL, "Jest": FORMAT_ZL, "Różnica": FORMAT_ROZNICA,
                               "Różnica %": FORMAT_ROZNICA_PROC, "Sklep": "Najtańszy sklep teraz",
                               "Link": st.column_config.LinkColumn(display_text="otwórz"),
                               "Model": "Najtańszy wariant", "Sklep przed": "Najtańszy sklep wcześniej"})

        st.subheader("Wszystkie zmiany ofert (wariant w sklepie)")
        if oferty_zm.empty:
            st.info("Żadna oferta się nie zmieniła.")
        else:
            rodzaje = st.multiselect("Rodzaj zmiany", sorted(oferty_zm["Zmiana"].unique(), key=KOLEJNOSC_ZMIAN.get),
                                     placeholder="wszystkie", key="zm_rodzaje")
            if rodzaje:
                oferty_zm = oferty_zm[oferty_zm["Zmiana"].isin(rodzaje)]
            st.caption(f"{len(oferty_zm)} zmian")
            st.dataframe(
                pokoloruj(oferty_zm[["Zmiana", "Rodzina", "Model", "Nazwa", "Sklep", "Było", "Jest", "Różnica",
                                     "Różnica %", "Dostępność", "Link"]],
                          procenty_minus=["Różnica", "Różnica %"], slowa={"Zmiana": KOLORY_ZMIAN}),
                hide_index=True, width="stretch", height=500,
                column_config={"Rodzina": "Model", "Model": "Numer", "Było": FORMAT_ZL, "Jest": FORMAT_ZL,
                               "Różnica": FORMAT_ROZNICA, "Różnica %": FORMAT_ROZNICA_PROC,
                               "Link": st.column_config.LinkColumn(display_text="otwórz")})


# --- zakładka: najniżej w historii --------------------------------------------------------

PROG_TANIEJ = 1.0       # %: mniejsze różnice to zwykle tylko kurs walut w sklepach zagranicznych
KOLORY_REKORDU = {"nowe minimum": ZIELONY, "równe minimum": "#1F4E79", "pierwsza cena": SZARY}


def najnizej_w_historii(tabela, klucz, wczesniej, tylko_tansze):
    """Wiersze, w których dzisiejsza najniższa cena jest równa najniższej w historii (tolerancja 0,5 zł).
    wczesniej: wynik wczesniejsze_ceny. Rekord: "nowe minimum" (taniej niż kiedykolwiek przed dniem ostatniego
    sprawdzenia), "równe minimum" albo "pierwsza cena". tylko_tansze: nowe minima i oferty, które same były
    wcześniej droższe o co najmniej PROG_TANIEJ %."""
    t = (tabela.merge(wczesniej[klucz], left_on=klucz, right_index=True, how="left")
         .merge(wczesniej["Link"], left_on="Link", right_index=True, how="left"))
    teraz = pd.to_numeric(t["Najniższa cena teraz"], errors="coerce")
    minimum = pd.to_numeric(t["Najniższa cena w historii"], errors="coerce")
    maska = teraz.notna() & minimum.notna() & (teraz <= minimum + 0.5)
    wszystkie = int(maska.sum())
    t["Spadek"] = (1 - teraz / pd.to_numeric(t["Ta oferta wcześniej"], errors="coerce")) * 100
    t["Rekord"] = ["pierwsza cena" if pd.isna(dawniej) else
                   "nowe minimum" if cena < dawniej * (1 - PROG_TANIEJ / 100) else "równe minimum"
                   for cena, dawniej in zip(teraz, t["Wcześniej najniżej"])]
    if tylko_tansze:
        maska &= (t["Spadek"] >= PROG_TANIEJ) | t["Rekord"].eq("nowe minimum")
    t["_k"] = t["Rekord"].map({"nowe minimum": 0, "równe minimum": 1, "pierwsza cena": 2})
    return (t[maska].sort_values(["_k", "Spadek", "Najniższa cena teraz"], ascending=[True, False, True],
                                 na_position="last").drop(columns="_k"), wszystkie)


KOLUMNY_REKORDU = {"Najniższa cena teraz": FORMAT_ZL, "Cena regularna": FORMAT_ZL,
                   "Ta oferta wcześniej": st.column_config.NumberColumn(
                       "Ta oferta wcześniej", format="%.0f zł",
                       help="Najwyższa cena, jaką miała dzisiejsza najtańsza oferta (ten sam sklep i link)"),
                   "Wcześniej najniżej": st.column_config.NumberColumn(
                       "Wcześniej najniżej", format="%.0f zł",
                       help="Najniższa cena w dowolnym sklepie przed dniem ostatniego sprawdzenia"),
                   "Kiedy droższa": st.column_config.DateColumn(
                       format="DD.MM.YYYY", help="Pierwszy dzień ceny z kolumny „Ta oferta wcześniej”"),
                   "Spadek": st.column_config.NumberColumn(
                       "Spadek", format="%.1f%%",
                       help="O ile procent dzisiejsza cena jest niższa od „Ta oferta wcześniej”"),
                   "Wobec regularnej": st.column_config.NumberColumn(
                       format="%+.0f%%", help="Dzisiejsza cena wobec ceny regularnej; minus: taniej, plus: drożej"),
                   "Link": st.column_config.LinkColumn(display_text="otwórz")}

with zakladka_n:
    wczesniej = wczesniejsze_ceny(PLIK.stat().st_mtime, historia, warianty)
    if wczesniej is None:
        st.info("Brak historii cen.")
    else:
        poczatek = historia["Od"].min()
        st.caption(f"Modele, których dzisiejsza najniższa cena jest najniższą, jaką skrypt zanotował od {poczatek:%d.%m.%Y}. "
                   "Lista uwzględnia filtry z panelu po lewej. „Rekord”: nowe minimum (taniej niż kiedykolwiek "
                   "wcześniej) albo równe minimum (tyle już kosztował). „Spadek”: o ile dzisiejsza najtańsza oferta "
                   "była wcześniej droższa w tym samym sklepie.")
        tylko_tansze = st.checkbox(
            "Tylko nowe minima i oferty, które potaniały", value=True, key="naj_tansze",
            help=f"Wiele zegarków od początku sprawdzania kosztuje tyle samo - wtedy dzisiejsza cena też jest "
                 f"„najniższa w historii”, choć nic nie potaniało. Liczy się obniżka co najmniej {PROG_TANIEJ:.0f}% "
                 "(mniejsze to zwykle tylko kurs walut). Odznacz, żeby zobaczyć wszystkie.")
        rekordy, wszystkie_rekordy = najnizej_w_historii(wynik, "Rodzina", wczesniej, tylko_tansze)
        st.caption(f"{wszystkie_rekordy} modeli po filtrach ma dziś cenę równą najniższej w historii"
                   + (f"; {len(rekordy)} z nich to nowe minimum albo oferta, która potaniała." if tylko_tansze else "."))
        if rekordy.empty:
            st.info("Żaden model nie spełnia warunków.")
        else:
            st.dataframe(
                pokoloruj(rekordy[["Marka", "Model", "Najniższa cena teraz", "Rekord", "Spadek", "Ta oferta wcześniej",
                                   "Kiedy droższa", "Wcześniej najniżej", "Cena regularna", "Wobec regularnej",
                                   "Opinia", "Sklep", "Dostępność", "Link", "Wariant (numer)"]],
                          procenty_plus=["Spadek"], procenty_minus=["Wobec regularnej"], slowa={"Rekord": KOLORY_REKORDU}),
                hide_index=True, width="stretch", column_config=KOLUMNY_REKORDU)

        with st.expander("Warianty w najniższej cenie w historii"):
            w_rek, w_wszystkie = najnizej_w_historii(warianty[warianty["Rodzina"].isin(set(wynik["Rodzina"]))],
                                                     "Model", wczesniej, tylko_tansze)
            st.caption(f"{len(w_rek)} wariantów" + (f" (z ceną równą najniższej w historii: {w_wszystkie})" if tylko_tansze else ""))
            st.dataframe(
                pokoloruj(w_rek[["Rodzina", "Model", "Nazwa", "Najniższa cena teraz", "Rekord", "Spadek",
                                 "Ta oferta wcześniej", "Kiedy droższa", "Najtańszy sklep", "Dostępność", "Link",
                                 "Cena regularna"]],
                          procenty_plus=["Spadek"], slowa={"Rekord": KOLORY_REKORDU}),
                hide_index=True, width="stretch",
                column_config={"Rodzina": "Model", "Model": "Numer", **KOLUMNY_REKORDU})


# --- zakładka: szczegóły modelu -----------------------------------------------------------

with zakladka_m:
    rodziny = wynik["Rodzina"].tolist() or zegarki["Rodzina"].tolist()
    rodzina = st.selectbox("Model (lista zgodna z filtrami)", rodziny, key="rodzina")
    model = zegarki[zegarki["Rodzina"] == rodzina].iloc[0]
    with st.container(border=True):
        st.html(f"""<div class="model-naglowek">
          <div class="marka">{html.escape(str(model['Marka']))}</div>
          <div class="nazwa">{html.escape(str(model['Model']))}</div></div>""")
        with st.container(horizontal=True):
            opinia = str(model["Opinia"])
            st.badge(opinia, color=ZNACZEK_OPINII.get(opinia, "gray"), icon=":material/rate_review:")
            for pole, ikona in (("Styl", ":material/style:"), ("Rodzaj mechanizmu", ":material/settings:")):
                if jest(model[pole]):
                    st.badge(str(model[pole]), color="gray", icon=ikona)
            if pd.notna(model["Średnica"]):
                st.badge(f"{model['Średnica']:.1f} mm", color="gray", icon=":material/straighten:")
            if pd.notna(model["Ocena (1–5)"]):
                st.badge("★" * int(model["Ocena (1–5)"]), color="orange")
        teraz, zwykla = model["Najniższa cena teraz"], model["Średnia na co dzień"]
        with st.container(horizontal=True):
            st.metric("Najniższa cena teraz", zl(teraz) if pd.notna(teraz) else "brak oferty", border=True,
                      delta=f"{model['Wobec zwykłej']:+.0f}% wobec zwykłej" if pd.notna(model["Wobec zwykłej"]) else None,
                      delta_color="inverse")
            st.metric("Średnia na co dzień", zl(zwykla), border=True,
                      help=f"Średnia z najniższych cen kupna z każdego dnia (ostatnie {DNI_SREDNIEJ} dni)")
            st.metric("Cena regularna", zl(model["Cena regularna"]), border=True)
            st.metric("Najniższa w historii", zl(model["Najniższa cena w historii"]), border=True)
        if jest(model["Uzasadnienie opinii"]):
            st.markdown(f"**Opinia skryptu:** {model['Uzasadnienie opinii']}")
        if jest(model["Dlaczego warto / uwagi"]):
            st.markdown(f"**Dlaczego warto:** {model['Dlaczego warto / uwagi']}")
        if jest(model["Link"]):
            st.link_button(f"Najtańsza oferta: {model['Sklep']}", model["Link"], type="primary",
                           icon=":material/open_in_new:")

    jego = warianty[warianty["Rodzina"] == rodzina]
    st.subheader(f"Warianty ({len(jego)})")
    sklepy_kolumny = [k for k in warianty.columns[warianty.columns.get_loc("Najniższa cena teraz jako % średniej") + 1:]
                      if jego[k].notna().any()] if "Najniższa cena teraz jako % średniej" in warianty.columns else []
    st.dataframe(
        jego[["Model", "Nazwa", "Najniższa cena teraz", "Najtańszy sklep", "Dostępność", "Link", "Cena regularna",
              "Rabat", "Najniższa cena w historii"] + sklepy_kolumny].sort_values("Najniższa cena teraz", na_position="last"),
        hide_index=True, width="stretch",
        column_config={"Model": "Numer", "Najniższa cena teraz": FORMAT_ZL, "Cena regularna": FORMAT_ZL,
                       "Najniższa cena w historii": FORMAT_ZL,
                       "Rabat": st.column_config.NumberColumn(format="%.0f%%"),
                       "Link": st.column_config.LinkColumn(display_text="otwórz")})

    st.subheader("Historia cen")
    if historia.empty or jego.empty:
        st.info("Brak historii dla tego modelu.")
    else:
        numery = set(jego["Model"].astype(str))
        h = historia[historia["Model"].astype(str).isin(numery) & historia["Cena"].notna()]
        tylko_dost = st.checkbox("Tylko oferty dostępne", value=True, key="hist_dost")
        if tylko_dost:
            h = h[h["Dostępność"].astype(str).str.lower().isin(["dostępny", "nie podano"])]
        if h.empty:
            st.info("Brak zapisanych cen.")
        else:
            # okres stałej ceny (Od-Do) jako dwa punkty; na wykresie najniższa cena w każdym sklepie
            punkty = pd.concat([h[["Od", "Sklep", "Cena"]].rename(columns={"Od": "Data"}),
                                h[["Do", "Sklep", "Cena"]].rename(columns={"Do": "Data"})])
            punkty["Data"] = punkty["Data"].dt.floor("h")
            wykres = punkty.groupby(["Data", "Sklep"], as_index=False)["Cena"].min()
            wybor_sklepu = alt.selection_point(fields=["Sklep"], bind="legend")
            linie = alt.Chart(wykres).mark_line(interpolate="step-after", strokeWidth=2.5, point=True).encode(
                x=alt.X("Data:T", title=None, axis=alt.Axis(format="%d.%m", labelAngle=0, tickCount="day")),
                y=alt.Y("Cena:Q", title="Cena (zł)", scale=alt.Scale(zero=False), axis=alt.Axis(format=",.0f")),
                color=alt.Color("Sklep:N", legend=alt.Legend(orient="bottom", title=None)),
                opacity=alt.condition(wybor_sklepu, alt.value(1), alt.value(0.15)),
                tooltip=[alt.Tooltip("Sklep:N"), alt.Tooltip("Data:T", format="%d.%m.%Y %H:%M"),
                         alt.Tooltip("Cena:Q", format=",.0f", title="Cena (zł)")]).add_params(wybor_sklepu)
            warstwy = [linie]
            if pd.notna(zwykla):
                warstwy.append(alt.Chart(pd.DataFrame({"y": [zwykla], "opis": ["średnia na co dzień"]}))
                               .mark_rule(strokeDash=[6, 4], color=SZARY)
                               .encode(y="y:Q", tooltip=[alt.Tooltip("opis:N", title=""),
                                                         alt.Tooltip("y:Q", format=",.0f", title="zł")]))
            st.altair_chart(alt.layer(*warstwy).properties(height=380), width="stretch")
            st.caption("Kliknij sklep w legendzie, żeby go wyróżnić; przerywana linia to średnia na co dzień.")
            st.dataframe(h.sort_values("Do", ascending=False)[["Od", "Do", "Sprawdzeń", "Model", "Sklep", "Cena",
                                                               "Dostępność", "Link", "Uwagi"]]
                         .assign(Uwagi=lambda t: t["Uwagi"].astype(object).where(t["Uwagi"].notna(), "")),
                         hide_index=True, width="stretch",
                         column_config={"Cena": FORMAT_ZL, "Model": "Numer",
                                        "Od": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
                                        "Do": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
                                        "Link": st.column_config.LinkColumn(display_text="otwórz")})


# --- zakładka: wszystkie warianty ---------------------------------------------------------

with zakladka_w:
    f1, f2, f3, f4 = st.columns([2, 2, 2, 1], vertical_alignment="bottom")
    szukaj_w = f1.text_input("Szukaj wariantu", placeholder="numer, nazwa…", key="szukaj_w", icon=":material/search:")
    producenci = f2.multiselect("Producent", sorted(warianty["Producent"].dropna().astype(str).unique()),
                                placeholder="wszyscy", key="prod_w")
    rodziny_w = f3.multiselect("Model (rodzina)", sorted(warianty["Rodzina"].dropna().astype(str).unique()),
                               placeholder="wszystkie", key="rodz_w")
    dostepne_w = f4.checkbox("Tylko dostępne", key="dost_w")
    cena_w = zakres("Najniższa cena teraz (zł)", warianty["Najniższa cena teraz"], "cena_w", 50.0)
    m = w_zakresie(warianty["Najniższa cena teraz"], cena_w) & warianty["Najniższa cena teraz"].notna()
    if szukaj_w:
        tekst_w = tekst_wierszy(warianty, ["Model", "Inne numery", "Nazwa", "Rodzina"])
        for slowo in szukaj_w.lower().split():
            m &= tekst_w.str.contains(slowo, regex=False)
    if producenci:
        m &= warianty["Producent"].astype(str).isin(producenci)
    if rodziny_w:
        m &= warianty["Rodzina"].astype(str).isin(rodziny_w)
    if dostepne_w:
        m &= warianty["Dostępność"].astype(str).str.lower().eq("dostępny")
    st.caption(f"{int(m.sum())} wariantów z ceną (wszystkich: {len(warianty)})")
    st.dataframe(
        warianty[m].sort_values("Najniższa cena teraz")[["Rodzina", "Model", "Nazwa", "Najniższa cena teraz",
                                                         "Najtańszy sklep", "Dostępność", "Link", "Cena regularna",
                                                         "Rabat", "Liczba sklepów", "Najniższa cena w historii"]],
        hide_index=True, width="stretch", height=600,
        column_config={"Model": "Numer", "Najniższa cena teraz": FORMAT_ZL, "Cena regularna": FORMAT_ZL,
                       "Najniższa cena w historii": FORMAT_ZL, "Rabat": st.column_config.NumberColumn(format="%.0f%%"),
                       "Link": st.column_config.LinkColumn(display_text="otwórz")})


# --- zakładka: sklepy ------------------------------------------------------------------

with zakladka_s:
    tylko_spr = st.checkbox("Tylko sprawdzane", value=True, key="spr")
    s = sklepy[sklepy["Sprawdzać"].astype(str).str.lower().eq("tak")] if tylko_spr else sklepy
    st.dataframe(s[["Sklep", "Sprawdzać", "Uwagi", "Jak skrypt szuka"]], hide_index=True, width="stretch",
                 height=600, column_config={"Sklep": st.column_config.LinkColumn()})

st.html('<div class="stopka">Dane: historia_cen.xlsx, aktualizowane automatycznie kilka razy dziennie · '
        'użytek prywatny · ceny orientacyjne, decyduje strona sklepu</div>')
