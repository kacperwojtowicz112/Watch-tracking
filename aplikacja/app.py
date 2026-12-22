"""
Przeglądarka zegarków: filtry i historia cen na danych z historia_cen.xlsx.

Na komputerze:  dwuklik w aplikacja.cmd (w folderze głównym projektu)
                albo: streamlit run aplikacja/app.py
Online:         Streamlit Community Cloud z repozytorium na GitHubie, plik aplikacji aplikacja/app.py.
                Biblioteki bierze z aplikacja/requirements.txt (obok tego pliku).

Aplikacja tylko czyta historia_cen.xlsx z folderu głównego, niczego w nim nie zmienia. Na komputerze nowe
dane po przebiegu porownaj_zegarki.py pojawiają się same, a online - po wysłaniu pliku na GitHuba.
"""

import re
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

FOLDER = Path(__file__).resolve().parent.parent     # folder główny projektu (aplikacja/ leży w nim)
PLIK = FOLDER / "historia_cen.xlsx"
LINK = re.compile(r'HYPERLINK\("([^"]+)"', re.I)
OPINIE = ["SUPER", "TAK", "RACZEJ TAK", "RACZEJ NIE", "NIE", "BRAK OFERTY"]

st.set_page_config(page_title="Zegarki: ceny i filtry", page_icon="⌚", layout="wide")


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
    z["Taniej niż regularnie"] = (1 - z["Najniższa cena teraz"] / z["Cena regularna"]) * 100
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


# --- panel boczny: filtry zegarków ---------------------------------------------------

with st.sidebar:
    st.header("Filtry zegarków")
    szukaj = st.text_input("Szukaj", placeholder="marka, model, numer, uwagi…")
    marki = wybor("Marka", zegarki["Marka"], "marka")
    style = wybor("Styl", zegarki["Styl"], "styl")
    mechanizmy = wybor("Mechanizm", zegarki["Rodzaj mechanizmu"], "mechanizm")
    opinie = st.multiselect("Opinia skryptu", [o for o in OPINIE if o in set(zegarki["Opinia"])]
                            + sorted(set(zegarki["Opinia"]) - set(OPINIE)), placeholder="wszystkie")
    werdykty = wybor("Werdykt w cenie regularnej", zegarki["Werdykt w cenie regularnej"], "werdykt")
    sklepy_wybor = wybor("Najtańszy sklep", zegarki["Sklep"], "sklep")
    st.divider()
    cena = zakres("Najniższa cena teraz (zł)", zegarki["Najniższa cena teraz"], "cena", 50.0)
    bez_oferty = st.checkbox("Pokaż też modele bez oferty", value=False)
    regularna = zakres("Cena regularna (zł)", zegarki["Cena regularna"], "regularna", 50.0)
    srednica = zakres("Średnica (mm)", zegarki["Średnica"], "srednica", 0.5, "%.1f")
    ocena = st.slider("Ocena co najmniej", 1, 5, 1)
    rabat = st.slider("Taniej niż regularnie co najmniej (%)", -50, 80, -50, step=5)
    st.divider()
    tylko_dostepne = st.checkbox("Tylko dostępne teraz")
    tylko_sledzone = st.checkbox("Tylko śledzone")
    if st.button("Wczytaj plik od nowa"):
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
if rabat > -50:
    maska &= zegarki["Taniej niż regularnie"] >= rabat
if tylko_dostepne:
    maska &= zegarki["Dostępność"].astype(str).str.lower().eq("dostępny")
if tylko_sledzone:
    maska &= zegarki["Śledzony"]
wynik = zegarki[maska]


# --- nagłówek ------------------------------------------------------------------

st.title("⌚ Zegarki: ceny i filtry")
ostatnie = pd.to_datetime(zegarki["Ostatnie sprawdzenie"], errors="coerce").max()
st.caption("Ceny w polskich sklepach i u producentów, sprawdzane automatycznie"
           + (f"; ostatnie sprawdzenie: {ostatnie:%d.%m.%Y %H:%M}" if pd.notna(ostatnie) else "")
           + ". Przed zakupem sprawdź cenę na stronie sklepu.")

k1, k2, k3, k4 = st.columns(4)
k1.metric("Modeli po filtrach", f"{len(wynik)} z {len(zegarki)}")
z_cena = wynik["Najniższa cena teraz"].dropna()
k2.metric("Z ofertą teraz", len(z_cena))
k3.metric("Najtańszy", f"{z_cena.min():,.0f} zł".replace(",", " ") if len(z_cena) else "–")
k4.metric("SUPER / TAK", f"{(wynik['Opinia'] == 'SUPER').sum()} / {(wynik['Opinia'] == 'TAK').sum()}")

zakladka_z, zakladka_zm, zakladka_n, zakladka_m, zakladka_w, zakladka_s = st.tabs(
    ["Zegarki", "Zmiany od wczoraj", "Najniżej w historii", "Szczegóły modelu", "Wszystkie warianty", "Sklepy"])


# --- zakładka: zegarki ------------------------------------------------------------

FORMAT_ZL = st.column_config.NumberColumn(format="%.0f zł")

with zakladka_z:
    sortowanie = st.selectbox("Sortuj według", ["Najniższa cena teraz", "Wobec zwykłej", "Taniej niż regularnie",
                                                "Średnia na co dzień", "Ocena (1–5)", "Cena regularna", "Marka",
                                                "Średnica"], key="sort")
    rosnaco = sortowanie in ("Najniższa cena teraz", "Wobec zwykłej", "Średnia na co dzień", "Cena regularna", "Marka",
                             "Średnica")
    dni_historii = int(zwykle["Dni średniej"].max()) if len(zwykle) else 0
    st.caption(f"„Średnia na co dzień”: średnia z najniższych cen, za które model dało się kupić w kolejnych dniach "
               f"(ostatnie {DNI_SREDNIEJ} dni; teraz najwyżej z {dni_historii} dni). „Wobec zwykłej”: dzisiejsza cena "
               "w porównaniu z tą średnią; minus znaczy, że dziś jest taniej niż zwykle, plus - drożej.")
    kolumny = ["Marka", "Model", "Najniższa cena teraz", "Średnia na co dzień", "Wobec zwykłej", "Cena regularna",
               "Taniej niż regularnie", "Opinia", "Sklep", "Dostępność", "Link", "Wariant (numer)", "Ocena (1–5)",
               "Styl", "Mechanizm", "Średnica", "Najniższa cena w historii", "Dni średniej", "Wariantów", "Śledzony",
               "Ostatnie sprawdzenie", "Uzasadnienie opinii", "Dlaczego warto / uwagi"]
    st.dataframe(
        wynik.sort_values(sortowanie, ascending=rosnaco, na_position="last")[kolumny],
        hide_index=True, width="stretch", height=620,
        column_config={
            "Najniższa cena teraz": FORMAT_ZL, "Cena regularna": FORMAT_ZL, "Najniższa cena w historii": FORMAT_ZL,
            "Średnia na co dzień": st.column_config.NumberColumn(
                format="%.0f zł", help="Średnia z najniższych cen kupna z każdego dnia (ostatnie 30 dni)"),
            "Wobec zwykłej": st.column_config.NumberColumn(
                format="%+.0f%%", help="Dzisiejsza cena wobec średniej na co dzień; minus: taniej niż zwykle, "
                                       "plus: drożej"),
            "Dni średniej": st.column_config.NumberColumn(format="%d", help="Z ilu dni jest średnia na co dzień"),
            "Taniej niż regularnie": st.column_config.NumberColumn("Taniej niż reg.", format="%.0f%%"),
            "Link": st.column_config.LinkColumn("Link", display_text="otwórz"),
            "Ocena (1–5)": st.column_config.NumberColumn("Ocena", format="%d ★"),
            "Średnica": st.column_config.NumberColumn("Średnica", format="%.1f mm"),
            "Ostatnie sprawdzenie": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
            "Śledzony": st.column_config.CheckboxColumn(),
        })
    st.download_button("Pobierz wynik jako CSV", wynik[kolumny].to_csv(index=False, sep=";").encode("utf-8-sig"),
                       "zegarki_filtr.csv", "text/csv")


# --- zakładka: zmiany od wczoraj ----------------------------------------------------------

FORMAT_ROZNICA = st.column_config.NumberColumn("Różnica", format="%+.0f zł")
FORMAT_ROZNICA_PROC = st.column_config.NumberColumn("Różnica %", format="%+.1f%%")
KOLEJNOSC_ZMIAN = {"taniej": 0, "pojawił się w sprzedaży": 1, "nowa oferta": 1, "znowu dostępna": 1, "drożej": 2,
                   "zniknął ze sprzedaży": 3, "niedostępna": 3, "tylko kurs waluty": 4}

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
        z1, z2, z3, z4 = st.columns(4)
        z1.metric("Modele taniej", int(policz.get("taniej", 0)))
        z2.metric("Modele drożej", int(policz.get("drożej", 0)))
        z3.metric("Pojawiły się w sprzedaży", int(policz.get("pojawił się w sprzedaży", 0)))
        z4.metric("Zniknęły ze sprzedaży", int(policz.get("zniknął ze sprzedaży", 0)))

        st.subheader("Modele: zmiana najniższej ceny")
        if modele_zm.empty:
            st.info("Najniższe ceny modeli się nie zmieniły.")
        else:
            st.dataframe(
                modele_zm[["Zmiana", "Rodzina", "Było", "Jest", "Różnica", "Różnica %", "Sklep", "Link", "Model",
                           "Sklep przed"]],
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
                oferty_zm[["Zmiana", "Rodzina", "Model", "Nazwa", "Sklep", "Było", "Jest", "Różnica", "Różnica %",
                           "Dostępność", "Link"]],
                hide_index=True, width="stretch", height=500,
                column_config={"Rodzina": "Model", "Model": "Numer", "Było": FORMAT_ZL, "Jest": FORMAT_ZL,
                               "Różnica": FORMAT_ROZNICA, "Różnica %": FORMAT_ROZNICA_PROC,
                               "Link": st.column_config.LinkColumn(display_text="otwórz")})


# --- zakładka: najniżej w historii --------------------------------------------------------

PROG_TANIEJ = 1.0       # %: mniejsze różnice to zwykle tylko kurs walut w sklepach zagranicznych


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
                       "Wcześniej najmniej", format="%.0f zł",
                       help="Najniższa cena w dowolnym sklepie przed dniem ostatniego sprawdzenia"),
                   "Kiedy droższa": st.column_config.DateColumn(
                       format="DD.MM.YYYY", help="Pierwszy dzień ceny z kolumny „Ta oferta wcześniej”"),
                   "Spadek": st.column_config.NumberColumn("Spadek", format="%.1f%%",
                                                           help="O ile dzisiejsza najtańsza oferta była wcześniej droższa"),
                   "Taniej niż regularnie": st.column_config.NumberColumn("Taniej niż reg.", format="%.0f%%"),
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
                rekordy[["Marka", "Model", "Najniższa cena teraz", "Rekord", "Spadek", "Ta oferta wcześniej",
                         "Kiedy droższa", "Wcześniej najniżej", "Cena regularna", "Taniej niż regularnie", "Opinia", "Sklep",
                         "Dostępność", "Link", "Wariant (numer)"]],
                hide_index=True, width="stretch", column_config=KOLUMNY_REKORDU)

        with st.expander("Warianty w najniższej cenie w historii"):
            w_rek, w_wszystkie = najnizej_w_historii(warianty[warianty["Rodzina"].isin(set(wynik["Rodzina"]))],
                                                     "Model", wczesniej, tylko_tansze)
            st.caption(f"{len(w_rek)} wariantów" + (f" (z ceną równą najniższej w historii: {w_wszystkie})" if tylko_tansze else ""))
            st.dataframe(
                w_rek[["Rodzina", "Model", "Nazwa", "Najniższa cena teraz", "Rekord", "Spadek", "Ta oferta wcześniej",
                       "Kiedy droższa",
                       "Najtańszy sklep", "Dostępność", "Link", "Cena regularna"]],
                hide_index=True, width="stretch",
                column_config={"Rodzina": "Model", "Model": "Numer", **KOLUMNY_REKORDU})


# --- zakładka: szczegóły modelu -----------------------------------------------------------

with zakladka_m:
    rodziny = wynik["Rodzina"].tolist() or zegarki["Rodzina"].tolist()
    rodzina = st.selectbox("Model (lista zgodna z filtrami)", rodziny, key="rodzina")
    model = zegarki[zegarki["Rodzina"] == rodzina].iloc[0]
    a, d, b, c = st.columns(4)
    a.metric("Najniższa cena teraz", f"{model['Najniższa cena teraz']:,.0f} zł".replace(",", " ")
             if pd.notna(model["Najniższa cena teraz"]) else "brak oferty")
    d.metric("Średnia na co dzień", f"{model['Średnia na co dzień']:,.0f} zł".replace(",", " ")
             if pd.notna(model["Średnia na co dzień"]) else "–",
             help=f"Średnia z najniższych cen kupna z każdego dnia (ostatnie {DNI_SREDNIEJ} dni)")
    b.metric("Cena regularna", f"{model['Cena regularna']:,.0f} zł".replace(",", " ")
             if pd.notna(model["Cena regularna"]) else "–")
    c.metric("Najniższa w historii", f"{model['Najniższa cena w historii']:,.0f} zł".replace(",", " ")
             if pd.notna(model["Najniższa cena w historii"]) else "–")
    st.markdown(f"**Opinia:** {model['Opinia']}" + (f": {model['Uzasadnienie opinii']}" if jest(model["Uzasadnienie opinii"]) else ""))
    if jest(model["Dlaczego warto / uwagi"]):
        st.markdown(f"**Dlaczego warto:** {model['Dlaczego warto / uwagi']}")
    if jest(model["Link"]):
        st.link_button(f"Najtańsza oferta: {model['Sklep']}", model["Link"])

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
            st.line_chart(wykres, x="Data", y="Cena", color="Sklep", height=380)
            st.dataframe(h.sort_values("Do", ascending=False)[["Od", "Do", "Sprawdzeń", "Model", "Sklep", "Cena",
                                                               "Dostępność", "Link", "Uwagi"]],
                         hide_index=True, width="stretch",
                         column_config={"Cena": FORMAT_ZL, "Model": "Numer",
                                        "Od": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
                                        "Do": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
                                        "Link": st.column_config.LinkColumn(display_text="otwórz")})


# --- zakładka: wszystkie warianty ---------------------------------------------------------

with zakladka_w:
    f1, f2, f3, f4 = st.columns([2, 2, 2, 1])
    szukaj_w = f1.text_input("Szukaj wariantu", placeholder="numer, nazwa…", key="szukaj_w")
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
