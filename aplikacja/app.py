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

zakladka_z, zakladka_m, zakladka_w, zakladka_s = st.tabs(["Zegarki", "Szczegóły modelu", "Wszystkie warianty", "Sklepy"])


# --- zakładka: zegarki ------------------------------------------------------------

FORMAT_ZL = st.column_config.NumberColumn(format="%.0f zł")

with zakladka_z:
    sortowanie = st.selectbox("Sortuj według", ["Najniższa cena teraz", "Taniej niż regularnie", "Ocena (1–5)",
                                                "Cena regularna", "Marka", "Średnica"], key="sort")
    rosnaco = sortowanie in ("Najniższa cena teraz", "Cena regularna", "Marka", "Średnica")
    kolumny = ["Marka", "Model", "Najniższa cena teraz", "Cena regularna", "Taniej niż regularnie", "Opinia", "Sklep",
               "Dostępność", "Link", "Wariant (numer)", "Ocena (1–5)", "Styl", "Mechanizm", "Średnica",
               "Najniższa cena w historii", "Średnia cena w historii", "Wariantów", "Śledzony",
               "Ostatnie sprawdzenie", "Uzasadnienie opinii", "Dlaczego warto / uwagi"]
    st.dataframe(
        wynik.sort_values(sortowanie, ascending=rosnaco, na_position="last")[kolumny],
        hide_index=True, width="stretch", height=620,
        column_config={
            "Najniższa cena teraz": FORMAT_ZL, "Cena regularna": FORMAT_ZL,
            "Najniższa cena w historii": FORMAT_ZL, "Średnia cena w historii": FORMAT_ZL,
            "Taniej niż regularnie": st.column_config.NumberColumn("Taniej niż reg.", format="%.0f%%"),
            "Link": st.column_config.LinkColumn("Link", display_text="otwórz"),
            "Ocena (1–5)": st.column_config.NumberColumn("Ocena", format="%d ★"),
            "Średnica": st.column_config.NumberColumn("Średnica", format="%.1f mm"),
            "Ostatnie sprawdzenie": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
            "Śledzony": st.column_config.CheckboxColumn(),
        })
    st.download_button("Pobierz wynik jako CSV", wynik[kolumny].to_csv(index=False, sep=";").encode("utf-8-sig"),
                       "zegarki_filtr.csv", "text/csv")


# --- zakładka: szczegóły modelu -----------------------------------------------------------

with zakladka_m:
    rodziny = wynik["Rodzina"].tolist() or zegarki["Rodzina"].tolist()
    rodzina = st.selectbox("Model (lista zgodna z filtrami)", rodziny, key="rodzina")
    model = zegarki[zegarki["Rodzina"] == rodzina].iloc[0]
    a, b, c = st.columns(3)
    a.metric("Najniższa cena teraz", f"{model['Najniższa cena teraz']:,.0f} zł".replace(",", " ")
             if pd.notna(model["Najniższa cena teraz"]) else "brak oferty")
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
