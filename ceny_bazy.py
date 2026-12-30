"""
Ceny wszystkich wariantów z arkusza Warianty we wszystkich sklepach z arkusza Sklepy.
Uruchamia to porownaj_zegarki.py - tego pliku nie uruchamia się osobno.

Sklepy są sprawdzane na dwa sposoby:
  1. Strony produktów (sklepy z mapą strony): skrypt szuka w mapie adresów z numerem wariantu i wchodzi tylko
     na nie. Sklep, który nie ma numerów w adresach (kolumna Numer modelu = "na stronie", np. wkruk.pl), czyta
     numer z każdej strony zegarka marki z listy - raz, potem wraca tylko do stron wariantów z listy.
  2. Listy kategorii (zegarownia.pl i zegaris.pl - nie mają mapy strony): jedna strona podaje 12-100 cen,
     cała oferta obu sklepów to ok. 15 minut. Wariant, który zniknął z list, dostaje BRAK.
Najpierw idą strony jeszcze niesprawdzone, potem te z najstarszą ceną, dlatego sprawdzanie można w każdej chwili
przerwać i dokończyć później. Strona jest sprawdzana ponownie po 20 godzinach (ODSTEP).

Każdy odczyt trafia od razu do pliku ceny.db (SQLite), a do Excela na koniec. Dzięki temu długie
sprawdzanie nie blokuje Excela, a przerwanie niczego nie gubi. W Excelu każdy odczyt wariantu
dostaje swój wiersz w arkuszu Historia, a średnia i najniższa cena w historii są liczone z tych wierszy.
"""

import json
import re
import sqlite3
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from urllib.parse import unquote, urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.views import Selection

import baza_zegarkow as baza
import opinie
from porownaj_zegarki import (AKCESORIA, BLAD, BRAK, CZEKAJ_NA_EXCEL, DOSTEPNY, FOLDER, FORMAT_CENY, FORMAT_DATY,
                              FORMAT_PROCENT, KOL_SKLEPY, KOL_WARIANTY, KOL_ZEGARKI, NIEAKTUALNY, NIEZNANA, OPINIA, PLIK,
                              POLA_HISTORII, SKLEPY, WARIANTY, ZEGARKI, LimitZapytan, LinkNieaktualny, Pobieracz,
                              SklepOdmawia, Szukacz, limit_wyczerpany, przerwa_sklepu,
                              domena, dopisz_historie, jako_cena, jako_lista, klucz_rodziny, kolumny, odczytaj_strone,
                              odmowy, poczekaj_na_plik, scal_po_id, tekst, uprosc, wczytaj_historie, wczytaj_skoroszyt,
                              wczytaj_sklepy, wczytaj_warianty, wpisz_link, znajdz_produkty)
from postep import POSTEP

PLIK_CEN = FOLDER / "ceny.db"
NIESPRAWDZONY = "nie sprawdzono"
LISTY_ZAMIAST_STRON = ("zegarownia.pl", "zegaris.pl", "happytime.com.pl")     # ceny z list kategorii (baza_zegarkow.LISTY)
# Listy zegaris.pl nie mówią, czy zegarek jest dostępny: 19.12.2026 sześć z siedmiu najtańszych ofert z tych list
# było na stronie produktu wyprzedanych, a jednej strony już nie było. Z list bierzemy więc tylko linki,
# a cenę i dostępność - ze strony produktu (jak w sklepach z mapą strony, co ODSTEP godzin).
LISTY_TYLKO_LINKI = ("zegaris.pl",)

# Po ilu godzinach strona produktu jest sprawdzana ponownie
ODSTEP = {DOSTEPNY: 20, NIEZNANA: 20, BRAK: 7 * 24, BLAD: 7 * 24, NIEAKTUALNY: 30 * 24, NIESPRAWDZONY: 0}
ODSTEP_BEZ_NUMERU = 30 * 24  # strona, na której nie było numeru modelu (sklepy "na stronie")
CENA_WAZNA_DNI = 14         # starszej ceny nie pokazujemy jako aktualnej
MAKS_BLEDOW_SIECI = 5       # tyle błędów połączenia z rzędu kończy sprawdzanie sklepu w tym uruchomieniu
ZAPIS = {"odczytow": 0, "wynik": "nie zapisywano Excela"}    # do podsumowania w logi/przebiegi.txt

KOLUMNY_CEN = ["Najniższa cena w historii", "Najniższa w historii: sklep i data", "Średnia cena w historii",
               "Najniższa teraz jako % średniej"]


# --- zapamiętane ceny (ceny.db) --------------------------------------------------

class Ceny:
    """oferty: ostatni odczyt każdej strony produktu. do_historii: odczyty, które czekają na przepisanie do
    arkusza Historia. historia: okresy, w których cena się nie zmieniała (tylko oferty do kupienia) - zwięzła
    kopia na wypadek, gdyby coś się stało z plikiem Excela."""

    def __init__(self, plik=PLIK_CEN):
        self.zamek = threading.Lock()
        self.db = sqlite3.connect(plik, check_same_thread=False)
        self.db.executescript("""
            CREATE TABLE IF NOT EXISTS oferty (link TEXT PRIMARY KEY, sklep TEXT, klucz TEXT, cena REAL, stan TEXT, kiedy REAL);
            CREATE INDEX IF NOT EXISTS oferty_klucz ON oferty (klucz);
            CREATE INDEX IF NOT EXISTS oferty_sklep ON oferty (sklep);
            CREATE TABLE IF NOT EXISTS historia (link TEXT, sklep TEXT, klucz TEXT, cena REAL, od REAL, do REAL, odczyty INTEGER);
            CREATE INDEX IF NOT EXISTS historia_link ON historia (link);
            CREATE TABLE IF NOT EXISTS do_historii (nr INTEGER PRIMARY KEY, link TEXT, sklep TEXT, klucz TEXT, cena REAL,
                stan TEXT, kiedy REAL, uwagi TEXT, producent TEXT, model TEXT, nazwa TEXT);
        """)

    def pytaj(self, sql, *wartosci):
        with self.zamek:
            return self.db.execute(sql, wartosci).fetchall()

    def zapisz(self, odczyty):
        """odczyty: słowniki z polami link, sklep, klucz, cena, stan, kiedy; opcjonalnie uwagi oraz opis zegarka
        (producent, model, nazwa), gdy w Historii ma być inny niż w arkuszu Warianty."""
        ostatnie = {}
        for o in sorted(odczyty, key=lambda o: o["kiedy"]):      # zegarek bywa na kilku listach tego samego sklepu
            ostatnie[o["link"]] = o
        with self.zamek, self.db:
            for o in ostatnie.values():
                poprzedni = self.db.execute("SELECT kiedy FROM oferty WHERE link = ?", (o["link"],)).fetchone()
                if poprzedni and poprzedni[0] >= o["kiedy"]:
                    continue                # ten odczyt jest już zapisany
                self._do_historii(o)
                self.db.execute("INSERT OR REPLACE INTO oferty VALUES (?, ?, ?, ?, ?, ?)",
                                (o["link"], o["sklep"], o["klucz"], o["cena"], o["stan"], o["kiedy"]))
                if not o["cena"] or o["stan"] not in (DOSTEPNY, NIEZNANA):
                    continue
                okres = self.db.execute("SELECT rowid, cena FROM historia WHERE link = ? ORDER BY do DESC LIMIT 1",
                                        (o["link"],)).fetchone()
                if okres and abs(okres[1] - o["cena"]) < 0.01:
                    self.db.execute("UPDATE historia SET do = ?, odczyty = odczyty + 1 WHERE rowid = ?", (o["kiedy"], okres[0]))
                else:
                    self.db.execute("INSERT INTO historia VALUES (?, ?, ?, ?, ?, ?, 1)",
                                    (o["link"], o["sklep"], o["klucz"], o["cena"], o["kiedy"], o["kiedy"]))

    def _do_historii(self, o):
        self.db.execute("INSERT INTO do_historii (link, sklep, klucz, cena, stan, kiedy, uwagi, producent, model, nazwa) "
                        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                        [o.get(p) for p in ("link", "sklep", "klucz", "cena", "stan", "kiedy", "uwagi", "producent", "model", "nazwa")])

    def zanotuj_blad(self, link, sklep, klucz, uwagi):
        """Nieudane sprawdzenie trafia do Historii, ale strona zostaje w kolejce ze starą ceną."""
        with self.zamek, self.db:
            self._do_historii({"link": link, "sklep": sklep, "klucz": klucz, "stan": BLAD, "kiedy": time.time(), "uwagi": uwagi})

    def usun_przepisane(self, do_nr):
        """Odczyty do tego numeru są już w arkuszu Historia."""
        with self.zamek, self.db:
            self.db.execute("DELETE FROM do_historii WHERE nr <= ?", (do_nr,))

    def zapisz_zegarek(self, zegarek, wyniki, kiedy):
        """Wyniki sprawdzenia jednego wariantu przez porownaj_zegarki.py (pola sklep, cena, stan, link, uwagi)."""
        odczyty = []
        for w in wyniki:
            znany = self.pytaj("SELECT klucz FROM oferty WHERE link = ?", w["link"])
            klucz = znany[0][0] if znany and znany[0][0] else klucz_wariantu(zegarek)
            odczyty.append({**w, "klucz": klucz, "kiedy": kiedy, **{p: zegarek[p] for p in ("producent", "model", "nazwa")}})
        self.zapisz(odczyty)

    def linki(self, zegarek):
        """sklep -> strony tego wariantu (także zapisane pod innym numerem), najpierw dostępne."""
        klucze = {baza.klucz_modelu(n, zegarek["producent"]) for n in [zegarek["model"], *zegarek["inne"]] if n}
        wynik = {}
        for klucz in klucze:
            for sklep, link in self.pytaj(
                    "SELECT sklep, link FROM oferty WHERE klucz = ? AND stan != ? ORDER BY stan = ?, length(link)",
                    klucz, NIEAKTUALNY, BRAK):
                wynik.setdefault(sklep, []).append(link)
        return wynik

    def ustaw_strony(self, sklep, strony):
        """Strony produktów z mapy sklepu. Nowe czekają na sprawdzenie, a te, których już nie ma w mapie, znikają."""
        with self.zamek, self.db:
            self.db.execute("DELETE FROM oferty WHERE sklep = ? AND stan = ?", (sklep, NIESPRAWDZONY))
            self.db.executemany("INSERT OR IGNORE INTO oferty VALUES (?, ?, ?, NULL, ?, 0)",
                                [(link, sklep, klucz, NIESPRAWDZONY) for link, klucz in strony])

    def dodaj_strony(self, sklep, strony):
        """Strony produktów znalezione na listach sklepu: nowe czekają na sprawdzenie, znane zostają bez zmian."""
        with self.zamek, self.db:
            self.db.executemany("INSERT OR IGNORE INTO oferty VALUES (?, ?, ?, NULL, ?, 0)",
                                [(link, sklep, klucz, NIESPRAWDZONY) for link, klucz in strony])

    def oznacz_znikniete(self, sklep, przed):
        """Zegarek, którego nie ma już na kompletnych listach sklepu, nie jest dostępny."""
        teraz = time.time()
        with self.zamek, self.db:
            znikniete = self.db.execute("SELECT link, klucz FROM oferty WHERE sklep = ? AND kiedy < ? AND stan IN (?, ?)",
                                        (sklep, przed, DOSTEPNY, NIEZNANA)).fetchall()
            for link, klucz in znikniete:
                self.db.execute("UPDATE oferty SET stan = ?, kiedy = ? WHERE link = ?", (BRAK, teraz, link))
                self._do_historii({"link": link, "sklep": sklep, "klucz": klucz, "stan": BRAK, "kiedy": teraz,
                                   "uwagi": "zniknął z list sklepu"})
        return len(znikniete)


# --- klucze wariantów -----------------------------------------------------------

def klucz_wariantu(w):
    return baza.klucz_modelu(w["model"], w["producent"]) if w["model"] else f"nazwa:{uprosc(w['producent'] + w['nazwa'])}"


def klucz_wiersza(producent, model, nazwa):
    return baza.klucz_modelu(model, producent) if model else f"nazwa:{uprosc(producent + nazwa)}"


class Klucze:
    """Klucze wariantów z arkusza Warianty. Numer z kolumny Inne numery (np. 27/3700.02 obok 027/3700.02) prowadzi
    do tego samego wariantu."""

    def __init__(self, warianty):
        self.glowny = {}            # klucz (także innego numeru) -> klucz wariantu
        self.po_numerze = {}        # numer bez producenta -> [(klucz wariantu, uproszczony producent)]
        self.numery = {}            # klucz wariantu -> uproszczone numery (do sprawdzenia, czy strona jest tego modelu)
        self.opis = {}              # klucz wariantu -> wariant
        for w in warianty:
            glowny = klucz_wariantu(w)
            self.opis.setdefault(glowny, w)
            producent = uprosc(baza.uprosc_litery(w["producent"]))
            for numer in [w["model"], *w["inne"]]:
                if not numer:
                    continue
                klucz = baza.klucz_modelu(numer, w["producent"])
                self.glowny.setdefault(klucz, glowny)
                self.po_numerze.setdefault(klucz.split(":")[-1], []).append((glowny, producent))
                self.numery.setdefault(glowny, []).append(uprosc(numer))
            self.glowny.setdefault(glowny, glowny)

    def __contains__(self, klucz):
        return klucz in self.glowny

    def z_numeru(self, numer, marka=""):
        """Wariant o tym numerze (ze strony sklepu) albo "". Krótki numer musi pasować także marką."""
        numer, marka = uprosc(numer), uprosc(baza.uprosc_litery(marka or ""))
        for wersja in (numer, baza.KONCOWKA_CASIO.sub(r"\1", numer)):
            pasujace = [(k, p) for k, p in self.po_numerze.get(wersja, ()) if wersja == numer or p == "casio"]
            if len(wersja) < 7:
                pasujace = [(k, p) for k, p in pasujace if marka and (p in marka or marka in p)]
            if pasujace:
                return pasujace[0][0]
        return ""

    def numer_w_adresie(self, glowny, url):
        """Numer wariantu, który jest w adresie strony (do sprawdzenia tytułu strony)."""
        sciezka = uprosc(unquote(urlparse(url).path))
        numery = self.numery.get(glowny) or [glowny.split(":")[-1]]
        return next((n for n in numery if n in sciezka), numery[0])


def klucz_z_adresu(url, klucze):
    """Wariant, którego numer jest w adresie strony jako całe słowo albo kilka kolejnych słów,
    np. tissot-t150-410-11-041-00. Krótki numer liczy się tylko razem z nazwą producenta w adresie lub domenie."""
    adres = urlparse(url)
    slowa = [s for s in re.split(r"[^a-z0-9]+", unquote(adres.path).lower()) if s]
    caly, najlepszy = "".join(slowa) + uprosc(adres.netloc), ("", "")
    for i in range(len(slowa)):
        numer = ""
        for slowo in slowa[i:i + 9]:
            numer += slowo
            if len(numer) < 4:
                continue
            for wersja in {numer, baza.KONCOWKA_CASIO.sub(r"\1", numer)}:
                for klucz, producent in klucze.po_numerze.get(wersja, ()):
                    if wersja != numer and producent != "casio":
                        continue
                    krotki = len(wersja) < 7 and producent != "casio"
                    if (not krotki or producent in caly) and len(wersja) > len(najlepszy[0]):
                        najlepszy = (wersja, klucz)
    return najlepszy[1]


def numery_ze_strony(html):
    """Numery modelu ze strony sklepu, który nie podaje ich w adresie: pole "Kod producenta" (wkruk.pl),
    a potem sku i mpn z danych strukturalnych (apart.pl, sklepy producentów). Zwraca [(numer, marka)]."""
    strona = BeautifulSoup(html, "lxml")
    wynik = []
    numer = re.search(r"kod producenta:?\s*\|\s*([^|]{3,40}?)\s*\|", strona.get_text("|", strip=True), re.I)
    tekst_html = html.decode("utf-8", "replace") if isinstance(html, bytes) else html
    marka = re.search(r'"brand"\s*:\s*\{[^}]*"name"\s*:\s*"([^"]+)"', tekst_html)
    marka = marka[1] if marka else ""
    if numer:
        wynik.append((numer[1], marka))
    bloki = []
    for skrypt in strona.find_all("script", type="application/ld+json"):
        try:
            bloki.append(json.loads(skrypt.string or "", strict=False))
        except ValueError:
            continue
    produkty = list(znajdz_produkty(scal_po_id(bloki)))
    if len(produkty) == 1:
        oferty = [o for o in jako_lista(produkty[0].get("offers")) if isinstance(o, dict)]
        oferty += [o for a in oferty for o in jako_lista(a.get("offers")) if isinstance(o, dict)]   # AggregateOffer
        for zrodlo, pola in [(produkty[0], ("mpn", "sku", "model"))] + [(o, ("mpn", "sku")) for o in oferty]:
            for pole in pola:       # sklepy na Shopify podają numer często tylko w ofertach
                for wartosc in jako_lista(zrodlo.get(pole)):
                    if isinstance(wartosc, str) and len(uprosc(wartosc)) >= 3 and (wartosc, marka) not in wynik:
                        wynik.append((wartosc, marka))
    return wynik


def slugi_marek(warianty):
    """Nazwy marek w postaci z adresów stron: grand-seiko, grandseiko, frederique-constant..."""
    slugi = set()
    for w in warianty:
        slowa = re.findall(r"[a-z0-9]+", baza.uprosc_litery(w["producent"]).lower())
        if slowa:
            slugi |= {"-".join(slowa), "".join(slowa), "_".join(slowa)}
    return slugi


# --- sposób 1: strony produktów ----------------------------------------------------

def przygotuj_strony(ceny, sklep, szukacz, klucze, slugi):
    """Wpisuje do ceny.db strony produktów z mapy sklepu: z numerem wariantu w adresie albo (sklepy "na stronie")
    wszystkie strony zegarków marek z listy. Zwraca liczbę stron."""
    adresy = list(dict.fromkeys(a.split("#")[0] for _, a in szukacz._z_mapy(sklep)
                                if not AKCESORIA.search(a) and not baza.POMIJANE.search(a) and domena(a) == sklep["domena"]))
    if sklep["na_stronie"]:
        if not sklep["marki"]:          # sklep z wieloma markami: tylko strony marek z listy
            adresy = [a for a in adresy if any(s in a.lower() for s in slugi)]
        strony = [(a, "") for a in adresy]
    else:
        strony = [(a, k) for a, k in ((a, klucz_z_adresu(a, klucze)) for a in adresy) if k]
    ceny.ustaw_strony(sklep["domena"], strony)
    return len(strony)


def kolejka(ceny, sklep, klucze):
    """Strony, na które przyszła pora: najpierw niesprawdzone (te, które ktoś teraz sprzedaje, na początku),
    potem od najstarszego odczytu. Strony spoza listy wariantów są pomijane."""
    w_sprzedazy = {klucze.glowny.get(k) for k, in ceny.pytaj("SELECT DISTINCT klucz FROM oferty WHERE stan IN (?, ?)",
                                                             DOSTEPNY, NIEZNANA)}
    teraz, wynik = time.time(), []
    for link, klucz, stan, kiedy in ceny.pytaj("SELECT link, klucz, stan, kiedy FROM oferty WHERE sklep = ?", sklep["domena"]):
        if klucz in klucze:
            odstep = ODSTEP.get(stan, 20)
        elif sklep["na_stronie"] and not klucz:
            odstep = 0 if kiedy == 0 else ODSTEP_BEZ_NUMERU
        else:
            continue
        if teraz - kiedy >= odstep * 3600:
            wynik.append((kiedy, klucze.glowny.get(klucz) not in w_sprzedazy, link, klucz))
    return [(link, klucz) for _, _, link, klucz in sorted(wynik)]


def sprawdz_strony(ceny, sklep, klucze, slugi, koniec, z_mapy=True):
    """Sprawdza strony produktów jednego sklepu do końca kolejki, czasu albo przerwania.
    z_mapy=False: strony są już w ceny.db (sklepy z LISTY_TYLKO_LINKI dostają je z list)."""
    nazwa, pobieracz = sklep["domena"], Pobieracz()
    POSTEP.dodaj(nazwa, 1, 60)
    POSTEP.opisz(nazwa, "szukam stron zegarków w mapie sklepu" if z_mapy else "strony produktów z list sklepu")
    if limit_wyczerpany(nazwa):         # limit zużyty już w etapie 1 (śledzone zegarki)
        POSTEP.zakoncz(nazwa, "limit zapytań, reszta następnym razem")
        return ""
    try:
        if z_mapy:
            przygotuj_strony(ceny, sklep, Szukacz(pobieracz), klucze, slugi)
        opoznienie = max(przerwa_sklepu(sklep["strona"]), pobieracz.robots(sklep["strona"]).opoznienie)
    except (ValueError, requests.RequestException) as blad:
        POSTEP.zakoncz(nazwa, "nie umiem tu szukać")
        return f"nie umiem sprawdzić stron produktów: {blad}"
    do_sprawdzenia = kolejka(ceny, sklep, klucze)
    POSTEP.dodaj(nazwa, len(do_sprawdzenia), opoznienie + 0.7, limit=koniec)
    bledy_sieci, powod = 0, ""
    przeczytane = bez_numeru = 0       # sklepy "na stronie": strony, na których nie było żadnego numeru
    for link, klucz in do_sprawdzenia:
        if baza.PRZERWIJ.is_set() or time.time() >= koniec:
            powod = "przerwane, reszta następnym razem"
            break
        POSTEP.krok(nazwa)
        cena, stan, uwagi = None, BLAD, ""
        poprzedni = klucz           # wariant, którego stroną był ten link przy poprzednim odczycie
        try:
            if not pobieracz.robots(link).wolno(link):
                continue
            odp = pobieracz.pobierz(link)
            bledy_sieci = 0
            if sklep["na_stronie"]:
                numery = numery_ze_strony(odp.content)
                znane = [k for k in (klucze.z_numeru(n, m) for n, m in numery) if k]
                klucz = znane[0] if znane else baza.klucz_modelu(*numery[0]) if numery else ""
                przeczytane += 1
                if not numery:
                    bez_numeru += 1
                    klucz = klucz_z_adresu(link, klucze)    # strona bez numeru, ale numer jest w adresie
                    if klucz:
                        cena, stan, uwagi = odczytaj_strone(
                            odp.content, klucze.numer_w_adresie(klucze.glowny[klucz], link), odp.url)
                if klucz not in klucze and poprzedni in klucze:
                    # Strona wariantu z listy nie ma już jego numeru (np. zegarek zdjęty ze sprzedaży). Zapis pod
                    # starym numerem: Historia dostaje wiersz, a stara cena przestaje się liczyć. Bez tego oferta
                    # znikała po cichu - Excel jej nie liczył, a Historia pamiętała ją jako dostępną
                    # (22.12.2026: wkruk.pl, Seiko SNE575P1 za 2090 zł).
                    stan, klucz = NIEAKTUALNY, poprzedni
                    uwagi = (f"na stronie jest teraz inny zegarek ({numery[0][0]})" if numery
                             else "na stronie nie ma już numeru modelu") + " - sprawdź ręcznie"
                elif klucz not in klucze:       # strona innego zegarka albo bez numeru: cena niepotrzebna
                    ceny.zapisz([{"link": link, "sklep": nazwa, "klucz": klucz, "cena": None, "stan": NIEZNANA,
                                  "kiedy": time.time()}])
                    continue
                elif numery:
                    cena, stan, uwagi = odczytaj_strone(odp.content, "", odp.url)
            else:
                cena, stan, uwagi = odczytaj_strone(odp.content, klucze.numer_w_adresie(klucze.glowny[klucz], link), odp.url)
        except LimitZapytan:            # nasz własny limit (TEMPO_SKLEPOW): strona zostaje w kolejce na jutro
            powod = "limit zapytań, reszta następnym razem"
            break
        except SklepOdmawia as blad:
            print(f"  !! {nazwa}: {blad}", flush=True)
            ceny.zanotuj_blad(link, nazwa, klucz, str(blad))
            powod = "sklep zablokował skrypt"
            break
        except LinkNieaktualny as blad:
            stan, uwagi = NIEAKTUALNY, str(blad)
        except ValueError as blad:          # strona bez ceny
            uwagi = str(blad)
        except requests.RequestException as blad:
            uwagi = f"błąd połączenia ({type(blad).__name__})"
            bledy_sieci += 1
            if blad.response is None:       # brak odpowiedzi: strona zostaje w kolejce
                ceny.zanotuj_blad(link, nazwa, klucz, uwagi)
            if bledy_sieci == MAKS_BLEDOW_SIECI:
                print(f"  !! {nazwa}: {MAKS_BLEDOW_SIECI} błędów połączenia z rzędu ({type(blad).__name__}), kończę", flush=True)
                powod = "błędy połączenia, reszta następnym razem"
                break
            if blad.response is None:
                continue
        ceny.zapisz([{"link": link, "sklep": nazwa, "klucz": klucz, "cena": cena, "stan": stan, "kiedy": time.time(),
                      "uwagi": uwagi}])
    POSTEP.zakoncz(nazwa, powod)
    if przeczytane >= 10 and bez_numeru == przeczytane:
        return (f"na żadnej z {przeczytane} stron nie znalazłem numeru modelu - "
                "możliwe, że sklep zmienił stronę albo pokazuje automatom inną stronę")
    return ""


# --- sposób 2: listy kategorii ---------------------------------------------------

def sprawdz_listy(ceny, domeny, klucze):
    """Pobiera listy sklepów i zapisuje ceny (w sklepach z LISTY_TYLKO_LINKI tylko linki wariantów). Zwraca błędy."""
    bledy = {d: b for d, b in zip(domeny, ThreadPoolExecutor(len(domeny)).map(baza.pobierz_sklep, domeny))}
    POSTEP.dodaj("odczyt list i Excel", 1, baza.CZAS_ODCZYTU)
    POSTEP.opisz("odczyt list i Excel", "ok. 3 min")
    wszystkie = baza.czytaj_wszystko(domeny)
    zegarki = [w for w in baza.tylko_zegarki(wszystkie) if w["klucz"] in klucze]     # tylko warianty z listy
    ceny.zapisz([w for w in zegarki if w["sklep"] not in LISTY_TYLKO_LINKI])
    for sklep in set(domeny) & set(LISTY_TYLKO_LINKI):
        ceny.dodaj_strony(sklep, [(w["link"], w["klucz"]) for w in zegarki if w["sklep"] == sklep])
    for sklep in domeny:
        czasy = [w["kiedy"] for w in wszystkie if w["sklep"] == sklep]
        zniknely = (ceny.oznacz_znikniete(sklep, min(czasy))
                    if czasy and not bledy[sklep] and sklep not in LISTY_TYLKO_LINKI else 0)
        print(f"  {sklep}: {len({w['link'] for w in wszystkie if w['sklep'] == sklep})} zegarków na listach"
              + (f", {zniknely} zniknęło od ostatniego razu" if zniknely else ""), flush=True)
        if czasy and not bledy[sklep]:
            baza.usun_strony([sklep])       # niekompletne zostają, żeby dało się wznowić
    return [b for lista in bledy.values() for b in lista]


# --- całość ------------------------------------------------------------------

def sprawdz_wszystko(ceny, sklepy, minuty=None):
    """Sprawdza ceny wszystkich wariantów w podanych sklepach i zapisuje je w Excelu."""
    zablokowane = odmowy()
    for d in zablokowane:
        if any(s["domena"] == d for s in sklepy):
            print(f"  !! pomijam {d}: {zablokowane[d]}")
    czynne = [s for s in sklepy if s["domena"] not in zablokowane]
    z_list = [s["domena"] for s in czynne if s["domena"] in LISTY_ZAMIAST_STRON and s["domena"] in baza.LISTY]
    ze_stron = [s for s in czynne if s["domena"] not in z_list]
    skoroszyt = load_workbook(PLIK, read_only=True)
    warianty = wczytaj_warianty(skoroszyt)
    skoroszyt.close()
    klucze, slugi = Klucze(warianty), slugi_marek(warianty)
    koniec = time.time() + minuty * 60 if minuty is not None else float("inf")
    baza.PRZERWIJ.clear()
    print(f"\nSprawdzam {len(warianty)} wariantów w {len(czynne)} sklepach. Ctrl+C przerywa i zapisuje to, co już jest.",
          flush=True)

    bledy = []
    with POSTEP.etap("Etap 2 z 2"), ThreadPoolExecutor(len(czynne) + 1) as watki:
        listy = watki.submit(sprawdz_listy, ceny, z_list, klucze) if z_list else None
        strony = {s["domena"]: watki.submit(sprawdz_strony, ceny, s, klucze, slugi, koniec) for s in ze_stron}
        try:
            if listy:
                czekaj([listy])
                bledy += listy.result()
                for s in czynne:            # strony produktów z list: dopiero gdy listy są odczytane
                    if s["domena"] in z_list and s["domena"] in LISTY_TYLKO_LINKI:
                        strony[s["domena"]] = watki.submit(sprawdz_strony, ceny, s, klucze, slugi, koniec, False)
                if not all(w.done() for w in strony.values()):
                    zapisz_do_excela(ceny, czekaj=0)        # przy otwartym pliku nie wstrzymujemy sprawdzania
                POSTEP.zakoncz("odczyt list i Excel")
            czekaj(strony.values())
        except KeyboardInterrupt:
            print("\nPrzerywam - kończę rozpoczęte strony i zapisuję.", flush=True)
            baza.PRZERWIJ.set()
            if listy:
                bledy += listy.result()
    bledy += [f"{d}: {w.result()}" for d, w in strony.items() if w.result()]
    for blad in bledy:
        print(f"  !! {blad}")
    zapisz_do_excela(ceny)


def czekaj(zadania):
    while not all(z.done() for z in zadania):       # krótkie kroki, żeby Ctrl+C działało od razu
        time.sleep(0.5)


# --- Excel -----------------------------------------------------------------

def zapisz_do_excela(ceny, skoroszyt=None, czekaj=CZEKAJ_NA_EXCEL):
    """Przepisuje odczyty z ceny.db do arkusza Historia i przelicza arkusze Warianty, Zegarki i Sklepy.
    Gdy plik jest otwarty w Excelu, czeka na jego zamknięcie najwyżej `czekaj` minut (0: nie czeka)."""
    if not poczekaj_na_plik(czekaj):
        if czekaj > 0:
            print(f"!! {PLIK.name} jest otwarty w Excelu. Ceny są zapamiętane - zamknij plik i uruchom: "
                  "python porownaj_zegarki.py --zapisz", flush=True)
            ZAPIS["wynik"] = "Excel otwarty, nie zapisano"
        else:
            print(f"  {PLIK.name} jest otwarty w Excelu - wyniki zapiszę na końcu.", flush=True)
        return False
    if skoroszyt is None or getattr(skoroszyt, "wczytany", None) != PLIK.stat().st_mtime:
        skoroszyt = wczytaj_skoroszyt()     # plik zmieniony od wczytania (np. w Excelu): nie nadpisujemy zmian
    ostatni_nr, ile, ile_odczytow, ile_wierszy = uzupelnij_arkusze(skoroszyt, ceny)
    uporzadkuj_widoki(skoroszyt)
    try:
        skoroszyt.save(PLIK)
    except PermissionError:
        print(f"!! {PLIK.name} jest otwarty w Excelu. Ceny są zapamiętane - zamknij plik i uruchom: "
              "python porownaj_zegarki.py --zapisz", flush=True)
        ZAPIS["wynik"] = "Excel otwarty, nie zapisano"
        return False
    skoroszyt.wczytany = PLIK.stat().st_mtime
    ceny.usun_przepisane(ostatni_nr)        # dopiero gdy są już w zapisanym pliku
    ZAPIS["odczytow"] += ile_odczytow
    ZAPIS["wynik"] = f"zapisano, {ile} modeli do kupienia"
    print(f"Zapisano {PLIK.name}: {ile_odczytow} nowych odczytów w arkuszu Historia (nowych wierszy: {ile_wierszy}), "
          f"{ile} zegarków z listy da się teraz kupić.", flush=True)
    return True


def uporzadkuj_widoki(skoroszyt):
    """Każde ustawienie freeze_panes w openpyxl dopisuje zaznaczenia do widoku arkusza. Po kilku zapisach
    Excel uznaje plik za uszkodzony, więc przed zapisem widok jest układany od nowa: jedno zaznaczenie
    i te same zamrożone wiersze i kolumny."""
    for arkusz in skoroszyt.worksheets:
        zamrozone = arkusz.freeze_panes
        arkusz.sheet_view.pane = None
        arkusz.sheet_view.selection = [Selection(activeCell="A1", sqref="A1")]
        arkusz.freeze_panes = zamrozone


def uzupelnij_arkusze(skoroszyt, ceny):
    """Zwraca (numer ostatniego przepisanego odczytu, liczba zegarków do kupienia, liczba przepisanych odczytów,
    liczba nowych wierszy Historii)."""
    warianty = wczytaj_warianty(skoroszyt)
    klucze = Klucze(warianty)
    ostatni_nr, odczyty, wiersze = przepisz_odczyty(skoroszyt, ceny, klucze)
    podsumowanie = podsumuj_historie(skoroszyt, ceny, klucze)
    teraz = uzupelnij_warianty(skoroszyt, ceny, podsumowanie, klucze)
    ile = uzupelnij_zegarki(skoroszyt, podsumowanie, teraz, warianty)
    return ostatni_nr, ile, odczyty, wiersze


def jako_minuta(kiedy):
    return datetime.fromtimestamp(kiedy).replace(second=0, microsecond=0)


def przepisz_odczyty(skoroszyt, ceny, klucze):
    """Przepisuje do Historii odczyty z ceny.db. Odczyt z tą samą ceną, dostępnością i uwagami co poprzedni
    tej samej strony wydłuża jego wiersz (Do, Sprawdzeń), inny zaczyna nowy. Odczyty zegarków spoza arkusza
    Warianty (np. z list zegarowni) są pomijane.
    Zwraca (numer ostatniego odczytu, liczba odczytów, liczba nowych wierszy)."""
    odczyty = ceny.pytaj("SELECT nr, link, sklep, klucz, cena, stan, kiedy, uwagi, producent, model, nazwa "
                         "FROM do_historii ORDER BY kiedy, nr")
    if not odczyty:
        return 0, 0, 0
    ostatnie = {}
    for w in wczytaj_historie(skoroszyt):
        ostatnie[klucz_okresu(w)] = w
    nowe, zmienione, przepisane = [], {}, 0
    for _, link, sklep, klucz, cena, stan, kiedy, uwagi, *opis in odczyty:
        glowny = klucze.glowny.get(klucz)
        if glowny:
            w = klucze.opis[glowny]
            producent, model, nazwa = w["producent"], w["model"], w["nazwa"]
        elif opis[1] and klucze.glowny.get(baza.klucz_modelu(opis[1], opis[0] or "")):
            producent, model, nazwa = opis
        else:
            continue
        odczyt = {"data": jako_minuta(kiedy), "producent": producent, "model": model, "nazwa": nazwa, "sklep": sklep,
                  "cena": cena, "stan": stan, "link": link, "uwagi": tekst(uwagi)}
        wynik = dolacz_odczyt(ostatnie, odczyt)
        if wynik == JUZ_JEST:
            continue
        przepisane += 1
        if wynik == NOWY:
            nowe.append(odczyt)
        elif "miejsce" in wynik:
            zmienione[id(wynik)] = wynik
    for w in zmienione.values():
        arkusz, r = w["miejsce"]
        k = kolumny(arkusz, POLA_HISTORII)
        arkusz.cell(r, k["Do"], w["do"]).number_format = FORMAT_DATY
        arkusz.cell(r, k["Sprawdzeń"], w["ile"])
    dopisz_historie(skoroszyt, nowe)
    return max(o[0] for o in odczyty), przepisane, len(nowe)


JUZ_JEST, NOWY = "już jest", "nowy"


def klucz_okresu(w):
    """Błędy mają osobne wiersze, żeby nie przerywały okresu tej samej ceny."""
    return w["link"], w["model"], w["nazwa"], w["stan"] == BLAD


def dolacz_odczyt(ostatnie, odczyt):
    """ostatnie: klucz_okresu -> ostatni wiersz tej strony. Zwraca JUZ_JEST, NOWY albo wydłużony wiersz."""
    klucz = klucz_okresu(odczyt)
    w = ostatnie.get(klucz)
    if w and isinstance(w["do"], datetime) and odczyt["data"] <= w["do"]:
        return JUZ_JEST         # gdy poprzednim razem skrypt zakończył się tuż po zapisie pliku
    if (w and w["stan"] == odczyt["stan"] and w["uwagi"] == odczyt["uwagi"]
            and (w["cena"] == odczyt["cena"] or w["cena"] and odczyt["cena"] and abs(w["cena"] - odczyt["cena"]) < 0.01)):
        w["do"], w["ile"] = odczyt["data"], w["ile"] + 1
        return w
    odczyt.update(do=odczyt["data"], ile=1)
    ostatnie[klucz] = odczyt
    return NOWY


class Podsumowanie:
    """Ceny jednego wariantu z arkusza Historia. Średnia i najwyższa liczą każde sprawdzenie z ceną (także BRAK),
    a najniższa tylko oferty, które dało się kupić."""

    def __init__(self):
        self.suma, self.ile, self.najwyzsza, self.najnizsza = 0.0, 0, None, None

    def dodaj(self, w):
        self.suma, self.ile = self.suma + w["cena"] * w["ile"], self.ile + w["ile"]
        self.najwyzsza = max(self.najwyzsza or 0, w["cena"])
        if w["stan"] in (DOSTEPNY, NIEZNANA):
            oferta = (w["cena"], str(w["data"]), w["sklep"])        # przy równej cenie: wcześniejsza
            self.najnizsza = min(self.najnizsza or oferta, oferta)

    @property
    def srednia(self):
        return round(self.suma / self.ile, 2) if self.ile else None

    def opis_najnizszej(self):
        return f"{self.najnizsza[2]}, {self.najnizsza[1][:10]}" if self.najnizsza else None


def podsumuj_historie(skoroszyt, ceny, klucze):
    """klucz wariantu -> Podsumowanie. Wiersz zapisany innym numerem albo wspólnym początkiem numeru
    (dawny śledzony Bambino RA-AC0M03S) liczy się wariantowi ze strony sklepu (RA-AC0M03S10B)."""
    wynik, klucze_opisu = {}, {}
    klucz_linku = dict(ceny.pytaj("SELECT link, klucz FROM oferty WHERE klucz != '' AND klucz NOT LIKE 'nazwa:%'"))
    for w in wczytaj_historie(skoroszyt):
        if w["cena"]:
            opis = w["producent"], w["model"], w["nazwa"]
            if opis not in klucze_opisu:
                klucze_opisu[opis] = klucz_wiersza(*opis)
            for klucz in {klucze_opisu[opis], klucz_linku.get(w["link"], klucze_opisu[opis])}:
                glowny = klucze.glowny.get(klucz)
                if glowny:
                    wynik.setdefault(glowny, Podsumowanie()).dodaj(w)
    return wynik


def uzupelnij_warianty(skoroszyt, ceny, podsumowanie, klucze):
    """Wpisuje do arkusza Warianty cenę w każdym sklepie, najniższą cenę teraz oraz najniższą i średnią w historii.
    Własne kolumny użytkownika i kolejność wierszy zostają. Zwraca: klucz wariantu -> najtańsza oferta teraz
    (cena, stan, sklep, link, kiedy, ceny w innych sklepach), także dla wariantów bez oferty (cena None)."""
    ark_s = skoroszyt[SKLEPY]
    ks = kolumny(ark_s, KOL_SKLEPY)
    sklepy = wczytaj_sklepy(ark_s, ks)
    nazwy = [s["domena"] for s in sklepy]
    najstarsza = time.time() - CENA_WAZNA_DNI * 86400

    oferty = {}
    for link, sklep, klucz, cena, stan, kiedy in ceny.pytaj("SELECT link, sklep, klucz, cena, stan, kiedy FROM oferty"):
        glowny = klucze.glowny.get(klucz)
        if glowny and sklep in nazwy:
            if stan in (DOSTEPNY, NIEZNANA) and kiedy < najstarsza:
                stan = NIESPRAWDZONY
            oferty.setdefault(glowny, {}).setdefault(sklep, []).append((cena, stan, kiedy, link))

    arkusz = skoroszyt[WARIANTY]
    k = kolumny(arkusz, KOL_WARIANTY + KOLUMNY_CEN + nazwy)
    teraz = {}
    for w in wczytaj_warianty(skoroszyt):
        r = w["wiersz"]

        def wpisz(kolumna, wartosc, format_liczby=None):
            komorka = arkusz.cell(r, k[kolumna])
            komorka.value = wartosc
            if format_liczby:
                komorka.number_format = format_liczby

        klucz = klucz_wariantu(w)
        w_sklepach = oferty.get(klucz, {})
        do_kupienia, w_sklepie = [], {}
        for nazwa in nazwy:
            lista = w_sklepach.get(nazwa, [])
            dostepne = [o for o in lista if o[1] in (DOSTEPNY, NIEZNANA) and o[0]]
            do_kupienia += [(o[0], o[1] != DOSTEPNY, nazwy.index(nazwa), *o[1:]) for o in dostepne]
            if dostepne:
                w_sklepie[nazwa] = min(dostepne)[0]
            stany = {o[1] for o in lista}
            wpisz(nazwa, min(dostepne)[0] if dostepne else BRAK if BRAK in stany else
                  NIESPRAWDZONY if stany & {NIESPRAWDZONY, BLAD} else None, FORMAT_CENY)

        z_historii = podsumowanie.get(klucz, Podsumowanie())
        srednia = z_historii.srednia
        wpisz("Najniższa cena w historii", z_historii.najnizsza[0] if z_historii.najnizsza else None, FORMAT_CENY)
        wpisz("Najniższa w historii: sklep i data", z_historii.opis_najnizszej())
        wpisz("Średnia cena w historii", srednia, FORMAT_CENY)
        wpisz("Liczba sklepów", sum(any(o[1] in (DOSTEPNY, NIEZNANA, BRAK) for o in lista) for lista in w_sklepach.values())
              or None)
        regularna = jako_cena(arkusz.cell(r, k["Cena regularna"]).value) or 0
        teraz[klucz] = {"cena": None, "regularna": regularna or None, "stan": BRAK if w_sklepach else None}
        if not do_kupienia:
            for nazwa in ("Najniższa cena teraz", "Rabat", "Najtańszy sklep", "Najniższa teraz jako % średniej",
                          "Link", "Data odczytu"):
                wpisz(nazwa, None)
            wpisz("Dostępność", BRAK if w_sklepach else None)
            continue
        cena, _, nr_sklepu, stan, kiedy, adres = min(do_kupienia)      # przy równej cenie: dostępny, potem kolejność z arkusza Sklepy
        regularna = max(regularna, cena)
        wpisz("Cena regularna", regularna, FORMAT_CENY)
        wpisz("Najniższa cena teraz", cena, FORMAT_CENY)
        wpisz("Rabat", round(1 - cena / regularna, 3), "0%")
        wpisz("Najtańszy sklep", nazwy[nr_sklepu])
        wpisz("Dostępność", stan)
        wpisz("Najniższa teraz jako % średniej", round(cena / srednia, 4) if srednia else None, FORMAT_PROCENT)
        wpisz("Link", f'=HYPERLINK("{adres}")')
        wpisz("Data odczytu", jako_minuta(kiedy), FORMAT_DATY)
        teraz[klucz] = {"cena": cena, "regularna": regularna, "stan": stan, "sklep": nazwy[nr_sklepu], "link": adres,
                        "kiedy": jako_minuta(kiedy),
                        "inne": [c for s, c in w_sklepie.items() if s != nazwy[nr_sklepu]]}
    arkusz.auto_filter.ref = arkusz.dimensions
    opisz_sklepy(ark_s, ks, sklepy, ceny, klucze)
    return teraz


def uzupelnij_zegarki(skoroszyt, podsumowanie, teraz, warianty):
    """Arkusz Zegarki: każdy model z najtańszym dziś wariantem i opinią, czy jest wart tej ceny. Rodzina z arkusza
    Warianty, której nie ma w Zegarkach, dostaje nowy wiersz na końcu. Własne kolumny i kolejność wierszy zostają.
    Zwraca liczbę modeli, które da się teraz kupić."""
    arkusz = skoroszyt[ZEGARKI]
    k = kolumny(arkusz, KOL_ZEGARKI)
    po_rodzinie = {}
    for w in warianty:
        po_rodzinie.setdefault(klucz_rodziny(w["rodzina"]), []).append(w)
    wiersze = {}
    for r in range(2, arkusz.max_row + 1):
        marka, model = (tekst(arkusz.cell(r, k[n]).value) for n in ("Marka", "Model"))
        if marka or model:
            wiersze.setdefault(klucz_rodziny(marka, model), r)
    r = arkusz.max_row
    for rodzina, lista in po_rodzinie.items():
        if rodzina and rodzina not in wiersze:
            r += 1
            producent, nazwa = lista[0]["producent"], lista[0]["rodzina"]
            if nazwa.lower().startswith(producent.lower() + " "):
                nazwa = nazwa[len(producent) + 1:]
            arkusz.cell(r, k["Marka"], producent)
            arkusz.cell(r, k["Model"], nazwa)
            wiersze[rodzina] = r

    zegarki, dostepnych = [], 0
    for rodzina, r in wiersze.items():
        def wpisz(kolumna, wartosc, format_liczby=None):
            komorka = arkusz.cell(r, k[kolumna])
            komorka.value = wartosc
            if format_liczby:
                komorka.number_format = format_liczby

        lista = po_rodzinie.get(rodzina, [])
        oferty = [(teraz[klucz_wariantu(w)], w) for w in lista if teraz.get(klucz_wariantu(w), {}).get("cena")]
        najlepsza = min(oferty, key=lambda o: (o[0]["cena"], o[0]["stan"] != DOSTEPNY), default=None)
        rekordy = [(podsumowanie[klucz_wariantu(w)].najnizsza, w) for w in lista
                   if klucz_wariantu(w) in podsumowanie and podsumowanie[klucz_wariantu(w)].najnizsza]
        rekord = min(rekordy, key=lambda x: x[0], default=None)
        wpisz("Wariantów", len(lista) or None)
        wpisz("Najniższa cena w historii", rekord[0][0] if rekord else None, FORMAT_CENY)
        wpisz("Najniższa w historii: wariant, sklep i data",
              f"{rekord[1]['model'] or rekord[1]['nazwa']}, {rekord[0][2]}, {rekord[0][1][:10]}" if rekord else None)
        if najlepsza:
            dostepnych += 1
            o, w = najlepsza
            srednia = podsumowanie.get(klucz_wariantu(w), Podsumowanie()).srednia
            wpisz("Najniższa cena teraz", o["cena"], FORMAT_CENY)
            wpisz("Wariant (numer)", " ".join(filter(None, [w["model"], f"({w['nazwa']})" if w["nazwa"] else ""])))
            wpisz("Sklep", o["sklep"])
            wpisz("Dostępność", o["stan"])
            wpisz_link(arkusz.cell(r, k["Link"]), o["link"])
            wpisz("Ostatnie sprawdzenie", o["kiedy"], FORMAT_DATY)
            wpisz("Średnia cena w historii", srednia, FORMAT_CENY)
            wpisz("Najniższa teraz jako % średniej", round(o["cena"] / srednia, 4) if srednia else None, FORMAT_PROCENT)
            wpisz("Status", "sklep nie podaje dostępności - potwierdź" if o["stan"] == NIEZNANA else "OK")
        else:
            for nazwa in ("Najniższa cena teraz", "Wariant (numer)", "Sklep", "Dostępność", "Ostatnie sprawdzenie",
                          "Średnia cena w historii", "Najniższa teraz jako % średniej"):
                wpisz(nazwa, None)
            wpisz_link(arkusz.cell(r, k["Link"]), None)
            sprawdzone = [teraz.get(klucz_wariantu(w), {}).get("stan") for w in lista]
            wpisz("Status", "brak wariantów - dopisz numery w arkuszu Warianty" if not lista else
                  "nigdzie niedostępny" if BRAK in sprawdzone else "nie znaleziono w sklepach z arkusza Sklepy")
        o, w = najlepsza if najlepsza else ({}, None)
        zegarki.append({
            "wiersz": r, "producent": tekst(arkusz.cell(r, k["Marka"]).value),
            "model": w["model"] if w else "", "nazwa": tekst(arkusz.cell(r, k["Model"]).value),
            "cena": o.get("cena"),
            "rekord": podsumowanie[klucz_wariantu(w)].najnizsza[0]
            if w and klucz_wariantu(w) in podsumowanie and podsumowanie[klucz_wariantu(w)].najnizsza else None,
            "regularna": jako_cena(arkusz.cell(r, k["Cena regularna"]).value) or o.get("regularna"),
            "mechanizm": opinie.mechanizm_z_opisu(tekst(arkusz.cell(r, k["Mechanizm"]).value)),
            "inne": o.get("inne", []), "stan": o.get("stan"), "kiedy": o.get("kiedy")})

    typowe = opinie.typowe_ceny(zegarki)
    kolory = {ocena: PatternFill("solid", fgColor=kolor) for ocena, kolor in opinie.KOLORY.items()}
    zwykla, wyrozniona = Font(name="Calibri", size=11), Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for z in zegarki:
        ocena, powody = opinie.ocen(z, typowe)
        komorka = arkusz.cell(z["wiersz"], k[OPINIA])
        komorka.value = f"{ocena}: {powody}"
        komorka.fill = kolory.get(ocena, PatternFill())
        komorka.font = wyrozniona if ocena == opinie.SUPER else zwykla
    arkusz.auto_filter.ref = arkusz.dimensions
    return dostepnych


def opisz_sklepy(arkusz, k, sklepy, ceny, klucze):
    """Kolumna "Jak skrypt szuka" w arkuszu Sklepy: ile stron wariantów zna i ile z nich ma cenę."""
    zablokowane = odmowy()
    for sklep in sklepy:
        strony = [(klucz, cena, kiedy) for klucz, cena, kiedy in
                  ceny.pytaj("SELECT klucz, cena, kiedy FROM oferty WHERE sklep = ?", sklep["domena"]) if klucz in klucze]
        if not strony:
            continue
        ostatnio = max(s[2] for s in strony)
        z_cena = len({klucze.glowny[s[0]] for s in strony if s[1]})
        data = f"{datetime.fromtimestamp(ostatnio):%Y-%m-%d %H:%M}" if ostatnio else "jeszcze nie sprawdzano"
        sposob = ("linki z list sklepu, ceny ze stron produktów" if sklep["domena"] in LISTY_TYLKO_LINKI
                  else "listy sklepu" if sklep["domena"] in LISTY_ZAMIAST_STRON else "strony produktów")
        opis = f"{sposob}: {len(strony)} stron wariantów z listy, {z_cena} wariantów z ceną; ostatnio {data}"
        if sklep["na_stronie"]:
            bez = ceny.pytaj("SELECT count(*) FROM oferty WHERE sklep = ? AND kiedy = 0", sklep["domena"])[0][0]
            if bez:
                opis += f"; {bez} stron jeszcze nie przeczytanych (numer modelu jest tylko na stronie)"
        if sklep["domena"] in zablokowane:
            opis += f"; {zablokowane[sklep['domena']]}"
        arkusz.cell(sklep["wiersz"], k["Jak skrypt szuka"], opis)
