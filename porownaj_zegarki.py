#!/usr/bin/env python3
"""
Porównywarka cen zegarków - do użytku prywatnego.

Instalacja (raz):   pip install -r requirements.txt
Wszystko:           python porownaj_zegarki.py                (śledzone zegarki, potem wszystkie warianty)
Krócej:             python porownaj_zegarki.py --minuty 60    (strony produktów najwyżej 60 minut)
Tylko wybrane:      python porownaj_zegarki.py SUR309P1       (numer, nazwa wariantu albo rodziny, producent)
Sam zapis:          python porownaj_zegarki.py --zapisz       (zebrane ceny do Excela, bez internetu)

Sprawdzanie (szczegóły w ceny_bazy.py) można przerwać klawiszami Ctrl+C; następne uruchomienie zacznie
od stron, których jeszcze nie sprawdzono albo sprawdzono najdawniej.

Wyniki są w pliku historia_cen.xlsx:
  Zegarki   - zegarki z listy "Zegarki męskie do 2000 zł" (jeden wiersz to model, np. Tissot PRX 40 Powermatic 80)
              i dawni kandydaci. Skrypt dopisuje najniższą dzisiejszą cenę spośród wariantów modelu i opinię,
              czy jest jej wart (zasady w opinie.py). "tak" w kolumnie Śledzony: sprawdzany jako pierwszy.
  Warianty  - numery katalogowe każdego modelu (kolory, paski, bransolety) z ceną w każdym sklepie.
              Rodzina łączy wariant z wierszem arkusza Zegarki ("Marka Model"). Brakujący wariant dopisz
              w nowym wierszu (Rodzina, Producent, Model); inny zapis tego samego numeru w kolumnie Inne numery.
  Sklepy    - sklepy do przeszukania. Dopisz adres strony, żeby dodać sklep;
              wpisz "nie" w kolumnie Sprawdzać, żeby go pominąć. Opis kolumn w KOL_SKLEPY poniżej.
  Historia  - każde sprawdzenie każdego wariantu w każdym sklepie (także błędy). Kolejne sprawdzenia
              z tą samą ceną i dostępnością łączą się w jeden wiersz: Od, Do i liczba sprawdzeń. Z tego
              arkusza są liczone średnia (ważona liczbą sprawdzeń) i najniższa cena w historii.
              Gdy się zapełni, powstaje Historia 2 itd.

Strony produktów skrypt znajduje w mapie strony sklepu (sitemap), a gdy w kolumnie Wyszukiwarka jest adres -
w wyszukiwarce sklepu. Znalezione linki pamięta (arkusz Historia i ceny.db), więc szuka ich tylko raz. Gdy sklep
nie pozwala szukać (np. zegarownia.pl), link można dopisać ręcznie: nowy wiersz w Historii z Model i Link.
Ceny w innej walucie niż złoty są przeliczane po średnim kursie NBP (spoza UE: z doliczonym VAT 23%).
Odczyty są od razu w ceny.db, a do Excela trafiają na koniec. Gdy plik jest wtedy otwarty, skrypt czeka
na jego zamknięcie (CZEKAJ_NA_EXCEL minut). Gdy się nie doczeka, niczego nie tracisz: zamknij plik
i uruchom porownaj_zegarki.py --zapisz.

Każde uruchomienie zostawia ślad w folderze logi: jedna linia w przebiegi.txt (start, koniec, wynik)
i pełny tekst z okna w osobnym pliku (zostaje ZOSTAW_LOGOW ostatnich).
"""

import argparse
import gzip
import hashlib
from copy import copy
import html as html_tekst
import json
import re
import sys
import threading
import time
import traceback
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from urllib.parse import quote, unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup
try:    # certyfikaty z Windows: antywirus skanujący HTTPS (np. Avast) podpisuje strony własnym certyfikatem
    import truststore
    truststore.inject_into_ssl()
except ImportError:
    pass
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from postep import POSTEP

FOLDER = Path(__file__).resolve().parent
PLIK = FOLDER / "historia_cen.xlsx"
KATALOG_MAP = FOLDER / "mapy_sklepow"        # zapamiętane mapy stron sklepów
PLIK_ODMOW = FOLDER / "odmowy.json"          # sklepy, które zablokowały skrypt
PLIK_KURSOW = FOLDER / "kursy.json"          # ostatnie kursy walut z NBP

PRZERWA = 3              # sekundy między wejściami na ten sam sklep - nie zmniejszaj
ODMOWA_DNI = 2           # tak długo nie pytamy sklepu, który zablokował skrypt
# Sklepy, które wymagają ostrożniejszego tempa (przerwy można tu wydłużać, nigdy skracać poniżej PRZERWA).
# zegarek.net od 25.12.2026 po ok. 125 stronach przestaje na wiele godzin odpowiadać na połączenia z naszego
# adresu IP (wcześniej 213-238 stron dziennie przechodziło). Limit liczy wszystkie zapytania do sklepu
# w jednym uruchomieniu; reszta stron czeka do następnego dnia (kolejka zaczyna od najdawniej sprawdzonych).
TEMPO_SKLEPOW = {"zegarek.net": {"przerwa": 8, "limit": 110}}
# Shopify liczy zapytania z jednego adresu łącznie dla wszystkich swoich sklepów. Te sklepy idą wspólną kolejką
# od pierwszego zapytania (bez tego pierwsze zapytania szły naraz i 29.12.2026 trzy sklepy dały kod 429
# w tej samej minucie). Inne sklepy na Shopify skrypt rozpoznaje po nagłówkach odpowiedzi.
SKLEPY_SHOPIFY = {"timex.eu", "www.brew-watches.com", "brew-watches.com", "henryarcher.com", "alpinawatches.com",
                  "balticus-watches.com", "doxawatches.com"}
PRZERWA_SHOPIFY = 10     # sekundy między zapytaniami do wszystkich sklepów Shopify razem
MAKS_WIERSZY = 1_000_000 # arkusz Excela mieści 1 048 576 wierszy; potem zaczynamy nowy: Historia 2, Historia 3...
MAKS_WYBRANYCH = 100     # najwięcej wariantów sprawdzanych naraz z nazwy
CZEKAJ_NA_EXCEL = 60     # minuty: tyle skrypt czeka na zamknięcie pliku w Excelu, zanim zrezygnuje z zapisu
CO_ILE_SPRAWDZAC_PLIK = 15   # sekundy między sprawdzeniami, czy plik jest już zamknięty
KATALOG_LOGOW = FOLDER / "logi"   # zapis każdego uruchomienia (przebiegi.txt i pełny tekst z okna)
ZOSTAW_LOGOW = 30        # tyle ostatnich pełnych zapisów zostaje w folderze logi
MAPA_WAZNA_DNI = 30      # tak długo używamy zapamiętanej mapy strony, zanim pobierzemy nową
MAKS_MAP = 80            # najwięcej plików mapy z jednego sklepu
MAKS_LINKOW = 3          # najwięcej stron jednego modelu w jednym sklepie (np. warianty 10B i 30B)
CENA_MIN, CENA_MAX = 100, 20000   # ceny spoza zakresu traktujemy jako błąd odczytu
NAGLOWKI = {
    "User-Agent": "PorownywarkaZegarkow/1.0 (skrypt do uzytku prywatnego)",
    "Accept-Language": "pl-PL,pl;q=0.9",
}
ZAKAZANE_SKLEPY = ("ceneo.pl",)   # robots.txt Ceneo nie pozwala na pobieranie ofert
# Części map stron, w których nie ma produktów (kategorie, blog, zdjęcia itp.)
POMIN_MAPY = re.compile(r"categor|kategor|taxonom|blog|news|posts-post|posts-page|/page\.xml|producer|"
                        r"manufactur|brand|/marki|/cms|/info/|collection|guide|image|/tag|article|other|"
                        r"custom_links|feature_variants|users", re.I)
AKCESORIA = re.compile(r"pasek[-_]do|strap[-_]for|bransoleta[-_]do|czesc|koronka[-_]do|spare-links|/straps?-", re.I)

# Waluty: średni kurs NBP (tabela A). Zapas, gdy NBP nie odpowiada - przybliżony, z 12.2026.
NBP = "https://api.nbp.pl/api/exchangerates/tables/A/?format=json"
KURSY_ZAPAS = {"EUR": 4.25, "USD": 3.65, "CHF": 4.55, "GBP": 4.90, "DKK": 0.57, "SEK": 0.39, "CZK": 0.17}
SPOZA_UE = {"USD", "CHF", "GBP"}     # przy imporcie dochodzi VAT (i czasem cło), sklepy podają cenę bez niego
VAT = 0.23

DOSTEPNY, BRAK, NIEZNANA = "dostępny", "BRAK", "nie podano"
BLAD, NIEAKTUALNY = "błąd", "link nieaktualny"

# Komunikaty sklepów, używane tylko gdy kod strony nie podaje dostępności
KOMUNIKATY_BRAKU = (
    "wybrany produkt nie jest dostępny", "chwilowo niedostępny", "produkt niedostępny",
    "brak w magazynie", "obecnie brak na stanie", "brak towaru",
)

# Arkusze i kolumny pliku Excel (kolejność kolumn można zmienić w Excelu - skrypt szuka po nagłówkach)
ZEGARKI, WARIANTY, SKLEPY, HISTORIA = "Zegarki", "Warianty", "Sklepy", "Historia"
KOL_UZYTKOWNIKA = ["Marka", "Model", "Cena regularna", "Ocena (1–5)", "Werdykt w cenie regularnej", "Styl", "Mechanizm",
                   "Średnica (mm)", "Źródło ceny", "Dlaczego warto / uwagi"]      # z pliku "Zegarki męskie do 2000 zł"
KOL_ZEGARKI = KOL_UZYTKOWNIKA + [
    "Najniższa cena teraz", "Wariant (numer)", "Sklep", "Dostępność", "Link", "Ostatnie sprawdzenie",
    "Najniższa cena w historii", "Najniższa w historii: wariant, sklep i data", "Średnia cena w historii",
    "Najniższa teraz jako % średniej", "Wariantów", "Status", "Opinia: czy wart tej ceny", "Śledzony"]
OPINIA, SLEDZONY = KOL_ZEGARKI[-2:]
KOL_WARIANTY = ["Rodzina", "Producent", "Model", "Inne numery", "Nazwa", "Cena regularna", "Najniższa cena teraz", "Rabat",
                "Najtańszy sklep", "Dostępność", "Liczba sklepów", "Link", "Data odczytu", "Uwagi"]
# Mapa strony: adresy map (oddzielone spacją), gdy nie ma ich w robots.txt albo są tam mapy wszystkich krajów.
# Adresy zawierają: tylko takie strony produktów (np. /pl-pl/), kilka możliwości oddzielonych średnikiem.
# Numer modelu: "w adresie" (domyślnie) albo "na stronie", gdy adresy nie zawierają numerów (skrypt czyta je ze stron).
# Marki: tylko te marki (oddzielone przecinkiem) - np. sklep producenta. Puste = wszystkie.
KOL_SKLEPY = ["Sklep", "Wyszukiwarka", "Sprawdzać", "Uwagi", "Jak skrypt szuka", "Mapa strony", "Adresy zawierają",
              "Numer modelu", "Marki"]
NA_STRONIE = "na stronie"
POLA_HISTORII = {"Od": "data", "Do": "do", "Sprawdzeń": "ile", "Producent": "producent", "Model": "model", "Nazwa": "nazwa", "Sklep": "sklep",
                 "Cena": "cena", "Dostępność": "stan", "Link": "link", "Uwagi": "uwagi"}
FORMAT_CENY, FORMAT_DATY, FORMAT_PROCENT = '#,##0.00 "zł"', "yyyy-mm-dd hh:mm", "0.0%"
FONT_LINKU = Font(color="0563C1", underline="single")


class LinkNieaktualny(ValueError):
    """Strony nie ma albo jest na niej inny produkt - link trzeba znaleźć od nowa."""


class SklepOdmawia(ValueError):
    """Sklep zablokował skrypt (kod 401, 403 albo 429). Nie pytamy go ponownie przez ODMOWA_DNI."""


class LimitZapytan(ValueError):
    """Wyczerpany limit zapytań do sklepu w tym uruchomieniu (TEMPO_SKLEPOW). To nie odmowa sklepu."""


# --- waluty ------------------------------------------------------------------

class Kursy:
    """Średnie kursy NBP, pobierane raz dziennie i zapamiętywane w kursy.json."""

    def __init__(self):
        self.zamek, self.kursy, self.zrodlo = threading.Lock(), None, ""

    def _wczytaj(self):
        try:
            zapisane = json.loads(PLIK_KURSOW.read_text(encoding="utf-8"))
            if zapisane["dzien"] == f"{datetime.now():%Y-%m-%d}":
                return zapisane["kursy"], f"NBP {zapisane['data']}"
        except (FileNotFoundError, ValueError, KeyError):
            zapisane = None
        try:
            tabela = requests.get(NBP, headers=NAGLOWKI, timeout=20).json()[0]
            kursy = {k["code"]: k["mid"] for k in tabela["rates"]}
            PLIK_KURSOW.write_text(json.dumps({"dzien": f"{datetime.now():%Y-%m-%d}", "data": tabela["effectiveDate"],
                                               "kursy": kursy}), encoding="utf-8")
            return kursy, f"NBP {tabela['effectiveDate']}"
        except (requests.RequestException, ValueError, KeyError, IndexError):
            if zapisane:
                return zapisane["kursy"], f"NBP {zapisane['data']}"
            return KURSY_ZAPAS, "przybliżony kurs (NBP nie odpowiada)"

    def przelicz(self, kwota, waluta):
        """(cena w zł, opis przeliczenia) albo (None, "") dla nieznanej waluty."""
        waluta = (waluta or "PLN").upper().replace("ZŁ", "PLN")
        if waluta == "PLN":
            return kwota, ""
        with self.zamek:
            if self.kursy is None:
                self.kursy, self.zrodlo = self._wczytaj()
        kurs = self.kursy.get(waluta)
        if not kurs:
            return None, ""
        cena = round(kwota * kurs * (1 + VAT if waluta in SPOZA_UE else 1), 2)
        opis = f"cena {kwota:,.2f} {waluta}, kurs {kurs:.4f} ({self.zrodlo})".replace(",", " ")
        if waluta in SPOZA_UE:
            opis += f", z doliczonym VAT {VAT:.0%} (sklep spoza UE, możliwe też cło)"
        return cena, opis


KURSY = Kursy()


# --- odczyt ceny -----------------------------------------------------------

def na_kwote(wartosc):
    """'1 490,00 zł', '1.189,00', '1,760.00', 1290 -> float albo None (bez sprawdzania zakresu)."""
    if isinstance(wartosc, (int, float)) and not isinstance(wartosc, bool):
        return float(wartosc)
    tekst = re.sub(r"[^\d.,]", "", str(wartosc or "")).strip(".,")
    if not tekst:
        return None
    ostatni = max(tekst.rfind(","), tekst.rfind("."))
    if ostatni != -1 and len(tekst) - ostatni - 1 <= 2:
        calosc, grosze = tekst[:ostatni], tekst[ostatni + 1:]
    else:                                   # separator tysięcy, np. 1.490
        calosc, grosze = tekst, "0"
    return float(re.sub(r"\D", "", calosc) + "." + (grosze or "0"))


def na_liczbe(wartosc):
    """Cena w złotych z rozsądnego zakresu albo None."""
    liczba = na_kwote(wartosc)
    return liczba if liczba is not None and CENA_MIN <= liczba <= CENA_MAX else None


def w_zlotych(wartosc, waluta):
    """(cena w zł z rozsądnego zakresu, opis przeliczenia) albo (None, "")."""
    kwota = na_kwote(wartosc)
    if not kwota:
        return None, ""
    cena, opis = KURSY.przelicz(kwota, waluta)
    return (cena, opis) if cena and CENA_MIN <= cena <= CENA_MAX else (None, "")


def uprosc(tekst):
    return re.sub(r"[^a-z0-9]", "", str(tekst).lower())


def jako_lista(x):
    return x if isinstance(x, list) else [] if x is None else [x]


def znajdz_produkty(dane):
    """Wszystkie obiekty typu Product, także zagnieżdżone."""
    if isinstance(dane, list):
        for element in dane:
            yield from znajdz_produkty(element)
    elif isinstance(dane, dict):
        # dolinski.pl podaje typ jako pełny adres: "https://schema.org/Product"
        if "Product" in [str(t).rsplit("/", 1)[-1] for t in jako_lista(dane.get("@type"))]:
            yield dane
        for wartosc in dane.values():
            if isinstance(wartosc, (dict, list)):
                yield from znajdz_produkty(wartosc)


def scal_po_id(bloki):
    """Łączy bloki JSON-LD o tym samym @id. zegarmistrz.com dzieli opis produktu na kilka bloków
    (osobno typ i nazwa, cena, dostępność), które razem opisują jeden produkt."""
    wynik, po_id = [], {}
    for blok in bloki:
        for wezel in jako_lista(blok):
            if isinstance(wezel, dict) and wezel.get("@id"):
                if wezel["@id"] in po_id:
                    dolacz(po_id[wezel["@id"]], wezel)
                    continue
                po_id[wezel["@id"]] = wezel
            wynik.append(wezel)
    return wynik


def dolacz(cel, zrodlo):
    for klucz, wartosc in zrodlo.items():
        if klucz == "@type":
            typy = jako_lista(cel.get("@type"))
            cel["@type"] = typy + [t for t in jako_lista(wartosc) if t not in typy]
        elif isinstance(cel.get(klucz), dict) and isinstance(wartosc, dict):
            dolacz(cel[klucz], wartosc)
        elif klucz not in cel:
            cel[klucz] = wartosc


def odczytaj_dostepnosc(wartosc):
    w = uprosc(wartosc)
    if any(s in w for s in ("outofstock", "soldout", "discontinued")):
        return BRAK
    if any(s in w for s in ("instock", "limitedavailability", "onlineonly")):
        return DOSTEPNY
    return NIEZNANA


def oferty_produktu(produkt):
    """Lista (cena w zł, dostępność, opis przeliczenia waluty) z danych strukturalnych produktu."""
    wynik = []
    for oferta in jako_lista(produkt.get("offers")):
        if not isinstance(oferta, dict):
            continue
        ceny = [oferta.get("price"), oferta.get("lowPrice")]
        specyfikacje = oferta.get("priceSpecification") or oferta.get("PriceSpecification")  # zegarmistrz.com
        ceny += [s.get("price") for s in jako_lista(specyfikacje)
                 if isinstance(s, dict) and "price" in s
                 and not re.search("list|strikethrough", str(s.get("priceType", "")), re.I)]
        waluta = oferta.get("priceCurrency") or next((s.get("priceCurrency") for s in jako_lista(specyfikacje)
                                                       if isinstance(s, dict) and s.get("priceCurrency")), "PLN")
        cena, opis = next((w for w in (w_zlotych(c, waluta) for c in ceny) if w[0]), (None, ""))
        if cena:
            wynik.append((cena, odczytaj_dostepnosc(oferta.get("availability", "")), opis))
    return wynik


def dostepnosc_z_mikrodanych(strona):
    stan = strona.select_one('[itemprop="availability"]')
    return (stan.get("href") or stan.get("content") or "") if stan else ""


def oznaczenia(produkt):
    return uprosc([produkt.get(k) for k in ("name", "sku", "mpn", "model")])


def inny_produkt(produkt, klucz):
    """Numer produktu to numer zegarka z doklejonym drugim numerem, np. Tissot T1374101104100-T852047701
    to pasek do PRX za 260 zł. Adres takiej strony zawiera numer zegarka, więc bez tego uchodzi za zegarek."""
    for pole in ("sku", "mpn"):
        numer = uprosc(produkt.get(pole))
        if klucz and klucz in numer and len(re.findall(r"\d", numer.replace(klucz, "", 1))) >= 5:
            return True
    return False


def meta(strona, *nazwy):
    for nazwa in nazwy:
        znacznik = strona.find("meta", property=nazwa) or strona.find("meta", attrs={"name": nazwa})
        if znacznik and znacznik.get("content"):
            return znacznik["content"]
    return ""


def znajdz_cene(strona, klucz, adres=""):
    """Zwraca (cena w zł, dostępność, uwagi) z kodu strony. adres: adres strony po przekierowaniach."""
    # 1. Dane strukturalne (JSON-LD) - najpewniejsze źródło
    bloki = []
    for skrypt in strona.find_all("script", type="application/ld+json"):
        try:
            bloki.append(json.loads(skrypt.string or "", strict=False))
        except json.JSONDecodeError:
            continue
    produkty = list(znajdz_produkty(scal_po_id(bloki)))

    tytul = " ".join(t.get_text(" ") for t in strona.find_all(["title", "h1"]))
    w_adresie = klucz and klucz in uprosc(unquote(urlparse(adres).path))     # np. Henry Archer: nazwa z ø tylko w adresie
    if (klucz not in uprosc(tytul) and not w_adresie
            and not (len(produkty) == 1 and klucz in oznaczenia(produkty[0]))):
        raise LinkNieaktualny("to nie jest strona tego modelu")
    if len(produkty) == 1 and inny_produkt(produkty[0], klucz):
        raise LinkNieaktualny("strona innego produktu z numerem zegarka (np. pasek)")

    z_cena = [(p, o) for p, o in ((p, oferty_produktu(p)) for p in produkty) if o]
    pasujace = [o for p, o in z_cena if klucz in oznaczenia(p)]
    if not pasujace and len(z_cena) == 1:
        pasujace = [z_cena[0][1]]
    if pasujace:
        oferty = pasujace[0]
        return min([o for o in oferty if o[1] == DOSTEPNY] or oferty)

    # 2. Zapas: znaczniki z ceną w nagłówku strony
    for nazwa in ("product:price", "og:price", "og:product:price"):
        cena, opis = w_zlotych(meta(strona, nazwa + ":amount"), meta(strona, nazwa + ":currency") or "PLN")
        if cena:
            stan = meta(strona, "product:availability", "og:availability")
            # zegaris.pl, zegarki.zgora.pl: cena w meta, dostępność tylko w mikrodanych
            return cena, odczytaj_dostepnosc(stan or dostepnosc_z_mikrodanych(strona)), opis

    # 3. Zapas: mikrodane, tylko gdy na stronie jest jedna taka cena
    waluta = strona.select_one('[itemprop="priceCurrency"]')
    waluta = (waluta.get("content") or waluta.get_text(strip=True)) if waluta else "PLN"
    ceny = {w_zlotych(e.get("content") or e.get_text(), waluta) for e in strona.select('[itemprop="price"]')}
    ceny.discard((None, ""))
    if len(ceny) == 1:
        cena, opis = ceny.pop()
        return cena, odczytaj_dostepnosc(dostepnosc_z_mikrodanych(strona)), opis

    raise ValueError("nie znalazłem ceny w kodzie strony - sprawdź ręcznie")


def odczytaj_strone(html, model, adres=""):
    """(cena w zł, dostępność, uwagi)."""
    strona = BeautifulSoup(html, "html.parser")
    cena, stan, uwagi = znajdz_cene(strona, uprosc(model), adres)
    if stan == NIEZNANA:
        tekst = " ".join(strona.get_text(" ").lower().split())
        if any(k in tekst for k in KOMUNIKATY_BRAKU):
            stan = BRAK
    return cena, stan, uwagi


# --- pobieranie ------------------------------------------------------------

def domena(url):
    return urlparse(url).netloc.lower().removeprefix("www.")


class Robots:
    """Zasady sklepu dla automatów (robots.txt). Rozumie * i $ ze standardu RFC 9309;
    wbudowany urllib.robotparser ich nie obsługuje i przepuszczał np. "Disallow: /*?search_query=".
    """

    def __init__(self, tekst, agent=NAGLOWKI["User-Agent"]):
        self.mapy, self.reguly, self.opoznienie = [], [], 0.0
        grupy, grupa, po_regulach = [], None, True
        for linia in tekst.splitlines():
            pole, _, wartosc = linia.split("#", 1)[0].partition(":")
            pole, wartosc = pole.strip().lower(), wartosc.strip()
            if pole == "sitemap":
                self.mapy.append(wartosc)
            elif pole == "user-agent":
                if po_regulach:             # nowa grupa zaczyna się od user-agent po regułach
                    grupa = {"agenci": [], "reguly": [], "opoznienie": 0.0}
                    grupy.append(grupa)
                    po_regulach = False
                grupa["agenci"].append(wartosc.lower())
            elif grupa is not None and pole in ("allow", "disallow", "crawl-delay"):
                po_regulach = True
                if pole == "crawl-delay":
                    grupa["opoznienie"] = na_sekundy(wartosc)
                elif wartosc:
                    grupa["reguly"].append((pole == "allow", unquote(wartosc)))
        nazwa = agent.split("/")[0].lower()
        moje = ([g for g in grupy if any(a and a != "*" and a in nazwa for a in g["agenci"])]
                or [g for g in grupy if "*" in g["agenci"]])
        for g in moje:
            self.reguly += g["reguly"]
            self.opoznienie = max(self.opoznienie, g["opoznienie"])

    def wolno(self, url):
        adres = urlparse(url)
        sciezka = unquote(adres.path or "/") + ("?" + unquote(adres.query) if adres.query else "")
        dlugosc, wynik = -1, True
        for zezwol, wzor in self.reguly:     # wygrywa najdłuższa pasująca reguła, przy remisie Allow
            if len(wzor) >= dlugosc and self._pasuje(wzor, sciezka):
                if len(wzor) > dlugosc or zezwol:
                    dlugosc, wynik = len(wzor), zezwol
        return wynik

    @staticmethod
    def _pasuje(wzor, sciezka):
        regex = ".*".join(re.escape(czesc) for czesc in wzor.rstrip("$").split("*"))
        return re.match(regex + ("$" if wzor.endswith("$") else ""), sciezka) is not None


def na_sekundy(tekst):
    try:
        return float(tekst)
    except ValueError:
        return 0.0


ZAMEK_ODMOW = threading.Lock()


def odmowy():
    """Sklepy, które niedawno zablokowały skrypt: domena -> powód."""
    try:
        zapisane = json.loads(PLIK_ODMOW.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}
    return {d: o["powod"] for d, o in zapisane.items() if time.time() - o["kiedy"] < ODMOWA_DNI * 86400}


def zapisz_odmowe(sklep, kod):
    with ZAMEK_ODMOW:
        try:
            zapisane = json.loads(PLIK_ODMOW.read_text(encoding="utf-8"))
        except (FileNotFoundError, json.JSONDecodeError):
            zapisane = {}
        powod = f"sklep zablokował skrypt {datetime.now():%Y-%m-%d %H:%M} (kod {kod}), następna próba po {ODMOWA_DNI} dniach"
        zapisane[sklep] = {"kiedy": time.time(), "powod": powod}
        PLIK_ODMOW.write_text(json.dumps(zapisane, ensure_ascii=False, indent=1), encoding="utf-8")
    return powod


# Przerwy między zapytaniami są wspólne dla wszystkich wątków. Sklepy na Shopify mają jedną kolejkę:
# 19.12.2026 pięć takich sklepów sprawdzanych naraz (każdy co 3 s) dostało w tej samej sekundzie kod 429,
# bo Shopify liczy zapytania z jednego adresu łącznie dla wszystkich swoich sklepów.
ZAMEK_PRZERW = threading.Lock()
OSTATNIO = {}           # host albo "shopify" -> chwila ostatniego zapytania
NA_SHOPIFY = set(SKLEPY_SHOPIFY)    # hosty na Shopify: znane z góry i te, które odpowiedziały nagłówkiem Shopify
ZAPYTANIA = {}          # domena -> liczba zapytań w tym uruchomieniu (dla limitów z TEMPO_SKLEPOW)


def przerwa_sklepu(url):
    return max(PRZERWA, TEMPO_SKLEPOW.get(domena(url), {}).get("przerwa", 0))


def limit_wyczerpany(nazwa):
    """Czy sklep (domena) wyczerpał limit zapytań z TEMPO_SKLEPOW w tym uruchomieniu."""
    limit = TEMPO_SKLEPOW.get(nazwa, {}).get("limit")
    with ZAMEK_PRZERW:
        return limit is not None and ZAPYTANIA.get(nazwa, 0) >= limit


def jest_shopify(odp):
    return "shopify" in odp.headers.get("powered-by", "").lower() or "x-shopid" in odp.headers


class Pobieracz:
    def __init__(self):
        self.sesja = requests.Session()
        self.sesja.headers.update(NAGLOWKI)
        self.reguly = {}

    def _pobierz(self, url, przerwa=PRZERWA, timeout=20):
        adres = urlparse(url).netloc
        kolejki = {adres, "shopify"} if adres in NA_SHOPIFY else {adres}
        with ZAMEK_PRZERW:                  # rezerwacja chwili zapytania w kolejce
            start = max([time.monotonic()] + [OSTATNIO.get(k, 0) + (max(przerwa, PRZERWA_SHOPIFY) if k == "shopify"
                                                                     else przerwa) for k in kolejki])
            OSTATNIO.update(dict.fromkeys(kolejki, start))
            ZAPYTANIA[domena(url)] = ZAPYTANIA.get(domena(url), 0) + 1
        time.sleep(max(0.0, start - time.monotonic()))
        try:
            odp = self.sesja.get(url, timeout=timeout)
        finally:
            with ZAMEK_PRZERW:
                for k in kolejki:
                    OSTATNIO[k] = max(OSTATNIO[k], time.monotonic())
        if jest_shopify(odp):
            NA_SHOPIFY.add(adres)
        return odp

    def robots(self, url):
        adres = urlparse(url)
        if adres.netloc not in self.reguly:
            try:
                odp = self._pobierz(f"{adres.scheme}://{adres.netloc}/robots.txt")
            except requests.RequestException as blad:
                self.reguly[adres.netloc] = blad      # nie próbujemy w kółko przy każdym zegarku
            else:
                if odp.status_code == 200:
                    tekst = odp.text
                elif odp.status_code in (401, 403, 429) or odp.status_code >= 500:
                    tekst = "User-agent: *\nDisallow: /"
                else:
                    tekst = ""
                self.reguly[adres.netloc] = Robots(tekst)
        reguly = self.reguly[adres.netloc]
        if isinstance(reguly, Exception):
            raise reguly
        return reguly

    def pobierz(self, url, timeout=20):
        """Odpowiedź sklepu. Przy odmowie lub braku strony zgłasza ValueError z wyjaśnieniem."""
        if domena(url) in odmowy():
            raise SklepOdmawia(odmowy()[domena(url)])
        if limit_wyczerpany(domena(url)):
            raise LimitZapytan(f"limit {TEMPO_SKLEPOW[domena(url)]['limit']} zapytań na przebieg wyczerpany, "
                               "reszta następnym razem")
        reguly = self.robots(url)
        if not reguly.wolno(url):
            raise ValueError("sklep nie pozwala na automaty (robots.txt) - sprawdź ręcznie")
        odp = self._pobierz(url, max(przerwa_sklepu(url), reguly.opoznienie), timeout)
        if odp.status_code in (401, 403, 429):
            raise SklepOdmawia(zapisz_odmowe(domena(url), odp.status_code))
        if odp.status_code in (404, 410):
            raise LinkNieaktualny("strona nie istnieje")
        odp.raise_for_status()
        return odp


# --- szukanie stron produktów w sklepach --------------------------------------

def pasuje_do_filtra(adres, sklep):
    """Kolumna "Adresy zawierają" arkusza Sklepy (kilka możliwości oddzielonych średnikiem)."""
    return not sklep["filtr"] or any(f in adres.lower() for f in sklep["filtr"])


class Szukacz:
    """Znajduje strony zegarka w sklepie: w mapie strony albo w wyszukiwarce sklepu."""

    def __init__(self, pobieracz):
        self.pobieracz = pobieracz
        self.mapy = {}          # plik mapy -> [(uproszczona ścieżka, adres)] albo błąd
        self.zamek = threading.Lock()

    def znajdz(self, numer, sklep, czy_pasuje=None, inne_klucze=()):
        """Strony z numerem w adresie. czy_pasuje(adres): dokładniejsze sprawdzenie, np. czy adres nie należy
        do innego wariantu o dłuższym numerze (Sinn 556 I i 556 I B)."""
        klucze = {k for k in (uprosc(numer), *inne_klucze) if k}
        if sklep["wyszukiwarka"]:
            adresy = self._z_wyszukiwarki(numer, sklep)
        else:
            adresy = self._z_mapy(sklep)
        pasujace = {adres.split("#")[0] for sciezka, adres in adresy
                    if any(k in sciezka for k in klucze) and domena(adres) == sklep["domena"] and not AKCESORIA.search(adres)
                    and (czy_pasuje is None or czy_pasuje(adres))}
        return sorted(pasujace, key=len)[:MAKS_LINKOW]

    def _z_wyszukiwarki(self, numer, sklep):
        url = sklep["wyszukiwarka"].replace("{numer}", quote(numer))
        if not self.pobieracz.robots(url).wolno(url):
            raise ValueError("wyszukiwarka zabroniona w robots.txt - linki z tego sklepu "
                             "dopisuj ręcznie w arkuszu Historia (kolumny Model i Link)")
        odp = self.pobieracz.pobierz(url)
        sklep["status"] = "wyszukiwarka sklepu"
        strona = BeautifulSoup(odp.content, "html.parser")
        adresy = [urljoin(odp.url, a["href"]) for a in strona.find_all("a", href=True)]
        return [(uprosc(urlparse(a).path), a) for a in adresy if pasuje_do_filtra(a, sklep)]

    def _z_mapy(self, sklep):
        plik = plik_mapy(sklep)
        with self.zamek:
            if plik not in self.mapy:
                try:
                    self.mapy[plik] = self._wczytaj_mape(sklep, plik)
                except (ValueError, requests.RequestException) as blad:
                    self.mapy[plik] = blad
            wynik = self.mapy[plik]
        if isinstance(wynik, Exception):
            raise wynik
        return [(s, a) for s, a in wynik if pasuje_do_filtra(a, sklep)]

    def _wczytaj_mape(self, sklep, plik):
        wiek = time.time() - plik.stat().st_mtime if plik.exists() else None
        if wiek is None or wiek > MAPA_WAZNA_DNI * 86400:
            print(f"  (pobieram mapę strony {sklep['domena']} - w dużym sklepie trwa to kilka minut)", flush=True)
            try:
                adresy = self._pobierz_mape(sklep)
            except requests.RequestException:
                adresy = []
            if adresy:
                KATALOG_MAP.mkdir(exist_ok=True)
                plik.write_bytes(gzip.compress("\n".join(adresy).encode("utf-8")))
            elif wiek is None:
                raise ValueError("nie ma mapy strony - wpisz adres mapy albo wyszukiwarki sklepu w arkuszu Sklepy")
            else:
                print(f"  (nie udało się pobrać nowej mapy {sklep['domena']}, używam zapamiętanej)")
        adresy = gzip.decompress(plik.read_bytes()).decode("utf-8").split("\n")
        data = datetime.fromtimestamp(plik.stat().st_mtime).strftime("%Y-%m-%d")
        sklep["status"] = f"mapa strony: {len(adresy)} adresów (pobrana {data})"
        return [(uprosc(urlparse(a).path), a) for a in adresy]

    def _pobierz_mape(self, sklep):
        """Wszystkie adresy z map sklepu. Mapy podane w arkuszu Sklepy nie są pomijane, nawet gdy ich adres
        wygląda jak mapa kategorii; mapy, do których prowadzą, już tak."""
        reguly = self.pobieracz.robots(sklep["strona"])
        podane = list(sklep["mapy"])
        # kopia: pop() z kolejki nie może zabierać adresów z listy podanych (inaczej podana mapa obrazków
        # christopherward.com była pomijana jak zwykła mapa zdjęć)
        kolejka, widziane, adresy = list(podane or reguly.mapy or [sklep["strona"] + "/sitemap.xml"]), set(), set()
        while kolejka and len(widziane) < MAKS_MAP:
            url = kolejka.pop(0)
            if url in widziane or (url not in podane and POMIN_MAPY.search(url.split("://", 1)[-1])):
                continue
            widziane.add(url)
            try:
                dane = self.pobieracz.pobierz(url, timeout=90).content
            except (ValueError, requests.RequestException):
                continue
            if dane[:2] == b"\x1f\x8b":
                dane = gzip.decompress(dane)
            xml = dane.decode("utf-8", "replace")
            lokacje = [html_tekst.unescape(re.sub(r"<!\[CDATA\[|\]\]>", "", l)).strip()
                       for l in re.findall(r"<loc>(.*?)</loc>", xml, re.S)]
            if "<sitemapindex" in xml:
                kolejka += lokacje
            elif "<urlset" in xml:      # np. zegaris.pl zamiast mapy pokazuje stronę główną
                adresy.update(lokacje)
        return sorted(adresy)


def plik_mapy(sklep):
    """Zapamiętana mapa sklepu; gdy mapy podano w arkuszu Sklepy, nazwa zależy od nich (zmiana = nowa mapa)."""
    nazwa = sklep["domena"]
    if sklep["mapy"]:
        nazwa += "-" + hashlib.md5(" ".join(sklep["mapy"]).encode()).hexdigest()[:8]
    return KATALOG_MAP / f"{nazwa}.txt.gz"


# --- sprawdzanie zegarków na stronach produktów ----------------------------------

def zl(kwota):
    return f"{kwota:,.2f} zł".replace(",", " ").replace(".", ",")


def numer_w_adresie(zegarek, url):
    """Numer wariantu (także z kolumny Inne numery), który jest w adresie strony; gdy żadnego nie ma - główny."""
    sciezka = uprosc(unquote(urlparse(url).path))
    return next((n for n in [zegarek["model"], *zegarek["inne"]] if uprosc(n) and uprosc(n) in sciezka), zegarek["model"])


def sprawdz_link(pobieracz, url, zegarek):
    """(cena, stan, url, uwagi) - przy błędzie cena to None, a stan to BLAD lub NIEAKTUALNY."""
    try:
        odp = pobieracz.pobierz(url)
        cena, stan, uwagi = odczytaj_strone(odp.content, numer_w_adresie(zegarek, odp.url), odp.url)
        return cena, stan, url, uwagi
    except LinkNieaktualny as blad:
        return None, NIEAKTUALNY, url, str(blad)
    except ValueError as blad:
        return None, BLAD, url, str(blad)
    except requests.RequestException as blad:
        return None, BLAD, url, f"błąd połączenia ({type(blad).__name__})"


def sprzedaje(sklep, producent):
    """Czy sklep (kolumna Marki) może mieć zegarek tego producenta."""
    return not sklep["marki"] or uprosc(producent) in sklep["marki"]


def szukaj_wariantu(szukacz, zegarek, sklep, klucze):
    """Strony wariantu w sklepie: po numerze, a gdy go nie ma w adresach - po numerach z kolumny Inne numery.
    Adres musi wskazywać ten wariant tak samo jak przy sprawdzaniu wszystkich (ceny_bazy.klucz_z_adresu):
    numer jako całe słowa adresu, najdłuższy pasujący, krótki tylko z nazwą producenta."""
    from ceny_bazy import klucz_wariantu, klucz_z_adresu

    glowny = klucz_wariantu(zegarek)
    linki = []
    for numer in [zegarek["model"], *zegarek["inne"]]:
        linki += [u for u in szukacz.znajdz(numer, sklep, lambda a: klucz_z_adresu(a, klucze) == glowny,
                                            [glowny.split(":")[-1]]) if u not in linki]
        if linki or sklep["wyszukiwarka"]:      # wyszukiwarkę sklepu pytamy tylko o główny numer
            break
    return linki[:MAKS_LINKOW]


PRZERWIJ_SLEDZONE = threading.Event()      # ustawiane po Ctrl+C


def sprawdz_w_sklepie(sklep, wybrane, pobieracz, szukacz, znane, wyniki, klucze):
    """Wszystkie wybrane warianty w jednym sklepie; wyniki[nr wariantu] dostaje listę odczytów."""
    for nr, zegarek in enumerate(wybrane):
        if PRZERWIJ_SLEDZONE.is_set():
            POSTEP.zakoncz(sklep["domena"], "przerwane")
            return
        if not sprzedaje(sklep, zegarek["producent"]):
            continue
        POSTEP.krok(sklep["domena"])
        if limit_wyczerpany(sklep["domena"]):
            POSTEP.zakoncz(sklep["domena"], "limit zapytań, reszta następnym razem")
            return
        if sklep["domena"] in odmowy():
            zglos_sklep(sklep, ValueError(odmowy()[sklep["domena"]]))
            POSTEP.zakoncz(sklep["domena"], "sklep zablokował skrypt")
            return
        pamietane = znane.get((uprosc(zegarek["model"]), sklep["domena"]), [])
        try:
            linki = pamietane or szukaj_wariantu(szukacz, zegarek, sklep, klucze)
        except (ValueError, requests.RequestException) as blad:
            zglos_sklep(sklep, blad)        # np. zegarownia.pl: szukać nie wolno, ale znane linki działają
            continue
        teraz = [sprawdz_link(pobieracz, url, zegarek) for url in linki]
        if pamietane and all(w[1] == NIEAKTUALNY for w in teraz):
            # zapamiętane strony zniknęły - szukamy modelu w sklepie od nowa
            try:
                nowe = [u for u in szukaj_wariantu(szukacz, zegarek, sklep, klucze) if u not in pamietane]
            except (ValueError, requests.RequestException) as blad:
                zglos_sklep(sklep, blad)
                nowe = []
            teraz += [sprawdz_link(pobieracz, url, zegarek) for url in nowe]
        wyniki[nr] += teraz
    POSTEP.zakoncz(sklep["domena"])


def pokaz_wyniki(zegarek, wyniki, dawne):
    """Wypisuje oferty jednego wariantu (tylko gdy jakiś sklep go ma)."""
    if not wyniki:
        return
    print(f"\n{zegarek['producent']} {zegarek['nazwa'] or zegarek['rodzina']} ({zegarek['model']})".replace("  ", " "))
    oferty = [w for w in wyniki if w[0] is not None]
    kolejnosc = {DOSTEPNY: 0, NIEZNANA: 1, BRAK: 2}
    oferty.sort(key=lambda o: (kolejnosc[o[1]], o[0]))
    for cena, stan, url, _ in oferty:
        zmiana = ""
        if url in dawne and abs(cena - dawne[url]) >= 0.01:
            roznica = cena - dawne[url]
            zmiana = f"  ({'+' if roznica > 0 else '-'}{zl(abs(roznica))} od ostatniego razu)"
        print(f"  {zl(cena):>13}  {stan:<11} {domena(url)}{zmiana}")
    for _, stan, url, powod in wyniki:
        if stan in (BLAD, NIEAKTUALNY):
            print(f"  {'---':>13}  {domena(url)}: {powod}")
    najtanszy = najtansza_oferta([{"cena": c, "stan": s} for c, s, _, _ in oferty])
    if najtanszy:
        cena, stan, url, uwagi = next(o for o in oferty if o[0] == najtanszy["cena"] and o[1] == najtanszy["stan"])
        uwaga = "" if stan == DOSTEPNY else "  (potwierdź dostępność)"
        print(f"  >> Najtaniej: {zl(cena)} w {domena(url)}{uwaga}\n     {url}" + (f"\n     ({uwagi})" if uwagi else ""))
    elif oferty:
        print("  >> Nigdzie niedostępny")


def najtansza_oferta(wiersze):
    """Najtańsza oferta, którą da się kupić; przy równej cenie wygrywa potwierdzona dostępność."""
    do_kupienia = [w for w in wiersze if w["stan"] in (DOSTEPNY, NIEZNANA) and w["cena"]]
    return min(do_kupienia, key=lambda w: (w["cena"], w["stan"] != DOSTEPNY), default=None)


ZGLOSZONE = set()


def zglos_sklep(sklep, blad):
    tekst = str(blad) if isinstance(blad, ValueError) else f"błąd połączenia ({type(blad).__name__})"
    sklep["status"] = f"nie umiem tu szukać: {tekst}"
    if sklep["domena"] not in ZGLOSZONE:
        ZGLOSZONE.add(sklep["domena"])
        print(f"  !! {sklep['domena']}: {tekst}")


# --- plik Excel ------------------------------------------------------------

def tekst(wartosc):
    return "" if wartosc is None else str(wartosc).strip()


def kolumny(arkusz, nazwy):
    """Numery kolumn według nagłówków; brakujące kolumny dopisuje na końcu."""
    mapa = {tekst(k.value): k.column for k in arkusz[1] if tekst(k.value)}
    for nazwa in nazwy:
        if nazwa not in mapa:
            mapa[nazwa] = max(mapa.values(), default=0) + 1
            naglowek, wzor = arkusz.cell(1, mapa[nazwa], nazwa), arkusz.cell(1, 1)
            naglowek.font, naglowek.fill = copy(wzor.font), copy(wzor.fill)
            naglowek.alignment = copy(wzor.alignment)
            arkusz.column_dimensions[get_column_letter(mapa[nazwa])].width = max(15, len(nazwa) // 2 + 4)
    return mapa


def klucz_rodziny(*czesci):
    """Rodzina z arkusza Warianty ("Tissot PRX 40 Powermatic 80") i Marka + Model z arkusza Zegarki to ten sam klucz."""
    return uprosc(" ".join(tekst(c) for c in czesci))


def wczytaj_zegarki(arkusz, k):
    """Wiersze arkusza Zegarki z "tak" w kolumnie Śledzony."""
    return [{"wiersz": r, "rodzina": klucz_rodziny(arkusz.cell(r, k["Marka"]).value, arkusz.cell(r, k["Model"]).value)}
            for r in range(2, arkusz.max_row + 1) if tekst(arkusz.cell(r, k[SLEDZONY]).value).lower() == "tak"]


def wczytaj_warianty(skoroszyt):
    """Warianty z arkusza Warianty: rodzina, producent, model, inne numery, nazwa, numer wiersza."""
    if WARIANTY not in skoroszyt.sheetnames:
        return []
    wiersze = skoroszyt[WARIANTY].iter_rows(values_only=True)
    naglowki = [tekst(n) for n in next(wiersze, ())]
    poz = {n: naglowki.index(n) for n in ("Rodzina", "Producent", "Model", "Inne numery", "Nazwa") if n in naglowki}
    wynik = []
    for r, w in enumerate(wiersze, 2):
        pole = {n: tekst(w[i]) if i < len(w) else "" for n, i in poz.items()}
        if pole.get("Model") or pole.get("Nazwa"):
            wynik.append({"wiersz": r, "rodzina": pole.get("Rodzina", ""), "producent": pole.get("Producent", ""),
                          "model": pole.get("Model", ""), "nazwa": pole.get("Nazwa", ""),
                          "inne": [n.strip() for n in re.split(r"[;,]", pole.get("Inne numery", "")) if n.strip()]})
    return wynik


def wczytaj_sklepy(arkusz, k):
    sklepy = []
    for r in range(2, arkusz.max_row + 1):
        adres = tekst(arkusz.cell(r, k["Sklep"]).value)
        if not adres:
            continue
        if "://" not in adres:
            adres = "https://" + adres
        status = arkusz.cell(r, k["Jak skrypt szuka"])
        if tekst(arkusz.cell(r, k["Sprawdzać"]).value).lower() in ("nie", "n", "no", "0"):
            status.value = "pominięty (Sprawdzać = nie)"
            continue
        sklep = {"wiersz": r, "strona": f"{urlparse(adres).scheme}://{urlparse(adres).netloc}",
                 "domena": domena(adres), "wyszukiwarka": tekst(arkusz.cell(r, k["Wyszukiwarka"]).value),
                 "mapy": tekst(arkusz.cell(r, k["Mapa strony"]).value).split(),
                 "filtr": [f.strip().lower() for f in tekst(arkusz.cell(r, k["Adresy zawierają"]).value).split(";") if f.strip()],
                 "na_stronie": tekst(arkusz.cell(r, k["Numer modelu"]).value).lower() == NA_STRONIE,
                 "marki": {uprosc(m) for m in tekst(arkusz.cell(r, k["Marki"]).value).split(",") if uprosc(m)},
                 "status": ""}
        if any(sklep["domena"] == z or sklep["domena"].endswith("." + z) for z in ZAKAZANE_SKLEPY):
            status.value = "pominięty: sklep nie pozwala na automaty"
            continue
        if sklep["wyszukiwarka"] and "{numer}" not in sklep["wyszukiwarka"]:
            status.value = "błąd: w adresie wyszukiwarki brakuje {numer}"
            continue
        sklepy.append(sklep)
    return sklepy


def jako_cena(wartosc):
    if isinstance(wartosc, (int, float)):
        return float(wartosc)
    try:
        return float(tekst(wartosc).replace(" ", "").replace(",", ".")) if tekst(wartosc) else None
    except ValueError:
        return None


def arkusze_historii(skoroszyt):
    """Historia, Historia 2, Historia 3... od najstarszego."""
    nazwy = [n for n in skoroszyt.sheetnames if re.fullmatch(HISTORIA + r"( \d+)?", n)]
    return [skoroszyt[n] for n in sorted(nazwy, key=lambda n: int(n[len(HISTORIA):] or 1))]


def wczytaj_historie(skoroszyt):
    """Kolejne wiersze ze wszystkich arkuszy Historia. Wiersz to okres, w którym cena i dostępność w sklepie
    się nie zmieniały: od, do i liczba sprawdzeń. Wiersz dopisany ręcznie liczy się jako jedno sprawdzenie."""
    for arkusz in arkusze_historii(skoroszyt):
        k = kolumny(arkusz, POLA_HISTORII)
        for r, wartosci in enumerate(arkusz.iter_rows(min_row=2, values_only=True), 2):
            wiersz = {pole: wartosci[k[nazwa] - 1] if k[nazwa] <= len(wartosci) else None
                      for nazwa, pole in POLA_HISTORII.items()}
            for pole in ("producent", "model", "nazwa", "sklep", "stan", "link", "uwagi"):
                wiersz[pole] = tekst(wiersz[pole])
            if wiersz["model"] or wiersz["nazwa"]:
                ile = jako_cena(wiersz["ile"])
                wiersz.update(cena=jako_cena(wiersz["cena"]), ile=int(ile) if ile and ile >= 1 else 1,
                              do=wiersz["do"] or wiersz["data"], miejsce=(arkusz, r))
                yield wiersz


def znane_linki(historia):
    """(model, sklep) -> linki, które przy ostatnim sprawdzeniu nie były nieaktualne."""
    ostatni_stan = {}
    for w in historia:
        if w["model"] and w["link"]:
            ostatni_stan[(uprosc(w["model"]), w["link"])] = w["stan"]
    znane = {}
    for (klucz, link), stan in ostatni_stan.items():
        if stan != NIEAKTUALNY:
            znane.setdefault((klucz, domena(link)), []).append(link)
    return znane


def ostatnie_ceny(historia):
    return {w["link"]: w["cena"] for w in historia if w["cena"]}


def dopisz_historie(skoroszyt, wiersze):
    """Dopisuje wiersze na końcu Historii; gdy arkusz jest pełny, zaczyna następny."""
    arkusz = arkusze_historii(skoroszyt)[-1]
    k, r = kolumny(arkusz, POLA_HISTORII), arkusz.max_row
    for wiersz in wiersze:
        if r >= MAKS_WIERSZY:
            arkusz = nastepna_historia(skoroszyt, arkusz)
            k, r = kolumny(arkusz, POLA_HISTORII), 1
        r += 1
        for nazwa, pole in POLA_HISTORII.items():
            if wiersz.get(pole) in (None, ""):
                continue
            komorka = arkusz.cell(r, k[nazwa], wiersz[pole])
            if pole == "cena":
                komorka.number_format = FORMAT_CENY
            elif pole in ("data", "do"):
                komorka.number_format = FORMAT_DATY
    for arkusz in arkusze_historii(skoroszyt):
        arkusz.auto_filter.ref = arkusz.dimensions


def nastepna_historia(skoroszyt, poprzedni):
    nr = len(arkusze_historii(skoroszyt)) + 1
    arkusz = skoroszyt.create_sheet(f"{HISTORIA} {nr}", skoroszyt.index(poprzedni) + 1)
    for wzor in poprzedni[1]:
        naglowek = arkusz.cell(1, wzor.column, wzor.value)
        naglowek.font, naglowek.fill = copy(wzor.font), copy(wzor.fill)
        arkusz.column_dimensions[wzor.column_letter].width = poprzedni.column_dimensions[wzor.column_letter].width
    arkusz.freeze_panes = poprzedni.freeze_panes
    return arkusz


def wpisz_link(komorka, adres):
    """Formuła zamiast hiperłącza: przy tysiącach hiperłączy każdy zapis pliku trwa kilkanaście sekund."""
    komorka.hyperlink = None
    komorka.value = f'=HYPERLINK("{adres}")' if adres else None
    komorka.font = FONT_LINKU


def mozna_zapisac(sciezka):
    try:
        with open(sciezka, "r+b"):
            return True
    except PermissionError:
        return False


def poczekaj_na_plik(minuty):
    """True, gdy plik Excela da się zapisać. Gdy jest otwarty w Excelu, czeka najwyżej tyle minut na zamknięcie."""
    if mozna_zapisac(PLIK):
        return True
    if minuty <= 0:
        return False
    koniec = time.time() + minuty * 60
    print(f"!! {PLIK.name} jest otwarty w Excelu. Zamknij go, a zapiszę wyniki - czekam najwyżej do "
          f"{time.strftime('%H:%M', time.localtime(koniec))}.", flush=True)
    while time.time() < koniec:
        time.sleep(CO_ILE_SPRAWDZAC_PLIK)
        if mozna_zapisac(PLIK):
            time.sleep(3)           # Excel kończy zamykanie pliku
            print("Plik zamknięty, zapisuję.", flush=True)
            return True
    return False


def wczytaj_skoroszyt():
    """Plik Excela razem z chwilą jego ostatniej zmiany: przed zapisem widać, czy ktoś go w tym czasie nie zmienił."""
    try:
        skoroszyt = load_workbook(PLIK)
    except PermissionError:         # Excel zwykle pozwala czytać otwarty plik, ale nie zawsze
        if not poczekaj_na_plik(CZEKAJ_NA_EXCEL):
            sys.exit(f"Zamknij plik {PLIK.name} w Excelu i uruchom ponownie.")
        skoroszyt = load_workbook(PLIK)
    skoroszyt.wczytany = PLIK.stat().st_mtime
    return skoroszyt


# --- start -----------------------------------------------------------------

def czytaj_polecenie():
    parser = argparse.ArgumentParser(description="Sprawdza ceny zegarków w sklepach z arkusza Sklepy.")
    parser.add_argument("szukane", nargs="*", help="numer, nazwa wariantu albo rodziny, producent; bez tego: wszystko")
    parser.add_argument("--minuty", type=float, help="najdłuższy czas sprawdzania stron produktów (0 = tylko listy sklepów)")
    parser.add_argument("--zapisz", action="store_true", help="tylko przepisz zebrane ceny do Excela")
    return parser.parse_args()


def sprawdz_wybrane(skoroszyt, wybrane, sklepy, ceny, czekaj):
    """Sprawdza warianty na stronach produktów, we wszystkich sklepach naraz, i zapisuje wyniki w Excelu
    (gdy plik jest otwarty: czeka najwyżej `czekaj` minut). Zwraca False po przerwaniu Ctrl+C."""
    from ceny_bazy import Klucze, zapisz_do_excela

    klucze = Klucze(wczytaj_warianty(skoroszyt))      # wszystkie warianty: adres należy do tego z najdłuższym numerem
    ark_s = skoroszyt[SKLEPY]
    ks = kolumny(ark_s, KOL_SKLEPY)
    historia = list(wczytaj_historie(skoroszyt))
    znane, dawne = znane_linki(historia), ostatnie_ceny(historia)
    del historia
    for zegarek in wybrane:     # linki z list sklepów i z przeglądu stron, także z zegarowni, gdzie nie wolno szukać
        for sklep, linki in ceny.linki(zegarek).items():
            znane.setdefault((uprosc(zegarek["model"]), sklep), linki[:MAKS_LINKOW])
    wyniki = [[] for _ in wybrane]
    czynne = [s for s in sklepy if any(sprzedaje(s, z["producent"]) for z in wybrane)]
    for sklep in czynne:
        POSTEP.dodaj(sklep["domena"], sum(sprzedaje(sklep, z["producent"]) for z in wybrane), 4)
    dokonczone = True
    PRZERWIJ_SLEDZONE.clear()
    with ThreadPoolExecutor(max(1, len(czynne))) as watki:      # każdy sklep osobno, z własną przerwą między stronami
        zadania = []
        for s in czynne:
            pobieracz = Pobieracz()
            zadania.append(watki.submit(sprawdz_w_sklepie, s, wybrane, pobieracz, Szukacz(pobieracz), znane, wyniki, klucze))
        try:
            while not all(z.done() for z in zadania):       # krótkie kroki, żeby Ctrl+C działało od razu
                time.sleep(0.5)
        except KeyboardInterrupt:
            print("\nPrzerywam - kończę rozpoczęte strony i zapisuję to, co już sprawdziłem.", flush=True)
            dokonczone = False
            PRZERWIJ_SLEDZONE.set()
    for z in zadania:
        z.result()          # błąd w wątku nie może zniknąć bez śladu
    teraz = time.time()
    for zegarek, lista in zip(wybrane, wyniki):
        pokaz_wyniki(zegarek, lista, dawne)
        ceny.zapisz_zegarek(zegarek, [{"sklep": domena(url), "cena": c, "stan": s, "link": url, "uwagi": u}
                                      for c, s, url, u in lista], teraz)
    for sklep in sklepy:
        if sklep["status"]:
            ark_s.cell(sklep["wiersz"], ks["Jak skrypt szuka"], sklep["status"])
    print("\nZapisuję wyniki w Excelu, to chwilę potrwa.", flush=True)
    zapisz_do_excela(ceny, skoroszyt, czekaj)
    return dokonczone


def wybierz(skoroszyt, szukane):
    """Warianty do sprawdzenia na początku: ze śledzonych rodzin albo pasujące do polecenia."""
    warianty = wczytaj_warianty(skoroszyt)
    for w in warianty:
        w["klucz_rodziny"] = klucz_rodziny(w["rodzina"])
    if szukane:
        return [w for w in warianty if szukane in uprosc(f"{w['producent']}{w['model']}{w['nazwa']}{w['rodzina']}")
                or szukane in [uprosc(n) for n in w["inne"]]]
    arkusz = skoroszyt[ZEGARKI]
    sledzone = {z["rodzina"] for z in wczytaj_zegarki(arkusz, kolumny(arkusz, KOL_ZEGARKI))}
    return [w for w in warianty if w["klucz_rodziny"] in sledzone]


def main():
    from ceny_bazy import Ceny, sprawdz_wszystko, zapisz_do_excela      # ceny_bazy korzysta z tego pliku

    polecenie = czytaj_polecenie()

    if not PLIK.exists():
        sys.exit(f"Nie ma pliku {PLIK.name}. Przywróć go z kopii.")
    if not mozna_zapisac(PLIK):
        print(f"Uwaga: {PLIK.name} jest otwarty w Excelu. Sprawdzam mimo to, a przed zapisem poczekam, "
              "aż go zamkniesz.", flush=True)
    skoroszyt = wczytaj_skoroszyt()
    brakuje = [n for n in (ZEGARKI, WARIANTY, SKLEPY, HISTORIA) if n not in skoroszyt.sheetnames]
    if brakuje:
        sys.exit(f"W pliku {PLIK.name} brakuje arkusza: {', '.join(brakuje)}.")

    ceny = Ceny()
    if polecenie.zapisz:
        zapisz_do_excela(ceny, skoroszyt)
        return
    sklepy = wczytaj_sklepy(skoroszyt[SKLEPY], kolumny(skoroszyt[SKLEPY], KOL_SKLEPY))
    if not sklepy:
        sys.exit(f"W arkuszu {SKLEPY} nie ma żadnego sklepu do sprawdzenia.")

    szukane = uprosc(" ".join(polecenie.szukane))
    wybrane = wybierz(skoroszyt, szukane)
    if szukane and not wybrane:
        sys.exit(f"Nie ma takiego zegarka w arkuszu {WARIANTY}.")
    if len(wybrane) > MAKS_WYBRANYCH and szukane:
        sys.exit(f"Pasuje {len(wybrane)} wariantów - podaj dokładniejszą nazwę (najwyżej {MAKS_WYBRANYCH} naraz).")
    if wybrane:
        print(f"Sprawdzam {len(wybrane)} wariantów {'wybranych' if szukane else 'śledzonych zegarków'} "
              f"w {len(sklepy)} sklepach naraz.")
        with POSTEP.etap("RAZEM" if szukane else "Etap 1 z 2"):
            # w pełnym przebiegu nie czekamy na Excela po etapie 1: zapis na końcu obejmie też te wyniki
            dokonczone = sprawdz_wybrane(skoroszyt, wybrane, sklepy, ceny, CZEKAJ_NA_EXCEL if szukane else 0)
        if not dokonczone:
            sys.exit(1)
    if szukane:
        return
    del skoroszyt       # na czas sprawdzania plik można otwierać i zmieniać
    sprawdz_wszystko(ceny, sklepy, polecenie.minuty)


class Dziennik:
    """Tekst z okna trafia też do pliku w folderze logi. Paski postępu (postep.py) rysują tylko w `konsola`."""

    def __init__(self, konsola, plik):
        self.konsola, self.plik, self.ostrzezen = konsola, plik, 0

    def write(self, tekst):
        self.konsola.write(tekst)
        if not self.plik.closed:
            self.plik.write(tekst)
        self.ostrzezen += tekst.count("!!")
        return len(tekst)

    def flush(self):
        self.konsola.flush()
        if not self.plik.closed:
            self.plik.flush()

    def isatty(self):
        return self.konsola.isatty()

    def __getattr__(self, nazwa):       # encoding, errors i reszta jak w oknie
        return getattr(self.konsola, nazwa)


def uruchom():
    """main() z zapisem w folderze logi: pełny tekst z okna i jedna linia podsumowania w przebiegi.txt."""
    from ceny_bazy import ZAPIS

    start = datetime.now()
    KATALOG_LOGOW.mkdir(exist_ok=True)
    sciezka = KATALOG_LOGOW / f"{start:%Y-%m-%d_%H%M%S}.txt"
    polecenie = " ".join(sys.argv[1:]) or "pełny przebieg"
    for strumien in (sys.stdout, sys.stderr):
        if hasattr(strumien, "reconfigure"):
            strumien.reconfigure(errors="replace")     # polskie znaki w starszych konsolach Windows
    okno, bledy = sys.stdout, sys.stderr
    wynik = "OK"
    with open(sciezka, "w", encoding="utf-8", errors="replace") as plik:
        dziennik_okna, dziennik_bledow = Dziennik(okno, plik), Dziennik(bledy, plik)
        sys.stdout, sys.stderr = dziennik_okna, dziennik_bledow
        print(f"Start {start:%Y-%m-%d %H:%M:%S}: {polecenie}", flush=True)
        try:
            main()
        except SystemExit as koniec:
            if koniec.code == 1:
                wynik = "przerwany (Ctrl+C)"
            elif koniec.code not in (None, 0):
                wynik = f"zakończony: {koniec.code}"
                if isinstance(koniec.code, str):
                    plik.write(koniec.code + "\n")      # Python wypisze to w oknie dopiero po wyjściu
            raise
        except KeyboardInterrupt:
            wynik = "przerwany (Ctrl+C)"
            raise
        except Exception as blad:
            wynik = f"BŁĄD {type(blad).__name__}: {blad}"
            traceback.print_exc()
            raise SystemExit(2)
        finally:
            ostrzezen = dziennik_okna.ostrzezen + dziennik_bledow.ostrzezen
            sys.stdout, sys.stderr = okno, bledy
            minelo = round((datetime.now() - start).total_seconds() / 60)
            linia = (f"{start:%Y-%m-%d %H:%M} - {datetime.now():%H:%M} ({minelo} min) | {polecenie} | {wynik} | "
                     f"Excel: {ZAPIS['wynik']}, {ZAPIS['odczytow']} nowych odczytów | ostrzeżeń (!!): {ostrzezen} | "
                     f"{sciezka.name}\n")
            with open(KATALOG_LOGOW / "przebiegi.txt", "a", encoding="utf-8") as podsumowanie:
                podsumowanie.write(linia)
            for stary in sorted(KATALOG_LOGOW.glob("20*.txt"))[:-ZOSTAW_LOGOW]:
                stary.unlink(missing_ok=True)


if __name__ == "__main__":
    import porownaj_zegarki     # ten sam moduł, którego używają ceny_bazy.py i baza_zegarkow.py
    porownaj_zegarki.uruchom()
