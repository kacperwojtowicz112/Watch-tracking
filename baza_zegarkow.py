"""
Ceny z list kategorii zegarownia.pl i zegaris.pl oraz numery modeli - do użytku prywatnego.
Korzysta z tego ceny_bazy.py - tego pliku nie uruchamia się osobno.

Oba sklepy nie mają mapy strony, więc ich ceny pochodzą z list kategorii: na jednej stronie listy jest
12-100 zegarków, więc skrypt nie wchodzi na stronę każdego produktu. Pobrane strony leżą w folderze
strony_sklepow/ i są używane ponownie przez 12 godzin, więc przerwane pobieranie można wznowić.
Po odczytaniu cen skrypt je usuwa.

Tu są też zasady zapisu numerów modeli (klucz_modelu), z których korzystają pozostałe pliki.
"""

import gzip
import re
import shutil
import threading
import time
import unicodedata
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

from porownaj_zegarki import (BRAK, DOSTEPNY, FOLDER, NIEZNANA, LinkNieaktualny, Pobieracz, SklepOdmawia,
                              na_liczbe, uprosc)
from postep import POSTEP

KATALOG_STRON = FOLDER / "strony_sklepow"
STRONY_WAZNE_GODZIN = 12
MAKS_STRON = 1000           # bezpiecznik na jedną listę
ILE_STRON = {"zegarownia.pl": 194, "zegaris.pl": 257, "happytime.com.pl": 17}     # ile stron miały listy - do paska postępu
CZAS_ODCZYTU = 240          # sekundy na odczytanie pobranych list i zapis w Excelu

# sklep -> [(nazwa listy, adres pierwszej strony, wzór adresu kolejnych stron)]
LISTY = {
    "zegarownia.pl": [
        ("meskie", "https://zegarownia.pl/zegarki-meskie", "https://zegarownia.pl/zegarki-meskie?p={nr}"),
        ("damskie", "https://zegarownia.pl/zegarki-damskie", "https://zegarownia.pl/zegarki-damskie?p={nr}"),
    ],
    "zegaris.pl": [("wszystkie", "https://zegaris.pl/zegarki-sklep", "https://zegaris.pl/zegarki-sklep?page={nr}")],
}
# happytime.com.pl (dodany 22.12.2026): mapa strony jest z 2020 r. (linki prowadzą na stronę główną), a wyszukiwarkę
# zabrania robots.txt, więc ceny są z list męskich zegarków marek z listy, które sklep ma (ok. 17 stron).
# Inną markę dopisz tu: kategoria to fragment adresu happytime.com.pl/zegarki_meskie/<kategoria>.
MARKI_HAPPYTIME = {"casio": "Casio", "orient": "Orient", "orient_star": "Orient Star", "seiko": "Seiko",
                   "citizen": "Citizen", "timex": "Timex", "doxa": "Doxa", "bulova": "Bulova"}
LISTY["happytime.com.pl"] = [(kat, f"https://happytime.com.pl/zegarki_meskie/{kat}",
                              f"https://happytime.com.pl/zegarki_meskie/{kat}?page={{nr}}") for kat in MARKI_HAPPYTIME]


# --- pobieranie list ---------------------------------------------------------

def plik_strony(sklep, lista, nr):
    return KATALOG_STRON / sklep / f"{lista}-{nr:03}.html.gz"


def jest_swieza(plik):
    return plik.exists() and time.time() - plik.stat().st_mtime < STRONY_WAZNE_GODZIN * 3600


def pobierz_strone(pobieracz, url, plik):
    if jest_swieza(plik):
        return gzip.decompress(plik.read_bytes())
    for proba in range(3):
        try:
            tresc = pobieracz.pobierz(url, timeout=60).content
            break
        except requests.RequestException:      # chwilowy błąd sieci lub serwera
            if proba == 2:
                raise
            time.sleep(30 * (proba + 1))
    plik.parent.mkdir(parents=True, exist_ok=True)
    plik.write_bytes(gzip.compress(tresc, 5))
    return tresc


def ma_nastepna(html, wzor, nr):
    """Czy strona ma odnośnik do strony nr+1 tej samej listy."""
    adres = wzor.format(nr=nr + 1).split("://", 1)[1].split("/", 1)[1]
    return re.search(re.escape(adres).encode() + rb'(?!\d)', html) is not None


PRZERWIJ = threading.Event()        # ustawiane po Ctrl+C


def pobierz_sklep(sklep):
    """Pobiera wszystkie strony list jednego sklepu i pokazuje postęp. Zwraca listę błędów."""
    POSTEP.dodaj(sklep, ILE_STRON.get(sklep, 100), 3.5, potem=CZAS_ODCZYTU)
    bledy = pobierz_listy(sklep)
    POSTEP.zakoncz(sklep, "przerwane" if bledy else "")
    return bledy


def pobierz_listy(sklep):
    pobieracz, bledy = Pobieracz(), []
    for lista, pierwsza, wzor in LISTY[sklep]:
        nr = 1
        while nr <= MAKS_STRON:
            if PRZERWIJ.is_set():
                return bledy + [f"{sklep}, lista {lista}: przerwano na stronie {nr}"]
            try:
                html = pobierz_strone(pobieracz, pierwsza if nr == 1 else wzor.format(nr=nr), plik_strony(sklep, lista, nr))
            except LinkNieaktualny:
                break
            except SklepOdmawia as blad:
                return bledy + [f"{sklep}, lista {lista}, strona {nr}: {blad}"]
            except (ValueError, requests.RequestException) as blad:
                bledy.append(f"{sklep}, lista {lista}, strona {nr}: {blad}")
                break
            POSTEP.krok(sklep)
            if not ma_nastepna(html, wzor, nr):
                break
            nr += 1
    return bledy


def usun_strony(sklepy=LISTY):
    for sklep in sklepy:
        shutil.rmtree(KATALOG_STRON / sklep, ignore_errors=True)
    if KATALOG_STRON.exists() and not any(KATALOG_STRON.iterdir()):
        KATALOG_STRON.rmdir()


# --- odczyt kafelków z list -----------------------------------------------------
# Każda funkcja zwraca wiersze: producent, model, nazwa, cena, stan, link, opis.

def txt(element):
    return " ".join(element.get_text(" ").replace("\u200d", "").split()) if element else ""


def kwota(element):
    return na_liczbe(txt(element)) if element else None


def kafle_zegarownia(strona):
    for k in strona.select("li.product-item"):
        link = k.select_one("a.product-item-link")
        if link:
            stara = kwota(k.select_one(".old-price"))
            nowa = kwota(k.select_one(".special-price")) or (None if stara else kwota(k.select_one(".price-container")))
            yield {"producent": txt(link.select_one(".product-item-link__manufacturer")),
                   "nazwa": txt(link.select_one(".product-item-link__name")),
                   "model": re.sub(r"\(.*", "", txt(link.select_one(".product-item-link__sku"))),
                   "link": link["href"], "cena": nowa,
                   "stan": BRAK if re.search("niedostępny|wyprzedany", txt(k), re.I) else
                   DOSTEPNY if re.search(r"dostawa (24h|do \d+ dni)", txt(k), re.I) else NIEZNANA,
                   "opis": link.get("title", "")}


def kafle_zegaris(strona):
    for k in strona.select("article.product-miniature"):
        link = k.select_one(".product-title a")
        if link:
            yield {"producent": "", "nazwa": txt(link), "model": "", "link": link["href"], "cena": kwota(k.select_one(".price")),
                   "stan": NIEZNANA, "opis": txt(k.select_one(".product-detail"))}


def kafle_happytime(strona):
    """Kafel: tytuł "Zegarek CASIO GA-2100-1AER", cena, dostępność w schema.org i nalepka "Produkt dostępny" (wysyłka
    24h). Bez nalepki strona produktu mówi "Na zamówienie do 3 dni" - to też da się kupić. Markę daje tytuł
    (a gdy jej tam nie ma - adres /zegarki_meskie/<marka>/...), numer - tytuł."""
    marki = sorted(MARKI_HAPPYTIME.values(), key=len, reverse=True)       # Orient Star przed Orient
    for k in strona.select("article.js-product-miniature"):
        link = k.select_one("h4 a[href]") or k.select_one("a.product_img_link[href]")
        if not link:
            continue
        nazwa = txt(link) or link.get("title", "")
        tytul = uprosc(re.sub(r"^zegarek\s+", "", nazwa, flags=re.I))
        sciezka = link["href"].split("://", 1)[-1].split("/")
        producent = (next((m for m in marki if tytul.startswith(uprosc(m))), "")
                     or MARKI_HAPPYTIME.get(sciezka[2] if len(sciezka) > 3 else "", ""))
        stan = (k.select_one('[itemprop="availability"]') or {}).get("content", "")
        wiersz = {"producent": producent, "nazwa": nazwa,
                  "model": model_z_tytulu(re.sub(r"^zegarek\s+|\(.*?\)", " ", nazwa, flags=re.I), producent, set())
                  if producent else "",
                  "link": link["href"], "cena": kwota(k.select_one("span.price")),
                  "stan": BRAK if re.search(r"OutOfStock|SoldOut|Discontinued", stan) or re.search("niedostępn", txt(k), re.I)
                  else DOSTEPNY if "InStock" in stan or re.search("Produkt dostępny", str(k)) else NIEZNANA,
                  "opis": txt(k.select_one(".product-desc"))}
        yield wiersz
        # "ORIENT RA-AC0M01S10B (RA-AC0M01S30B)": ten sam zegarek w innej wersji regionalnej - ta sama oferta
        for inny in re.findall(r"\(([^()]*\d[^()]*)\)", nazwa):
            if producent and len(uprosc(inny)) >= 5 and uprosc(inny) != uprosc(wiersz["model"]):
                yield {**wiersz, "model": inny.strip()}


CZYTNIKI = {"zegarownia.pl": kafle_zegarownia, "zegaris.pl": kafle_zegaris, "happytime.com.pl": kafle_happytime}


def czytaj_plik(zadanie):
    sklep, plik = zadanie
    strona = BeautifulSoup(gzip.decompress(Path(plik).read_bytes()), "lxml")
    poczatek, kiedy = LISTY[sklep][0][1], Path(plik).stat().st_mtime
    return [{**w, "sklep": sklep, "link": urljoin(poczatek, w["link"]), "kiedy": kiedy}
            for w in CZYTNIKI[sklep](strona) if w["cena"]]


def czytaj_wszystko(sklepy=LISTY):
    zadania = [(sklep, str(plik)) for sklep in sklepy for lista, _, _ in LISTY[sklep]
               for plik in sorted((KATALOG_STRON / sklep).glob(f"{lista}-[0-9]*.html.gz")) if jest_swieza(plik)]
    with ProcessPoolExecutor() as procesy:
        return [w for wiersze in procesy.map(czytaj_plik, zadania, chunksize=8) for w in wiersze]


# --- numery modeli -----------------------------------------------------------------

# dopiski przy marce, np. "Casio Outlet"
PROMOCJA = re.compile(r"\s*-?\s*\b(promocja|taniej|bf|limited|vintage|outlet)\s*$", re.I)
# używane, powystawowe, zestawy z dodatkami i rzeczy, które nie są zegarkami na rękę
POMIJANE = re.compile(r"używan|powystawow|-wyp\d|(smart|fashion) ring|budzik|zegar ścienn|rotomat|zestaw dla par|"
                      r"\+ ?(bezel|pasek)", re.I)
# marki, których zegaris.pl nie podaje w osobnym polu, inne zapisy znanych marek i literówki z tytułów
MARKI_Z_TYTULU = {
    "ggerlach": "G.Gerlach", "balticus": "Balticus", "blonie": "Błonie", "zodiakmechaniczny": "Błonie", "torii": "Torii",
    "gshock": "Casio", "babyg": "Casio", "versus": "Versus Versace", "ttouch": "Tissot", "qlocktwo": "Qlocktwo",
    "uspoloassn": "U.S. Polo Assn.", "swissmilitary": "Swiss Military", "salvatoreferragamo": "Salvatore Ferragamo",
    "marcjacobs": "Marc Jacobs", "karenmillen": "Karen Millen", "missoni": "Missoni", "head": "Head", "ouime": "Oui & Me",
    "avi8": "AVI-8", "lenovo": "Lenovo", "adidas": "adidas Originals", "tommyhilfier": "Tommy Hilfiger",
    "frederigueconstant": "Frederique Constant", "citizern": "Citizen", "adtiatica": "Adriatica", "luijo": "LIU JO"}
# numery pisane ze spacjami: Oris 01 733 7730 4154-07 4 24 64EB, Aerowatch 41985 AA02 M
NUMERY_ZE_SPACJAMI = {
    "oris": re.compile(r"\b0\d \d{3} \d{4} \d{4}(?:[- ]07(?: \d{1,2}){3}(?:[A-Z]{1,3}\b| (?:P?EB|T?LC|FC)\b)?|[- ]?set\b)?", re.I),
    "aerowatch": re.compile(r"\b\d{5} [A-Z]{1,2}\d{2,3}(?: DIA)?(?: M\b)?")}
CASIO = re.compile(r"^(casio|g-?shock|baby-?g|edifice|pro\s?trek)\b", re.I)
KONCOWKA_CASIO = re.compile(r"(\d[a-z]{0,2}?\d?)v?(?:er|ef|eg)$")     # GA-2100-1A1ER i GA-2100-1A1 to ten sam zegarek


def bez_akcentow(tekst):
    return unicodedata.normalize("NFKD", tekst).encode("ascii", "ignore").decode()


def uprosc_litery(tekst):
    return bez_akcentow(tekst.replace("ł", "l").replace("Ł", "L"))


def klucz_modelu(model, producent):
    klucz = uprosc(model)
    if CASIO.match(producent):
        return KONCOWKA_CASIO.sub(r"\1", klucz)
    if producent.lower() == "aerowatch":       # zegarki.zgora.pl: A 42997 AA02 M
        klucz = re.sub(r"^a(?=\d)", "", klucz)
    # krótkie numery mogą się powtarzać u różnych producentów
    return klucz if len(klucz) >= 7 else uprosc(bez_akcentow(producent)) + ":" + klucz


def producent_z_tytulu(tytul, producenci):
    tytul = re.sub(r"^(zegarek|smartwatch|męski|damski|\W)+(?=\s)", "", tytul.strip(), flags=re.I)
    uproszczony = uprosc(uprosc_litery(tytul))
    marki = sorted([(uprosc(uprosc_litery(p)), p) for p in producenci] + list(MARKI_Z_TYTULU.items()),
                   key=lambda m: len(m[0]), reverse=True)
    na_poczatku = next((nazwa for marka, nazwa in marki if uproszczony.startswith(marka)), "")
    if na_poczatku:
        return na_poczatku
    slowa = f" {' '.join(re.findall('[a-z0-9]+', uprosc_litery(tytul).lower()))} "      # "AOST26039 adidas Originals"
    return next((nazwa for p, nazwa in [(p, p) for p in producenci] + [("balticus", "Balticus")]
                 if f" {' '.join(re.findall('[a-z0-9]+', uprosc_litery(p).lower()))} " in slowa), "")


def model_z_tytulu(tytul, producent, znane):
    """Numer modelu z nazwy produktu: najpierw taki, który zna inny sklep, potem najdłuższe słowo z cyfrą."""
    wzor = NUMERY_ZE_SPACJAMI.get(uprosc(producent))
    if wzor and wzor.search(tytul):
        return wzor.search(tytul)[0]
    slowa = [s for s in tytul.replace("(", " ").replace(")", " ").split() if uprosc(s) != uprosc(producent)]
    for ile in (5, 4, 3, 2, 1):
        for i in range(len(slowa) - ile, -1, -1):
            kandydat = " ".join(slowa[i:i + ile])
            if re.search(r"\d", kandydat) and len(uprosc(kandydat)) >= 5 and klucz_modelu(kandydat, producent) in znane:
                return dalsze_czlony(slowa, i + ile - 1, kandydat)
    z_cyfra = [s for s in slowa if re.search(r"\d", s) and len(uprosc(s)) >= 5 and not re.fullmatch(r"[\d.,x]+(mm|m|atm)", s, re.I)]
    if not z_cyfra:
        return ""
    najdluzsze = max(z_cyfra, key=len)
    return dalsze_czlony(slowa, slowa.index(najdluzsze), najdluzsze)


def dalsze_czlony(slowa, i, model):
    """Numery ze spacjami, np. Roamer 718833 41 55 70."""
    if re.fullmatch(r"\d{5,}", slowa[i]):
        reszta = re.match(r"(\d\d[A-Za-z]{0,3} ){2,}", " ".join(slowa[i + 1:]) + " ")
        if reszta:
            return f"{model} {reszta[0].strip()}"
    return model


def uzupelnij_modele(wiersze):
    """Producent, numer i klucz każdego zegarka z list. zegaris.pl podaje tylko nazwę, więc numer jest
    wyciągany z nazwy - najchętniej taki, który podaje też zegarownia."""
    for w in wiersze:
        w["producent"] = PROMOCJA.sub("", re.sub(r"\s+", " ", w["producent"]).strip())
        w["model"] = w["model"].strip()
        w["klucz"] = klucz_modelu(w["model"], w["producent"]) if w["model"] else ""
    znane = {w["klucz"] for w in wiersze if w["klucz"]}
    producenci = sorted({w["producent"] for w in wiersze if len(w["producent"]) > 1}, key=len, reverse=True)
    for w in wiersze:
        if w["model"] and not w["producent"]:
            w["producent"] = producent_z_tytulu(w["nazwa"], producenci)
        if not w["model"]:
            w["producent"] = producent_z_tytulu(w["nazwa"], producenci)
            w["model"] = model_z_tytulu(w["nazwa"], w["producent"], znane)
            bez_marki = uprosc(uprosc_litery(w["nazwa"])).replace(uprosc(uprosc_litery(w["producent"])), "")
            if w["producent"] and (w["model"] or len(bez_marki) > 2):      # bez numeru (np. "Balticus Gwiezdny Pył") kluczem jest cała nazwa
                klucz = klucz_modelu(w["model"] or bez_marki, w["producent"])
                w["klucz"] = klucz if w["model"] or klucz in znane else "nazwa:" + uprosc(uprosc_litery(w["nazwa"]))
    return [w for w in wiersze if w["klucz"]]


def tylko_zegarki(wiersze):
    """Odczyty z rozpoznanym modelem (pole klucz), bez używanych, powystawowych i dodatków."""
    return [w for w in uzupelnij_modele(wiersze)
            if not POMIJANE.search(f"{w['nazwa']} {w['opis']} {w['model']} {w['link']}")]


def rodzaj_mechanizmu(tekst):
    for wzor, rodzaj in ((r"smartwatch", "smartwatch"), (r"solar|eco-?drive|światłem", "solarny"),
                         (r"ręczn\w* (na|naci)", "ręcznie nakręcany"), (r"automat", "automatyczny"),
                         (r"kinetic", "kinetic"), (r"kwarc|bateri", "kwarcowy")):
        if re.search(wzor, tekst, re.I):
            return rodzaj
    return None
