"""
Opinia, czy zegarek jest wart dzisiejszej najniższej ceny (kolumna w arkuszu Zegarki).
Korzysta z tego ceny_bazy.py - tego pliku nie uruchamia się osobno.

To ocena według stałych reguł, a nie recenzja konkretnego modelu. Zegarek dostaje punkty za:
  marka       ceniona marka zegarkowa +2, popularna +1, mało znana 0, modowa -2 (płaci się głównie za logo)
  cena        względem typowej ceny zegarków z takim samym mechanizmem i marką tej samej klasy:
              najwyżej 70% typowej +1, ponad 150% -1, ponad 250% -2
  obniżka     względem ceny regularnej: od 10% +1, od 30% +2
  minusy      -1: bywał o co najmniej 5% tańszy; -1: zwykły kwarc droższy niż typowy automat cenionej marki
Od 3 punktów TAK, 1-2 RACZEJ TAK, 0 i -1 RACZEJ NIE, niżej NIE.
Gdy nie wiadomo, jaki zegarek ma mechanizm, najlepsza możliwa ocena to RACZEJ TAK.
Cena niższa niż 40% najtańszej w innych sklepach (gdy nikt inny go nie ma: 40% ceny regularnej) to raczej błąd
odczytu albo inny produkt niż okazja, np. pasek za 260 zł pod numerem Tissota PRX: najwyżej RACZEJ TAK z ostrzeżeniem.

Mechanizm i cena regularna pochodzą z arkusza Zegarki (z listy zegarków użytkownika), a dzisiejsza cena to najtańszy
dostępny wariant modelu.

SUPER to wąskie sito na wyjątkowe okazje. Zegarek musi mieć TAK i spełniać wszystkie warunki z jest_super:
ceniona marka, żadnego minusa z listy powyżej, co najmniej 35% poniżej ceny regularnej, co najmniej 20% taniej
niż w każdym innym sklepie, potwierdzona dostępność, świeża cena, najniższa w historii i nie wyższa niż u podobnych.
Próg 35%, bo 30% to w sklepach zwykła promocja (17.12.2026 miało ją ponad 1300 zegarków). Oferty z jednego sklepu
odpadają, bo nie ma jak sprawdzić, czy cena "przed obniżką" była prawdziwa.

Klasy marek poniżej to subiektywny podział - można go zmieniać, wystarczy przenieść markę do innej listy.
"""

from collections import defaultdict
from datetime import datetime, timedelta
from statistics import median

from baza_zegarkow import rodzaj_mechanizmu, uprosc_litery
from porownaj_zegarki import DOSTEPNY, uprosc as uprosc_tekst

SUPER, TAK, RACZEJ_TAK, RACZEJ_NIE, NIE, BRAK_OFERTY = "SUPER", "TAK", "RACZEJ TAK", "RACZEJ NIE", "NIE", "BRAK OFERTY"
KOLORY = {SUPER: "00B050", TAK: "A9D08E", RACZEJ_TAK: "E2EFDA", RACZEJ_NIE: "FFE699", NIE: "F8CBAD"}

SUPER_OBNIZKA = 0.35        # względem ceny regularnej
SUPER_TANIEJ = 0.20         # względem najtańszej oferty w innych sklepach
SUPER_WAZNA_DNI = 2         # starszy odczyt ceny to już nie okazja
PODEJRZANIE_TANIO = 0.4     # względem najtańszej oferty w innych sklepach (albo ceny regularnej)

PREMIUM, CENIONA, POPULARNA, NIEZNANA_MARKA, MODOWA = "premium", "ceniona", "popularna", "mało znana", "modowa"
OPIS_MARKI = {PREMIUM: "marki premium", CENIONA: "cenionej marki", POPULARNA: "popularnej marki",
              NIEZNANA_MARKA: "mało znanej marki", MODOWA: "marki modowej, płacisz głównie za logo"}
PUNKTY_MARKI = {PREMIUM: 2, CENIONA: 2, POPULARNA: 1, NIEZNANA_MARKA: 0, MODOWA: -2}
# z czyimi cenami porównujemy: logo i nieznana marka nie są powodem, żeby płacić więcej niż za popularną
WZORZEC = {PREMIUM: PREMIUM, CENIONA: CENIONA, POPULARNA: POPULARNA, NIEZNANA_MARKA: POPULARNA, MODOWA: POPULARNA}

MARKI = {
    PREMIUM: """Aerowatch, Alpina, Auguste Reymond, Ball, Baume & Mercier, Davosa, Doxa, Eberhard, Epos, Eterna, Fortis,
        Frederique Constant, Glycine, Herbelin, Junghans, Laco, Longines, Maurice Lacroix, Meistersinger, Orient Star, Oris,
        Rado, Schaumburg, Sevenfriday, Squale, U-Boat, Vulcain, Yema, Nomos, Sinn, Tudor, Grand Seiko, Raymond Weil, Stowa,
        Zodiac, Christopher Ward, Formex, Baltic""",
    CENIONA: """Atlantic, Aviator, Balticus, Bauhaus, Błonie, Bulova, Candino, Certina, Ciga Design, Citizen, Claude Bernard,
        Coros, Delbana, Fiyta, G.Gerlach, Garmin, Hamilton, Mido, Henry Archer, Brew, Iron Annie, Junkers, Lip, Luminox, Mathey-Tissot, Mondaine, Mudita, Orient,
        Polar, Roamer, Ruhla, Seiko, Spinnaker, Sternglas, Sturmanskie, Suunto, Swiss Military, Swiss Military by Chrono,
        Swiss Military Hanowa, Tissot, Torii, Traser, Venezianico, Victorinox, Vostok Europe, Vratislavia Conceptum, Xicorr,
        Zeppelin""",
    POPULARNA: """Accurist, Adriatica, AVI-8, Bauhaus Walter Gropius, Bering, Bisset, Caravelle, Casio, Festina, Hanowa, Invicta,
        Jaguar, Kronaby, Le Temps, Lorus, Lotus, Obaku, Pierre Lannier, Rotary, Saint Honore Paris, Sector, Sekonda, Skagen,
        Swatch, Timex, Wenger""",
    MODOWA: """adidas Originals, Anne Klein, Armani Exchange, Aston Martin, Boss, Calvin Klein, Cerruti 1881, Cluse, D1 Milano,
        Daniel Wellington, Diesel, DKNY, Emporio Armani, Escada, Esprit, Fossil, Furla, Glock, Guess, Head, HUGO, Ice Watch,
        Karen Millen, Karl Lagerfeld, Komono, Lacoste, LIU JO, Marc Jacobs, Maserati, Meller, Michael Kors, Missoni, Nautica,
        Nautica N-83, Paul Hewitt, Paul Rich, Philipp Plein, Plein Sport, Police, Puma, Rosefield, Salvatore Ferragamo,
        Santa Barbara, Santa Barbara Polo, Santa Barbara Rocket Polo Club, Ted Baker, Timberland, Tommy Hilfiger,
        U.S. Polo Assn., Versace, Versus Versace""",
}

TYP = {"automatyczny": "automat", "ręcznie nakręcany": "zegarek nakręcany ręcznie", "kwarcowy": "kwarc",
       "solarny": "zegarek solarny", "smartwatch": "smartwatch", "kinetic": "kinetic"}
MIN_DO_WZORCA = 5           # z mniejszej liczby zegarków nie liczymy typowej ceny


def uprosc(tekst):
    return uprosc_tekst(uprosc_litery(str(tekst)))


KLASA = {uprosc(marka): klasa for klasa, lista in MARKI.items() for marka in lista.split(",")}


def klasa_marki(producent):
    return KLASA.get(uprosc(producent), NIEZNANA_MARKA)


def zlote(kwota):
    return f"{kwota:,.0f} zł".replace(",", " ")


# --- mechanizm z arkusza Zegarki --------------------------------------------------

def mechanizm_z_opisu(opis):
    """Kolumna Mechanizm z listy zegarków (np. "Automat Powermatic 80", "Kwarc solar (Eco-Drive)") -> rodzaj
    mechanizmu z TYP albo None, gdy nie wiadomo (np. "Zależnie od wersji")."""
    opis = str(opis or "").lower()
    if opis.startswith("automat"):
        return "automatyczny"
    if opis.startswith("ręczny"):
        return "ręcznie nakręcany"
    if "solar" in opis or "eco-drive" in opis:
        return "solarny"
    if opis.startswith(("kwarc", "mecha-kwarc")):
        return "kwarcowy"
    return rodzaj_mechanizmu(opis) or None


# --- ocena --------------------------------------------------------------------

def typowe_ceny(zegarki):
    """(klasa marki, mechanizm) -> mediana dzisiejszych cen; mechanizm None to wszystkie zegarki tej klasy."""
    ceny = defaultdict(list)
    for z in zegarki:
        if z["cena"]:
            ceny[klasa_marki(z["producent"]), None].append(z["cena"])
            if z["mechanizm"]:
                ceny[klasa_marki(z["producent"]), z["mechanizm"]].append(z["cena"])
    return {k: median(lista) for k, lista in ceny.items() if len(lista) >= MIN_DO_WZORCA}


def jest_super(zegarek, obnizka, stosunek, minusy):
    """Czy zegarek oceniony na TAK jest wyjątkową okazją (warunki na początku pliku)."""
    cena, inne = zegarek["cena"], zegarek["inne"]
    return (klasa_marki(zegarek["producent"]) in (PREMIUM, CENIONA)
            and not minusy
            and obnizka >= SUPER_OBNIZKA
            and bool(inne) and round(1 - cena / min(inne), 2) >= SUPER_TANIEJ
            and zegarek["stan"] == DOSTEPNY
            and isinstance(zegarek["kiedy"], datetime) and datetime.now() - zegarek["kiedy"] <= timedelta(days=SUPER_WAZNA_DNI)
            and (not zegarek["rekord"] or cena <= zegarek["rekord"] + 0.01)
            and stosunek is not None and stosunek <= 1.5)


def ocen(zegarek, typowe):
    """(ocena, uzasadnienie). zegarek: producent, model, cena, regularna, rekord, mechanizm oraz
    inne (ceny w pozostałych sklepach), stan i kiedy (dostępność i data odczytu najtańszej oferty)."""
    cena, mechanizm, klasa = zegarek["cena"], zegarek["mechanizm"], klasa_marki(zegarek["producent"])
    if not cena:
        return BRAK_OFERTY, "dziś nigdzie go nie kupisz"
    punkty = PUNKTY_MARKI[klasa]
    powody = [f"{TYP.get(mechanizm, 'zegarek')} {OPIS_MARKI[klasa]}"]

    stosunek, minusy = None, 0
    typowa = typowe.get((WZORZEC[klasa], mechanizm)) or typowe.get((WZORZEC[klasa], None))
    if typowa:
        stosunek = cena / typowa
        punkty += 1 if stosunek <= 0.7 else 0 if stosunek <= 1.5 else -1 if stosunek <= 2.5 else -2
        opis = "tanio" if stosunek <= 0.7 else "cena w normie" if stosunek <= 1.5 else "drogo" if stosunek <= 2.5 else "bardzo drogo"
        podobne = "podobne" if WZORZEC[klasa] == klasa else "podobne popularnych marek"
        powody.append(f"{opis} ({podobne} kosztują ok. {zlote(round(typowa, -1))})")
    automat = typowe.get((CENIONA, "automatyczny"))
    if mechanizm == "kwarcowy" and automat and cena > automat:
        minusy += 1
        powody.append("za tyle są już automaty cenionych marek")

    obnizka = round(1 - cena / zegarek["regularna"], 2) if zegarek["regularna"] else 0
    if obnizka >= 0.1:
        punkty += 2 if obnizka >= 0.3 else 1
        powody.append(f"dziś {obnizka:.0%} taniej niż regularnie")
    elif obnizka >= 0.02:
        powody.append(f"mała obniżka ({obnizka:.0%})")
    else:
        powody.append("bez obniżki")
    if zegarek["rekord"] and zegarek["rekord"] <= 0.95 * cena:
        minusy += 1
        powody.append(f"bywał za {zlote(zegarek['rekord'])}, warto poczekać")

    punkty -= minusy
    ocena = TAK if punkty >= 3 else RACZEJ_TAK if punkty >= 1 else RACZEJ_NIE if punkty >= -1 else NIE
    if not mechanizm:
        powody.append("nie wiadomo, jaki ma mechanizm")
        ocena = RACZEJ_TAK if ocena == TAK else ocena
    wzorzec = min(zegarek["inne"]) if zegarek["inne"] else zegarek["regularna"]
    if wzorzec and cena < PODEJRZANIE_TANIO * wzorzec:
        skad = "w innych sklepach od" if zegarek["inne"] else "cena regularna"
        powody.insert(0, f"podejrzanie tanio ({skad} {zlote(wzorzec)}) - sprawdź, czy to ten zegarek")
        return (RACZEJ_TAK if ocena == TAK else ocena), "; ".join(powody)
    if ocena == TAK and jest_super(zegarek, obnizka, stosunek, minusy):
        ocena = SUPER
        powody = ["w tej cenie musisz kupić!"] + powody + [f"w innych sklepach od {zlote(min(zegarek['inne']))}"]
    return ocena, "; ".join(powody).replace("!;", "!")
