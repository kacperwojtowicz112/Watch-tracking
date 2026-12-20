"""
Paski postępu na dole okna, po jednym na sklep, i łączny czas do końca.

    with POSTEP.etap("Etap 1 z 2"):
        POSTEP.dodaj("zegarek.net", ile=643, na_sztuke=3.5)
        POSTEP.krok("zegarek.net")

Zwykłe print() działa w tym czasie normalnie: tekst pojawia się nad paskami. Gdy wynik idzie do pliku
zamiast do okna, zamiast pasków co 5 minut pojawia się jedna linia podsumowania. Gdy sys.stdout ma pole
`konsola` (Dziennik w porownaj_zegarki.py), paski są rysowane tylko tam, a do logu trafia ich stan na koniec etapu.
"""

import os
import shutil
import sys
import threading
import time
from collections import deque
from contextlib import contextmanager
from datetime import datetime, timedelta

SZEROKOSC_PASKA = 20
CO_ILE_LINIA = 300          # sekundy między podsumowaniami, gdy wynik idzie do pliku
DNI = ("pon.", "wt.", "śr.", "czw.", "pt.", "sob.", "niedz.")


def czas(sekundy):
    """75 -> '1 min', 5000 -> '1 h 23 min'"""
    minuty = max(1, round(sekundy / 60))
    return f"{minuty} min" if minuty < 60 else f"{minuty // 60} h {minuty % 60:02} min"


def pasek(ulamek):
    pelne = int(max(0.0, min(1.0, ulamek)) * SZEROKOSC_PASKA)
    return "█" * pelne + "░" * (SZEROKOSC_PASKA - pelne)


class Zadanie:
    def __init__(self, nazwa, ile, na_sztuke, potem, limit):
        self.nazwa, self.ile, self.na_sztuke, self.potem, self.limit = nazwa, ile, na_sztuke, potem, limit
        self.zrobione, self.opis, self.gotowe = 0, "", False
        self.kroki = deque([time.time()], maxlen=60)        # tempo liczone z ostatnich kroków

    def zostalo(self):
        """Sekundy do końca zadania (razem z tym, co następuje zaraz po nim)."""
        if self.gotowe:
            return 0
        tempo = self.na_sztuke
        if len(self.kroki) > 10:
            tempo = (self.kroki[-1] - self.kroki[0]) / (len(self.kroki) - 1)
        wynik = max(0, self.ile - self.zrobione) * tempo
        return min(wynik, max(0, self.limit - time.time())) + self.potem

    def linia(self):
        if self.gotowe:
            koncowka = self.opis or "gotowe"
        elif self.opis:
            koncowka = self.opis
        else:
            koncowka = f"zostało {czas(self.zostalo() - self.potem)}"
        ulamek = 1 if self.gotowe and not self.opis else self.zrobione / max(1, self.ile)
        return f"  {self.nazwa:<23}{pasek(ulamek)} {ulamek:>4.0%}  {f'{self.zrobione}/{self.ile}':<11}{koncowka}"


class Postep:
    def __init__(self):
        self.zamek = threading.RLock()
        self.zadania, self.tytul, self.start = {}, "", 0.0
        self.okno = None            # prawdziwe wyjście, gdy paski są włączone
        self.narysowane = 0         # ile linii zajmują teraz paski
        self.reszta = {}            # niedokończone linie z print(), osobno dla każdego wątku

    @contextmanager
    def etap(self, tytul):
        self.zadania, self.tytul, self.start = {}, tytul, time.time()
        self.okno, sys.stdout = sys.stdout, self
        self.ekran = getattr(self.okno, "konsola", self.okno)     # paski tylko na ekranie, nie w pliku z logiem
        self.terminal = self.okno.isatty()
        if self.terminal and os.name == "nt":
            os.system("")           # włącza obsługę kursora w starszym oknie PowerShella
        koniec = threading.Event()
        zegar = threading.Thread(target=self._odswiezaj, args=(koniec,), daemon=True)
        zegar.start()
        try:
            yield self
        finally:
            koniec.set()
            zegar.join()
            with self.zamek:
                self._zmaz()
                if self.terminal:
                    self.okno.write("\n".join(self._linie()) + "\n")
                sys.stdout, self.okno = self.okno, None

    # --- zadania (bez włączonego etapu nic nie robią) ---

    def dodaj(self, nazwa, ile, na_sztuke, potem=0, limit=float("inf")):
        """na_sztuke: spodziewane sekundy na krok, potem: sekundy pracy po ostatnim kroku, limit: koniec czasu."""
        with self.zamek:
            self.zadania[nazwa] = Zadanie(nazwa, ile, na_sztuke, potem, limit)

    def krok(self, nazwa, ile=1):
        with self.zamek:
            zadanie = self.zadania.get(nazwa)
            if zadanie:
                zadanie.zrobione += ile
                zadanie.ile = max(zadanie.ile, zadanie.zrobione)
                zadanie.kroki.append(time.time())

    def opisz(self, nazwa, opis):
        with self.zamek:
            if nazwa in self.zadania:
                self.zadania[nazwa].opis = opis

    def zakoncz(self, nazwa, opis=""):
        with self.zamek:
            zadanie = self.zadania.get(nazwa)
            if zadanie:
                zadanie.gotowe, zadanie.opis = True, opis
                if not opis:
                    zadanie.ile = zadanie.zrobione

    # --- rysowanie ---

    def _linie(self):
        minelo = time.time() - self.start
        zostalo = max((z.zostalo() for z in self.zadania.values()), default=0)
        ulamek = minelo / (minelo + zostalo + 1e-9)
        razem = f"  {self.tytul:<23}{pasek(ulamek)} {ulamek:>4.0%}  "
        if zostalo:
            koniec = datetime.now() + timedelta(seconds=zostalo)
            razem += f"zostało ok. {czas(zostalo)} (do {DNI[koniec.weekday()]} {koniec:%H:%M}), "
        razem += f"minęło {czas(minelo)}"
        return [z.linia() for z in self.zadania.values()] + [razem]

    def _zmaz(self):
        if self.narysowane:
            self.ekran.write(f"\x1b[{self.narysowane}A\x1b[J")
            self.narysowane = 0

    def _rysuj(self):
        if not self.terminal or not self.zadania:
            return
        szerokosc, wysokosc = shutil.get_terminal_size()
        linie = [""] + self._linie()
        linie = [l[:szerokosc - 1] for l in linie[-max(1, wysokosc - 2):]]      # zawinięta linia popsułaby rysunek
        self._zmaz()
        self.ekran.write("\n".join(linie) + "\n")
        self.ekran.flush()
        self.narysowane = len(linie)

    def _odswiezaj(self, koniec):
        ostatnia = time.time()
        while not koniec.wait(1):
            with self.zamek:
                self._rysuj()
                if not self.terminal and self.zadania and time.time() - ostatnia >= CO_ILE_LINIA:
                    ostatnia = time.time()
                    self.okno.write("\n".join(self._linie()) + "\n")
                    self.okno.flush()

    # --- to, czego print() oczekuje od sys.stdout ---

    def write(self, tekst):
        with self.zamek:
            watek = threading.get_ident()
            calosc = self.reszta.pop(watek, "") + tekst
            linie, _, reszta = calosc.rpartition("\n")
            if reszta:
                self.reszta[watek] = reszta
            if "\n" in calosc:
                self._zmaz()
                self.okno.write(linie + "\n")
                self._rysuj()
        return len(tekst)

    def flush(self):
        with self.zamek:
            if self.okno:
                self.okno.flush()

    def isatty(self):
        return self.terminal


POSTEP = Postep()
