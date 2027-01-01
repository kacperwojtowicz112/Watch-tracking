# Wybór zegarka i porównywarka cen

Kontekst z rozmów z 16-18.12.2026. Użytkownik pisze po polsku, odpowiadaj po polsku.

## Cel

Użytkownik chce kupić zegarek męski i znaleźć go w najniższej cenie w zaufanym sklepie. Do porównywania cen służy `porownaj_zegarki.py`.

**Nowa baza (od 24.12.2026, prośba użytkownika: „10k to za dużo”):**
- Lista: plik `Zegarki męskie do 2000 zł – ceny regularne.xlsx` (98 modeli, ten sam układ co dawny plik). Zastąpił `Zegarki męskie 500–10 000 zł – ceny regularne.xlsx`, który usunięto z folderu (jest w historii git).
- Zasada: zwykła cena w sklepach („Średnia na co dzień” z aplikacji) do 2000 zł; do 3000 zł tylko ocena co najmniej 4, bo użytkownik pozwolił na droższe, „jeśli jakość i opinie przewyższają cenę”.
- Zostały 42 dawne modele (z ich wariantami i historią). Usunięte 77: wszystko powyżej 3000 zł; modele 2000-3000 zł z oceną 3 (Seiko Solar Diver SNE, Brew Metric, Błonie Zodiak, Presage Cocktail GMT, Balticus Stardust; pierwsze cztery wróciły w drugiej partii); MoonSwatch i Scuba Fifty Fathoms (tylko w salonach Swatch); Victorinox FieldForce GMT i Henry Archer Nordsø (bez cen); Hamilton PSR (4000 zł). Tissot PRX 40 Powermatic 80 (zwykle ok. 3400 zł) i Orient Star Semi-Skeleton (ok. 3300 zł) odpadły o włos.
- Nowe 19 (marka, model, warianty): G-Shock DW-5600E, Casio Duro MDV-106/107, Edifice EFR-S108D, G-Shock GM-2100, Citizen NH8350/NH8390, Seiko Classic Automatic SRPH, Seiko Prospex Monster SRPD25/27/29, King Turtle SRPE03-09, Orient Mako II / Ray II FAA02, Orient Sun and Moon RA-AK00, Timex Weekender, Waterbury (Traditional / Classic), Marlin Automatic, Tissot T-Classic Tradition T063.610, Gentleman Quartz T127.410, Hamilton Khaki Field Quartz, Atlantic Worldmaster (bez chronografów), Spinnaker Fleuss SP-5055, Traser P67 Officer Pro. Ocena, werdykt, cena regularna i opis to szacunek Claude'a (z wiedzy, nie z cennika); źródło ceny „Sklepy PL” albo „Szacunek”.
- Warianty nowych modeli (387) wyciągnięte z zapamiętanych map sklepów (`mapy_sklepow/`), bez nowych zapytań: wzorzec adresu i numeru dla każdej rodziny, filtry nazw (np. Sun and Moon bez Defendera, Waterbury bez Ace, Metropolitan i GMT), duplikaty po `klucz_modelu`. Skrypty jednorazowe w scratchpadzie `nowa_baza\` (`rodziny.py`, `wydobadz.py`, `buduj.py`), tam też kopia plików sprzed zmiany (`kopia\`).
- Odrzucone przy wyborze: Victorinox FieldForce i Timex Expedition Scout (adresy w sklepach mają same numery, nie da się pewnie przypisać wariantów); Błonie (sklepy podają nazwy zamiast numerów); Pulsar, Festina, Adriatica (marki popularne/modowe); Vostok (Rosja). Lorus doszedł w drugiej partii (tylko automaty RL4 z mechanizmem Seiko).
- Historia: zostały tylko wiersze wariantów z nowej listy (z 6117 do 3091). `ceny.db` bez zmian, bo zna już strony sklepów „na stronie” z numerami.
- Druga partia (ten sam dzień, prośba: „około 100, chcę mieć duży wybór”), skrypt `dopisz.py`, kopia stanu przed nią w `kopia2\`: 33 nowe modele (Casio Vintage A168/A158 i A700W, Royale AE-1200WH, G-Shock GW-B5600, GM-5600 i GX-56, Edifice ECB-2000, Pro Trek PRW-35/PRG-340, Citizen CA0690/CA0695 i AW1231, Seiko 5 Sports SRPE (40 mm), Presage Style60's SRPG, Prospex „Arnie” SNJ, Orient Defender II i Bambino Open Heart, Timex Marlin Jet Automatic i Waterbury Heritage Automatic, Tissot PRX 35 Quartz, Supersport Chrono, Chrono XL, Carson Premium i Seastar 1000 Chronograph, Bulova Marine Star, Surveyor, Classic Sutton i Precisionist, Atlantic Seahunter i Seaflight, Traser P67 SuperSub i P96, Lorus Sports Automatic RL4, Mondaine SBB Classic/Evo2, Xicorr). Wróciły 4 modele 2000-3000 zł z oceną 3, z wariantami i historią z kopii (Seiko Solar Diver SNE, Brew Metric, Błonie Zodiak, Presage Cocktail GMT). Tissot PR 100 i Everytime Gent dostały wszystkie warianty linii (T150.410, T143.410; nazwy modeli bez numeru wariantu). Duże rodziny przycięte do wariantów z co najmniej 2 sklepów (albo 12 najpopularniejszych), żeby przebieg nie urósł za bardzo: Warianty 789 -> 1292 (dawna baza 988, przebieg ok. 43 min). Odrzucone: Certina DS-8 i Luminox (adresy bez pewnych numerów). PRX 35 zostało w całości, choć sklepy nazywają część wariantów „lady” (model unisex).

**Stan sprzed nowej bazy (19.12.2026):**
- Od 18.12.2026, na prośbę użytkownika, cały projekt opiera się **tylko** na zegarkach z jego pliku `Zegarki męskie 500–10 000 zł – ceny regularne.xlsx` (110 modeli; plik leży w folderze projektu). Dawna Baza ok. 37 tys. zegarków została usunięta, bo sprawdzanie trwało za długo. 19.12.2026 folder `archiwum/` (stary kod, stara baza i Excel) trafił do Kosza Windows, a z `ceny.db` usunięto wiersze zegarków spoza listy (z 58 do 3 MB, wynik w Excelu bez zmian).
- Do listy dopisano 8 dawnych kandydatów z rozmowy z 16.12 (lista niżej), więc arkusz Zegarki ma 118 wierszy.
- Użytkownik nie wybrał jeszcze modelu.
- Pierwszy pełny przebieg 19.12.2026 (21:5x-22:2x, ok. 30 minut, kod wyjścia 0) dał 763 nowe odczyty i 91 modeli do kupienia. Opinie: TAK 42, RACZEJ TAK 47, RACZEJ NIE 2, BRAK OFERTY 27; nie było SUPER ani „podejrzanie tanio”. Pięć sklepów na Shopify dostało 429 (patrz „Blokady”).
- Przegląd z 19.12.2026 wieczorem (sondy w scratchpadzie, nie w projekcie):
  - wszystkie linki z arkusza Zegarki sprawdzone na żywo;
  - poprawione numery wariantów, usunięte warianty spoza rodziny;
  - dopisane warianty Christopher Ward;
  - włączone sklepy Longines, Christopher Ward i zegarki.pl;
  - zegaris.pl przestawiony na strony produktów (patrz „Etap 2”);
  - drugi przebieg 19.12 (23:16-23:57, kod 0), potem osobno Christopher Ward i GM-B2100AD-5AER;
  - wynik: 93 modele do kupienia; TAK 41, RACZEJ TAK 49, RACZEJ NIE 2, SUPER 1 (Orient Bambino RA-AC0019L10B za 949 zł w zegarek.net, sprawdzone na żywo; inne sklepy 1106-1580 zł), BRAK OFERTY 25;
  - plik otwiera się w Excelu;
  - przy okazji naprawiony błąd w `Szukacz._pobierz_mape`: kolejka była tą samą listą co mapy podane w arkuszu, więc podana mapa pasująca do `POMIN_MAPY` (np. „image”) była pomijana.

## Repozytorium (od 20.12.2026)

Projekt leży w `Desktop\projekt\Watch-tracking`, czyli w repozytorium git użytkownika na GitHubie o tej samej nazwie (20.12.2026 zmieniona z Watch-trancking, folder i adres remote też). Commity i push robi użytkownik. `.gitignore` pomija pamięć podręczną: `mapy_sklepow/`, `strony_sklepow/`, `kursy.json`, `odmowy.json`, `__pycache__/`. `ceny.db` i oba pliki Excela są w repozytorium. Zadanie w Harmonogramie wskazuje na `uruchom_codziennie.cmd` w tym folderze.

## Wymagania użytkownika

- Zegarek męski, na co dzień, ale dobrze wyglądający z eleganckim ubraniem.
- Dobre opinie, dobra jakość, w miarę prestiżowa marka.
- Budżet: najpierw 500-600 zł, potem 1000-1500 zł. Lista z 18.12 obejmowała 550-13 700 zł (cena regularna). Od 24.12.2026: do 2000 zł, wyjątkowo do 3000 zł (patrz „Nowa baza”).
- Tylko sprawdzone, wiarygodne sklepy.

## Lista zegarków użytkownika

Od 24.12.2026 plik `Zegarki męskie do 2000 zł – ceny regularne.xlsx` (98 modeli w wierszach 6-103, posortowane po cenie regularnej); wcześniej `Zegarki męskie 500–10 000 zł – ceny regularne.xlsx` (110 modeli). Arkusz Zegarki: wiersze 1-3 to tytuł i uwagi, nagłówek jest w wierszu 5. Opisy poniżej (dawni kandydaci, PSR, modele bez wariantów) dotyczą głównie dawnej listy; z kandydatów zostali wszyscy, PSR odpadł.

Kolumny: Marka, Model, Cena regularna, Ocena (1–5), Werdykt w cenie regularnej, Styl, Mechanizm, Średnica (mm), Źródło ceny, Dlaczego warto / uwagi. Werdykt, Styl i Źródło ceny mają listy rozwijane (arkusz Dropdown options).

Model to rodzina, np. „Tissot PRX 40 Powermatic 80”, a nie jeden numer katalogowy. Ceny w pliku są często szacunkiem z EUR/GBP.

**Dawni kandydaci** (dopisani na końcu arkusza Zegarki, każdy z jednym wariantem, Śledzony = tak):

| Model | Numer | Cena regularna |
|---|---|---|
| Tissot PR 100 | T150.410.11.041.00 | 1450 zł |
| Tissot Everytime Gent | T143.410.16.041.00 | 1300 zł |
| Tissot Classic Dream | T129.410.16.013.00 | 1300 zł |
| Casio Edifice | EFK-100D-2AER | 1299 zł |
| Orient Flusso | RA-BB0202N30B | 1350 zł |
| Citizen Super Titanium | AW1240-57E | 1390 zł |
| Seiko Classic | SUR309P1 | 1200 zł |
| Seiko Classic | SUR555P1 | 1500 zł |

**Dopisany 20.12.2026 na prośbę użytkownika:** Hamilton American Classic PSR Digital Quartz.
- Ostatni wiersz arkusza Zegarki, Śledzony = tak, cena regularna 4000 zł (hamiltonwatch.com/pl-pl).
- Warianty: H52414130 (bransoleta) i H52414131 (zielony wyświetlacz, bransoleta).
- Sprzedaje go też zegarki.pl.
- PSR 74 (H52304130, H52314130, mniejszy) to osobny model i nie został dodany.
- Kopia sprzed zmiany: scratchpad `diag\historia_przed_PSR.xlsx`.
- 21.12.2026: Ocena 3 i werdykt „Warto dla stylu” (ikoniczny design, ale 4000 zł za kwarc). Kaliber H-10e potwierdzony na hamiltonwatch.com.

Śledzone są też całe rodziny Orient Bambino i Citizen Tsuyosa NJ0150 (dawni kandydaci, teraz na liście użytkownika).

**Rekomendacja z rozmowy 16.12:** Tissot PR 100 jako najbardziej uniwersalny; wśród automatów Citizen Tsuyosa. Odradzane były marki modowe (Hugo Boss, Emporio Armani, Daniel Wellington).

## Plik `historia_cen.xlsx` (od 18.12.2026)

Arkusze:
- **Zegarki:** jeden wiersz na model z listy. Najpierw 10 kolumn użytkownika (z listami rozwijanymi i kolorami z jego pliku), potem kolumny liczone przez skrypt: Najniższa cena teraz, Wariant (numer), Sklep, Dostępność, Link, Ostatnie sprawdzenie, Najniższa cena w historii, Najniższa w historii: wariant, sklep i data, Średnia cena w historii (wariantu pokazanego teraz), Najniższa teraz jako % średniej, Wariantów, Status, Opinia: czy wart tej ceny, Śledzony. Model pokazuje najtańszy dziś dostępny wariant. Kolejność wierszy i własne kolumny zostają.
- **Warianty:** numery katalogowe każdego modelu (kolory, paski, bransolety), 988 wierszy (19.12.2026: −7, +27 Christopher Ward; 20.12: +2 Hamilton PSR). Kolumny: Rodzina (= „Marka Model” z arkusza Zegarki), Producent, Model (numer), Inne numery (inny zapis tego samego numeru, oddzielone średnikiem), Nazwa, Cena regularna, ceny teraz i w historii oraz kolumna z ceną dla każdego sprawdzanego sklepu. Użytkownik może dopisywać i usuwać wiersze. Rodzina, której nie ma w Zegarkach, dostaje tam nowy wiersz.
- **Sklepy:** 58 wierszy, 27 sprawdzanych (od 19.12.2026; 9 nowych wierszy to odrzuceni kandydaci z powodem w Uwagach). Kolumny: Sklep, Wyszukiwarka (adres z `{numer}`), Sprawdzać, Uwagi, Jak skrypt szuka (wypełnia skrypt), oraz od 18.12:
  - Mapa strony: adresy map oddzielone spacją, gdy domyślne z robots.txt nie wystarczają;
  - Adresy zawierają: filtr adresów, kilka możliwości po średniku (np. `/pl-pl/`; w sklepach Shopify z domeną, np. `brew-watches.com/products/`, bo mapy mają też wersje językowe, np. japońską w jenach);
  - Numer modelu: „na stronie”, gdy adresy nie mają numerów (skrypt czyta „Kod producenta” albo sku/mpn z JSON-LD);
  - Marki: tylko te marki (sklepy producentów).
- **Historia:** jak wcześniej, jeden wiersz to okres stałej ceny (Od, Do, Sprawdzeń, Producent, Model, Nazwa, Sklep, Cena, Dostępność, Link, Uwagi). Przeniesiono tylko wiersze wariantów z listy (1869 z ok. 66 tys.), resztę z `ceny.db` przepisał `--zapisz`. Po 1 000 000 wierszy powstaje Historia 2.
- **Opis listy:** uwagi z nagłówka pliku użytkownika. **Dropdown options** (ukryty): listy rozwijane.

Przed zapisem `uporzadkuj_widoki` (ceny_bazy.py) układa od nowa widok każdego arkusza. Każde `freeze_panes` w openpyxl dopisuje zaznaczenia i 19.12.2026 Excel uznał przez to plik za uszkodzony.

Średnie w Historii to wartości, nie formuły. Po ręcznej zmianie w Historii przelicza je `--zapisz`.

## Skrypty

Python 3.9+, zależności w `requirements.txt`: `requests`, `beautifulsoup4`, `openpyxl`, `lxml`.

**Od 20.12.2026:**
- **Logi.** `uruchom()` w porownaj_zegarki.py opakowuje `main()`: pełny tekst z okna trafia do `logi/RRRR-MM-DD_GGMMSS.txt` (zostaje `ZOSTAW_LOGOW` = 30), a jedna linia do `logi/przebiegi.txt` (start-koniec, polecenie, wynik, stan zapisu Excela z `ceny_bazy.ZAPIS`, liczba „!!”). `Dziennik` kopiuje stdout i stderr do pliku. Paski z postep.py rysują tylko w `Dziennik.konsola`, a do logu idzie ich stan na koniec etapu. `uruchom_codziennie.cmd` dopisuje do przebiegi.txt start i kod wyjścia. Folder `logi/` jest w .gitignore.
- **Otwarty Excel.** Skrypt nie kończy już pracy na starcie, gdy plik jest otwarty. `zapisz_do_excela(..., czekaj=CZEKAJ_NA_EXCEL)` czeka do 60 min na zamknięcie (`poczekaj_na_plik`, co 15 s). Po etapie 1 pełnego przebiegu i w środku etapu 2 `czekaj=0`, bo końcowy zapis i tak obejmie te odczyty. Gdy plik zmienił się od wczytania (`skoroszyt.wczytany` z `wczytaj_skoroszyt`), jest wczytywany od nowa, żeby nie nadpisać zmian użytkownika. Wtedy przepadają tylko wpisy etapu 1 w „Jak skrypt szuka”.

```
python porownaj_zegarki.py               # śledzone, potem wszystkie warianty (Ctrl+C przerywa i zapisuje)
python porownaj_zegarki.py --minuty 60   # strony produktów najwyżej 60 minut
python porownaj_zegarki.py H70455140     # wybrane (numer, nazwa wariantu albo rodziny, producent), do 100
python porownaj_zegarki.py --zapisz      # przepisuje ceny z ceny.db do Excela, bez internetu
```

- `porownaj_zegarki.py`: start, etap 1 (śledzone: każdy wariant w każdym sklepie, sklepy równolegle), odczyt cen ze stron, `Szukacz` (mapy stron, wyszukiwarki), `Robots`, `Pobieracz`, kursy walut.
- `ceny_bazy.py`: etap 2 (wszystkie warianty), `ceny.db`, zapis Excela, `Klucze` (numery i Inne numery wariantów), `klucz_z_adresu`.
- `baza_zegarkow.py`: listy kategorii zegarownia.pl, zegaris.pl i happytime.com.pl (`LISTY`, pamięć stron w `strony_sklepow/` na 12 h) oraz zasady numerów (`klucz_modelu`). Od 19.12.2026 nie uruchamia się go osobno: czytniki pięciu innych sklepów i odczyt szkła, wodoszczelności i średnicy usunięte.
- `opinie.py`: opinia, czy zegarek wart dzisiejszej ceny.
- `postep.py`: paski postępu.
- `uruchom_codziennie.cmd`: start z Harmonogramu zadań Windows. Zadanie „Porownywarka cen zegarkow” (od 19.12.2026) do 31.12.2026 działało codziennie o 12:00; od 31.12 startuje przy logowaniu i przy odblokowaniu (opis niżej, „Start przy logowaniu”). Od 21.12 do 22.12 miało też zapasowe 16:00 i 20:00 (patrz „Tryb gry Avasta”); 22.12 użytkownik kazał je usunąć, bo przebieg o 12:00 po zmianie w Avaście zadziałał. Uruchamia się tylko, gdy użytkownik jest zalogowany. Ma ustawione: wybudzanie, nadrabianie pominiętego uruchomienia, limit 6 h, bez drugiej kopii naraz. Python: `C:\Users\kacpe\anaconda3\python.exe`. Po błędzie (np. gdy Excel jest otwarty) okno zostaje na godzinę, po sukcesie na 5 minut. 20.12 o 12:00 zadanie nie zostawiło śladu (historia zadań była wyłączona, przyczyna nieznana). Od 20.12 historia zadań jest włączona (dziennik Microsoft-Windows-TaskScheduler/Operational). Próbne uruchomienie z Harmonogramu 20.12 o 13:05 zakończyło się kodem 0 (skrypt pracował 13:05-13:41).

**Tryb gry Avasta i zapasowe godziny (21.12.2026):**
- 21.12 przebieg o 12:00 się nie odbył. O 10:54:28 tryb Nie przeszkadzać Avasta, który włącza się przy aplikacji pełnoekranowej, wyłączył kilkanaście zadań Harmonogramu, w tym nasze, a włączył je z powrotem dopiero o 12:50.
- Ślad w historii zadań: zadanie „\AVAST Software\Gaming mode Task Scheduler recovery” zmienione w tej samej sekundzie. Te same wyłączenia były 20.12 od 14:23.
- Windows nie nadrabia uruchomień pominiętych, gdy zadanie było wyłączone, mimo StartWhenAvailable.
- Użytkownik odznaczył w Avaście (Ustawienia > Wydajność > Tryb Nie przeszkadzać) opcję „Wstrzymaj aktualizacje Windowsa”. Prawdopodobnie to ona wyłączała zadania.
- 26.12 o 12:00 zadanie się nie uruchomiło (zdarzenie 332: użytkownik nie był zalogowany, komputer wybudził się 11:59 i zasnął 12:02). Ręczny przebieg o 16:11 trafił na skanowanie HTTPS Avasta (certyfikaty „Avast Web/Mail Shield Root”, `CERTIFICATE_VERIFY_FAILED` we wszystkich sklepach): wynik z 647 odczytami poszedł na GitHuba. Poprawka: `porownaj_zegarki.py` wywołuje `truststore.inject_into_ssl()` (pakiet jest już w Anacondzie), więc Python ufa certyfikatom z magazynu Windows. Tego dnia plik `.cmd` dostawał też „Odmowa dostępu” przy zapisie do `logi\` (również z Harmonogramu; Python i git pisały normalnie), więc brakuje wierszy „Harmonogram” i `ostatni_udany.txt` nie został zaktualizowany; podejrzenie: osłona przed ransomware Avasta blokuje cmd.exe na Pulpicie.
- Poprawki po raporcie z 30.12.2026 (prośba użytkownika: „wprowadź poprawki dla punktów 1-4”):
  1. zegarek.net od 25.12 po ok. 125 stronach przestaje na wiele godzin odpowiadać na połączenia z naszego IP (ConnectTimeout; 30.12 o 14:00 nawet robots.txt, ponad godzinę po przebiegu). Wcześniej 213-238 stron dziennie przechodziło. `TEMPO_SKLEPOW` w `porownaj_zegarki.py`: przerwa 8 s i limit 110 zapytań na przebieg (wszystkie zapytania do sklepu, oba etapy; `LimitZapytan` kończy sklep bez zapisu błędu, strony czekają w kolejce od najdawniej sprawdzonych). Jeśli limit okaże się za niski albo za wysoki, zmieniać tylko tam.
  2. Shopify (timex.eu, brew-watches.com, henryarcher.com): 429 przychodziło od razu na starcie etapu 2, w tej samej minucie we wszystkich, bo wspólna kolejka Shopify działała dopiero po pierwszej odpowiedzi z nagłówkiem Shopify. Teraz `SKLEPY_SHOPIFY` są w kolejce od pierwszego zapytania, a wspólna przerwa to `PRZERWA_SHOPIFY` = 10 s. Pojedyncze zapytanie testowe 30.12 (robots.txt i sitemap.xml timex.eu, nasz User-Agent) dostało 200, więc to limit tempa, nie stała blokada.
  3. Sprawdzać = nie dla 8 sklepów bez żadnego modelu z nowej listy: alpinawatches.com, balticus-watches.com, doxawatches.com, nomos-glashuette.com, junghans.de, christopherward.com, longines.com, zatokazegarkow.pl.
  4. Wycofane modele: dopisane warianty z zapisanych map sklepów i nowe nazwy rodzin: G-Shock DW-5600E / DW-5600UE (DW-5600UE-1ER), Edifice EFK-100 (automat) (dawniej tylko EFK-100D-2AER; +5 wersji), Prospex „Arnie” (SNJ025 – SNJ039) (+SNJ031-039), Prospex King Turtle (SRPE03 – SRPE09, SRPG19, SRPK01). Monster SRPD i Spinnaker Fleuss SP-5055 nie mają w sklepach zwykłego następcy (tylko edycje limitowane), GW-B5600 jest niedostępny we wszystkich 17 wersjach - bez zmian. Skrypt: scratchpad `poprawki_3012\nastepcy.py`, tam też kopia plików sprzed zmian.
- 30.12.2026 (prośba: „usuń z listy te, na które nie ma szansy, zastąp je ciekawymi modelami”): usunięte 6 modeli, które od dodania ani razu nie były dostępne i nie mają następcy: Citizen BM8180 (żaden sklep nie podaje ceny), G-Shock GW-B5600 (17 wersji, wszędzie BRAK), Seiko Monster SRPD i Spinnaker Fleuss SP-5055 (wycofane), Traser P96 i P67 SuperSub (wszędzie BRAK, dolinski.pl zabroniony w robots.txt). Zamiast nich (z zapisanych map, każdy w 4-7 sklepach): Casio G-Shock GBD-200, G-Shock Mudman GW-9500, Citizen Eco-Drive BM7108, Citizen Promaster Land Eco-Drive (BN40), Seiko 5 Sports Field / Flieger (SRPJ81 – SRPJ89), Zeppelin LZ127 / New Captain's Line (automat). Historia bez wierszy usuniętych modeli (8249 -> 8124), Warianty 1309. Skrypt `nowa_baza\zamien.py`, kopia w `nowa_baza\kopia3\`. Zostały z modeli nigdy niedostępnych te, którym 30.12 dopisano nowe numery (DW-5600UE, Edifice EFK-100, Arnie SNJ031-039, King Turtle SRPK01) - jeśli po kilku przebiegach dalej nic, też do wymiany.
- 22.12 przebieg o 12:00 zadziałał (12:00-12:43, kod 0, push), więc zapasowe wyzwalacze 16:00 i 20:00 usunięto; zostało samo 12:00. Gdyby przebiegi znów znikały, można je dodać z powrotem: logika pomijania zostaje w skrypcie.
- Pomijanie (do 31.12): `uruchom_codziennie.cmd` po udanym przebiegu zapisywał `%date%` w `logi\ostatni_udany.txt`. Od 26.12 ten zapis był blokowany (patrz wyżej), plik stoi na 25.12 i nie jest już używany.

**Start przy logowaniu i odblokowaniu (31.12.2026):**
- 31.12 przebieg o 12:00 się nie odbył (nie nadrobiony, ręczny start 12:36). Użytkownik kazał zamiast 12:00: „niech się pobiera codziennie przy pierwszym uruchomieniu i odblokowaniu komputera”.
- Wyzwalacze: logowanie (`AtLogOn`) i odblokowanie (`MSFT_TaskSessionStateChangeTrigger`, StateChange 8), oba dla KW-DESKTOP\kacpe z opóźnieniem 2 min. Ustawienia: tylko z siecią (RunOnlyIfNetworkAvailable), bez wybudzania, IgnoreNew, limit 6 h. Kopia zadania sprzed zmiany: scratchpad `poprawki_3012\zadanie_przed_zmiana.xml`.
- Pomijanie: na starcie `.cmd` jednolinijkowiec Pythona szuka w `logi\przebiegi.txt` wiersza z dzisiejszą datą (ISO) i „pełny przebieg | OK |” (w regexie `pe.ny`, bez polskiej litery w pliku cmd). Jest: tylko `:dopchnij` (zaległy commit) i koniec, bez wpisu w logu (żeby każde odblokowanie nie dopisywało wiersza). Nie ma albo był błąd: pełny przebieg. Python, bo zapisy cmd do `logi\` są od 26.12 blokowane. Sprawdzone 31.12: próbny start po udanym przebiegu skończył się od razu, kod 0.
- Ograniczenia: gdy komputer stoi odblokowany przez noc albo budzi się bez ekranu blokady, nowy dzień nie ma startu aż do następnego logowania lub odblokowania. Po nieudanym przebiegu okno czeka godzinę (zadanie trwa), potem kolejne odblokowanie próbuje znowu.

**Automatyczny push (od 20.12.2026):**
- Po przebiegu z kodem 0 `uruchom_codziennie.cmd` (`:wyslij`) robi `git commit -- historia_cen.xlsx` z opisem „Ceny z <data>”. Commituje tylko ten plik, nawet gdy inne zmiany są przygotowane do commita.
- Potem `git push origin main`. Gdy push zostanie odrzucony: `pull --rebase --autostash` i drugi push. Gdy znowu się nie uda: `rebase --abort`, commit zostaje lokalnie, a w logu pojawia się wpis.
- Bez zmian w pliku nic nie wysyła. `GIT_TERMINAL_PROMPT=0` i `GCM_INTERACTIVE=never` sprawiają, że wygasłe logowanie kończy się błędem, zamiast czekać na okno.
- Wynik każdej wysyłki trafia do `logi/przebiegi.txt` (linie „GitHub: …”).
- `ceny.db` nie jest wysyłany automatycznie (3 MB dziennie). Użytkownik wysyła go ręcznie.
- Logowanie: credential.helper = manager (Git Credential Manager 2.4.1), skonfigurowane 20.12.
- Przetestowane na lokalnym klonie bare (scratchpad `test_push`): zmiana, bez zmian, nowszy commit na zdalnym, przebieg z błędem, niedostępny zdalny.
- Przy okazji naprawiony błąd: `echo … kod %KOD%>> plik` przy KOD=0 dawało `0>>` (przekierowanie strumienia 0), więc linia „koniec” nie trafiała do logu. Przekierowania stoją teraz na początku linii (`>> plik echo …`).

**Aplikacja Streamlit (od 20.12.2026):**
- `aplikacja/app.py` tylko czyta historia_cen.xlsx z folderu głównego przez openpyxl (`st.cache_data`, kluczem jest chwila zmiany pliku).
- Aplikacja leży w osobnym folderze z własnym `aplikacja/requirements.txt` (wersje przypięte: streamlit 1.68.0, pandas 3.1.2, openpyxl 3.1.5), bo Streamlit Community Cloud szuka listy bibliotek najpierw obok pliku aplikacji. Główny `requirements.txt` jest dla skryptu.
- Publikacja online robi użytkownik: share.streamlit.io, repo Watch-tracking, gałąź main, plik `aplikacja/app.py`. Repozytorium jest publiczne (`git ls-remote` działa bez logowania), więc aplikacja też będzie publiczna. Dane online zmieniają się po pushu historia_cen.xlsx.
- Średnia na co dzień (od 22.12.2026, prośba użytkownika: cena regularna nie mówi, za ile zegarek kupuje się „na co dzień”), funkcja `srednia_na_co_dzien`:
  - Dla każdego dnia z ostatnich `DNI_SREDNIEJ` (30) dni najniższa cena kupna modelu (dostępny / nie podano); okres Od-Do liczy się do każdego dnia, który obejmuje. Średnia z tych dziennych minimów; dni bez oferty pomijane.
  - Kolumny w zakładce Zegarki zaraz po cenie teraz: „Średnia na co dzień”, „Wobec zwykłej” (% ze znakiem; minus = taniej niż zwykle, tak chciał użytkownik; sortowanie rosnąco, czyli okazje na górze), dalej „Dni średniej”; także metryka w Szczegółach modelu i opcje sortowania.
  - Kolumna Excela „Średnia cena w historii” zniknęła z tabeli: uśrednia wszystkie warianty i sklepy (ważone liczbą sprawdzeń), więc dla modeli z drogimi wariantami jest zawyżona.
  - Pierwsze dni (16-18.12, mniej sklepów) i dzień 18.12 w zegarek.net trochę zawyżają średnią; z czasem to się rozmyje.
- Najniżej w historii (od 22.12.2026), funkcje `wczesniejsze_ceny` i `najnizej_w_historii`:
  - Model trafia tu, gdy Najniższa cena teraz ≤ Najniższa cena w historii + 0,5 zł (kolumny z arkusza Zegarki; dla wariantów z Warianty).
  - Rekord: „nowe minimum”, gdy cena jest o co najmniej `PROG_TANIEJ` (1%) niższa od najniższej ceny z okresów zaczętych przed dniem ostatniego sprawdzenia; inaczej „równe minimum”. Bez wcześniejszych cen: „pierwsza cena”.
  - Domyślny filtr: nowe minima i oferty, które same (ten sam link) kosztowały wcześniej co najmniej 1% więcej (najwyższa cena tego linku w historii, liczona w `wczesniejsze_ceny` jako „Ta oferta wcześniej”; widać ją tylko jako „Spadek”). Kolumny „Ta oferta wcześniej” i „Kiedy droższa” użytkownik kazał usunąć z tabel 22.12.
  - Odrzucone podejścia: „% średniej” z Zegarki porównuje najtańszy wariant ze średnią wszystkich wariantów (Balticus Stardust wychodził 33% „poniżej średniej”, choć nie potaniał); dzienne minimum modelu zawyżały pierwsze dni, gdy sprawdzano mniej sklepów.
  - 22.12 wszystkie modele z obniżką brały się z dnia 18.12 w zegarek.net (patrz Sklepy).
- Naprawione 22.12: strona sklepu „na stronie”, która była stroną wariantu z listy, a przestała podawać jego numer (albo pokazuje inny zegarek), dostawała w `ceny.db` klucz "" bez wiersza w Historii. Excel liczył dobrze, ale Historia pamiętała ostatnią cenę jako dostępną (wkruk.pl: Seiko SNE575P1 2090 zł, SSC961P1 3400 zł, Maurice Lacroix AI1108 4990 zł). Teraz `sprawdz_strony` zapisuje ją pod starym numerem (`poprzedni`) jako „link nieaktualny” z uwagą „sprawdź ręcznie”. Trzem zgubionym ofertom przywrócono klucz w `ceny.db` (kopia: scratchpad `diag\ceny_przed_naprawa_kluczy.db`) i sprawdzono je 22.12 13:15: wszystkie trzy nie mają już numeru. Po tym aplikacja zgadza się z kolumną Najniższa cena teraz dla wszystkich modeli.
- Zakładki: Zegarki, Zmiany od wczoraj, Najniżej w historii, Szczegóły modelu (warianty, wykres historii z Historia: okres Od-Do jako dwa punkty), Wszystkie warianty, Sklepy.
- Wygląd (od 22.12.2026, prośba użytkownika o ładniejszą aplikację):
  - Motyw w `.streamlit/config.toml` w folderze głównym (Streamlit czyta go z folderu startu: aplikacja.cmd i Community Cloud startują z głównego). Jasne ciepłe tło, granatowy tekst i panel boczny, mosiężny akcent; czcionki Inter i Fraunces (nagłówki) z Google Fonts. W `font` nie dopisywać zapasowych czcionek po przecinku: Streamlit bierze wszystko po pierwszym „:” jako adres.
  - Nagłówek („hero”), karty „Okazje dnia” i nagłówek w Szczegółach to HTML przez `st.html` ze stylami na górze app.py; teksty z Excela idą przez `html.escape`.
  - Okazje dnia: do 4 modeli po filtrach z „Wobec zwykłej” ≤ `OKAZJA` (-3%) i średnią z co najmniej 3 dni.
  - Kolory w tabelach przez pandas Styler (`pokoloruj`): opinia jak w Excelu, procenty zielone/czerwone, słowa w Zmiana/Rekord. Uwaga: przy Stylerze Streamlit pokazuje tekst ze Stylera we wszystkich kolumnach bez `format` w column_config, więc każda liczbowa kolumna stylowanej tabeli musi mieć format.
  - „Wobec zwykłej” i „Wobec regularnej” zaokrąglone do całych procent (bez „-0%”).
  - „Wobec regularnej” (dawniej „Taniej niż regularnie”, zmiana 22.12 na prośbę użytkownika): cena teraz / cena regularna - 1, minus = taniej, jak „Wobec zwykłej”. Filtr w panelu: „Wobec ceny regularnej najwyżej (%)”, 50 = wyłączony. Kolumna „Rabat” w wariantach zostaje dodatnia (to rabat z Excela).
  - Wykres historii w Altair (schodkowy, kliknięcie sklepu w legendzie go wyróżnia, przerywana linia to średnia na co dzień).
  - Sprawdzanie wyglądu: serwer `streamlit run` na wolnym porcie i zrzut przez Edge headless z DevTools (sam `--screenshot` łapie tylko ekran ładowania).
- Zmiany od wczoraj (od 21.12.2026), funkcja `zmiany_od_wczoraj`:
  - Oferta to para wariant + sklep + link. Ten sam wariant bywa w sklepie pod kilkoma linkami w różnych cenach (np. Nomos pasek i bransoleta), więc sama para wariant + sklep dawała złe minimum.
  - Stan „przed” to ostatni okres oferty zaczęty przed północą dnia ostatniego sprawdzenia, a „teraz” to jej ostatni okres w ogóle.
  - Wiersze z Dostępność „błąd” są pomijane. Liczą się tylko „dostępny” i „nie podano”.
  - Zmiana z tą samą kwotą w walucie (z Uwag „cena X EUR”) to „tylko kurs waluty”, domyślnie ukryta. Dla modelu wystarczy ten sam sklep.
  - Sprawdzone 21.12: najniższa cena „teraz” zgadza się z kolumną Najniższa cena teraz w Zegarkach dla wszystkich 119 modeli.
- Na komputerze uruchamia ją `aplikacja.cmd`: tworzy `.venv` z `aplikacja/requirements.txt` i startuje `streamlit run aplikacja/app.py`.
- Osobne środowisko jest potrzebne, bo w Anacondzie pyarrow, numexpr i bottleneck są zbudowane pod NumPy 1.x, a zainstalowany jest NumPy 2.4. Przez to `st.dataframe` się wysypuje.
- W `.venv` 20.12: streamlit 1.68, pandas 3.1, pyarrow 26.
- W pandas 3 `astype(str)` zostawia NaN, więc tekst do wyszukiwania składa `tekst_wierszy`. Numery są zamieniane na tekst, bo Arrow nie przyjmuje kolumn z liczbami i tekstami naraz. Zamiast `use_container_width` jest `width="stretch"`.
- Test bez przeglądarki: `streamlit.testing.v1.AppTest` (skrypt w scratchpadzie `st_test\test_app.py`).

**Etap 1:** warianty rodzin z Śledzony = „tak”. Linki z Historii i `ceny.db`, a gdy ich brak, szukanie w mapie strony: najpierw po numerze, potem po Inne numery. Adres musi wskazywać ten wariant tak samo jak w etapie 2: numer jako całe słowa adresu, wygrywa najdłuższy pasujący numer z listy, krótki numer tylko z nazwą producenta w adresie lub domenie. Bez tego Sinn 556 I łapał stronę 556 I B, a numer Nomosa 739 adresy innych zegarków.

**Etap 2:** zegarownia.pl, zegaris.pl i happytime.com.pl nie mają (aktualnej) mapy strony, więc skrypt czyta ich listy kategorii; reszta sklepów ze stron produktów z mapy.
- Z list zapisywane są tylko warianty z listy. Od 19.12.2026 wcześniej trafiało tam ok. 17,7 tys. zegarków zegarowni na przebieg, a `ceny.db` puchła.
- zegarownia.pl: cena i dostępność z list.
- zegaris.pl (`LISTY_TYLKO_LINKI`): z list tylko linki (`Ceny.dodaj_strony`), a cena i dostępność ze strony produktu, jak w sklepach z mapą (`sprawdz_strony(..., z_mapy=False)`, uruchamiane po odczycie list).
- Powód zmiany dla zegaris.pl: lista nie podaje dostępności. 19.12 sześć z siedmiu najtańszych ofert z tych list było na stronie wyprzedanych, a strona Bambino RA-AC0P04Y10B za 864 zł przekierowywała na listę Seiko. Kolejka (`ODSTEP`): niesprawdzone, potem od najstarszej ceny; ponownie po 20 h, niedostępne i błędy po 7 dniach, nieaktualne po 30. W sklepach „na stronie” skrypt raz czyta każdą stronę zegarka marek z listy (w sklepach z wieloma markami filtr po nazwie marki w adresie) i zapamiętuje numer; strony innych zegarków sprawdza ponownie po 30 dniach.

**happytime.com.pl (od 22.12.2026):** PrestaShop za Cloudflare, robots.txt pozwala na listy i strony produktów, zabrania wyszukiwarki (`/*pl/szukaj`, `controller=search`).
- Mapa strony (`1_index_sitemap.xml` → `1_pl_0_sitemap.xml`, adresy w CDATA) jest z 2020 r.: 5333 adresy, linki prowadzą na stronę główną. Dlatego sklep jest w `LISTY_ZAMIAST_STRON`, jak zegarownia.pl.
- Listy: `baza_zegarkow.MARKI_HAPPYTIME` (casio, orient, orient_star, seiko, citizen, timex, doxa, bulova), adres `zegarki_meskie/<marka>?page=N`; 22.12 było to 17 stron, ok. 579 zegarków. Nowa marka: dopisać kategorię do `MARKI_HAPPYTIME`.
- Czytnik `kafle_happytime`: marka z tytułu „Zegarek CASIO …” (gdy jej brak, z adresu), numer z tytułu (`model_z_tytulu`). Numer w nawiasie, np. „RA-AC0M01S10B (RA-AC0M01S30B)”, to ta sama oferta w innej wersji regionalnej i daje drugi wiersz; w `ceny.db` link jest kluczem, więc zostaje ten numer, który jest w Warianty.
- Dostępność: wszystkie kafelki mają schema.org `InStock`; nalepka „Produkt dostępny” to wysyłka 24h, bez niej strona produktu mówi „Na zamówienie do 3 dni”. Użytkownik zdecydował: oba liczą się jako „dostępny”.
- 22.12: 41 wariantów z listy (40 ofert), z czego taniej niż gdzie indziej m.in. CasiOak GA-2100SU-1AER 334 zł, Seiko SRPD51K1 1289 zł. Próba na kopii projektu, potem jednorazowo sam happytime w prawdziwym projekcie (po pełnym przebiegu o 12:00).

**Sklepy „na stronie” (od 20.12.2026):**
- `numery_ze_strony` bierze sku/mpn także z `offers`, łącznie z AggregateOffer, bo Shopify podaje numer często tylko tam.
- Gdy strona nie ma żadnego numeru, `sprawdz_strony` próbuje `klucz_z_adresu`.
- Gdy na co najmniej 10 przeczytanych stronach nie ma żadnego numeru, sklep dostaje ostrzeżenie „!!”.
- Powód zmiany: alpinawatches.com. 19.12 skrypt przeczytał 115 stron Alpiny i na żadnej nie znalazł numeru, więc nie było ani jednej ceny. Część adresów ma numer, np. `pilot-automatic-al-525bbg4s26`.
- Strony Alpiny bez numeru mają ustawione `kiedy=0`, więc zostaną sprawdzone od razu.
- Struktury strony Alpiny nie dało się zobaczyć: 20.12 o 14:28 sonda dostała 429 już na pierwsze zapytanie i Alpina jest w `odmowy.json` do 22.12. Możliwe, że Shopify/Cloudflare odpowiada automatom inną stroną.
- Junghans (19/216 z ceną) i Doxa (13/130) są w porządku: strony bez ceny to zegarki spoza listy, a wszystkie warianty z listy mają cenę.

**Inny produkt pod numerem zegarka:** gdy strona ma jeden produkt, a jego sku lub mpn to numer wariantu z doklejonym drugim numerem (co najmniej 5 cyfr), strona jest „nieaktualna” (`inny_produkt` w porownaj_zegarki.py). 19.12.2026 tissotwatches.com/pl-pl/T1374101104100-T852047701.html (pasek za 260 zł) dał PRX 40 Quartz cenę 260 zł i ocenę SUPER. Wpis usunięty z Historii i `ceny.db` 19.12, a link oznaczony w `ceny.db` jako nieaktualny.

**Czas:** przebieg trwa ok. 30-40 minut. Numery ze stron apart.pl (2343) i wkruk.pl (3285) są już odczytane, więc dawny szacunek 2-3 godzin nie obowiązuje. Najwięcej stron wariantów ma zegarek.net, a timetrend.pl ma `Crawl-delay: 10`. Wspólna kolejka Shopify może wydłużyć przebieg o kilka minut.

**Waluty:** ceny w obcej walucie są przeliczane po średnim kursie NBP (tabela A, `kursy.json`, raz dziennie; gdy NBP nie odpowiada, kurs przybliżony z `KURSY_ZAPAS`). Do USD, CHF i GBP doliczany jest VAT 23% z dopiskiem o możliwym cle. Opis przeliczenia trafia do Uwag w Historii.

**Blokady:** kod 401, 403 lub 429 zapisuje sklep w `odmowy.json` na 2 dni. 18.12: dolinski.pl, zodiacwatches.com. Od 19.12 dolinski.pl ma ochronę Cloudflare („Just a moment…”, 403 już na robots.txt), więc skrypt traktuje cały sklep jako zabroniony; nie obchodzić.

**Shopify:** sklepy brew-watches.com, balticus-watches.com, timex.eu, doxawatches.com i henryarcher.com działają na Shopify za Cloudflare. 19.12 o 21:56 wszystkie pięć dostało 429 w tej samej sekundzie, na początku etapu 2, gdy każdy był pytany co 3 s równolegle. Od tego czasu przerwy są wspólne dla wszystkich wątków (`OSTATNIO`, `ZAMEK_PRZERW` w porownaj_zegarki.py). Host, który odpowie nagłówkiem `powered-by: Shopify` albo `x-shopid`, trafia do `NA_SHOPIFY`. Wszystkie takie sklepy mają jedną kolejkę, czyli łącznie najwyżej jedno zapytanie co 3 s. Wpisy 429 z 19.12 wygasają 21.12 około 22:00; ceny tych sklepów z 19.12 rano zostały.

## Sklepy

Sprawdzane (28):

| Sklep | Uwagi |
|---|---|
| zegarek.net | 1. miejsce Opineo 2026, Ceneo 4,9/5. 18.12 wieczorem 92 ze 101 sprawdzonych ofert miało wyższą cenę niż przed i po (np. Orient Star M42 8100 zamiast 6196 zł): jednodniowe zdjęcie promocji albo błąd odczytu; w Historii zostawione; w „Najniżej w historii” daje większość „równych minimów” ze Spadkiem (powrót do zwykłej ceny, nie obniżka) |
| happytime.com.pl | od 22.12.2026; HAPPY TIME, Kraków (NIP 6782851866); opinii w sieci brak. Ceny z list kategorii (patrz niżej) |
| zegarki.pl | od 19.12.2026; mapa strony z numerami (266 wariantów z listy); niezależnych opinii nie znaleziono |
| zegarownia.pl | Ceneo 4,6/5; bez mapy strony, wyszukiwarka zabroniona, ceny z list |
| zegarki.zgora.pl | Ceneo 4,9/5 |
| zegarmistrzlodz.com.pl | Tempus, Łódź |
| dolinski.pl | Wrocław; od 19.12 Cloudflare blokuje automaty (sprawdzać ręcznie) |
| zegarkicentrum.pl | Gdańsk |
| zegaris.pl | Rzeszów; linki z list, ceny ze stron produktów |
| timetrend.pl | Grupa ZIBI, TrustMate 4,8/5; Crawl-delay 10 |
| wkruk.pl | numer ze strony; mieszane opinie o zakupach online |
| zegarmistrz.com | Kraków; JSON-LD brutto, na stronie netto |
| apart.pl | sieć jubilerska; numer ze strony (sku w JSON-LD) |
| zatokazegarkow.pl | autoryzowany dealer Sinn; adresy bez numerów, dlatego warianty Sinna mają końcówkę adresu w Inne numery |
| swatch.com, tissotwatches.com, hamiltonwatch.com | sklepy producentów, wersje `/pl-pl/`, ceny w zł |
| alpinawatches.com, balticus-watches.com | sklepy producentów, ceny w zł |
| nomos-glashuette.com (en-pl), timex.eu, laco.de, junghans.de, henryarcher.com | sklepy producentów, ceny w EUR (Henry Archer czasem DKK) |
| doxawatches.com, brew-watches.com | sklepy producentów, USD + VAT |
| longines.com | od 19.12.2026; mapa `/pl/sitemap/products.xml`, filtr `/pl/p/`, cena w zł w JSON-LD |
| christopherward.com | od 19.12.2026; strony zegarków są w mapie obrazków `sitemap_1-image.xml`, ceny w EUR. Sku z końcówką paska (np. C63-39ADA4-S00K0-RK) to strony tego samego wariantu (C63-39ADA4-S00K0) |

Nie sprawdzane (Sprawdzać = nie, powód w Uwagach) to sklepy producentów: Casio, Citizen, Seiko, Orient, Orient Star, Victorinox, Bulova, Błonie, Baltic, Certina, Mido, Stowa, Squale, Maurice Lacroix, Frederique Constant, Sinn, Formex, Zodiac, Oris, Grand Seiko, Tudor i Raymond Weil (ceny w CHF). Powody ponownie sprawdzone 19.12.2026:
- brak ceny w kodzie strony: Seiko, Certina, Maurice Lacroix, Frederique Constant, Oris, Grand Seiko;
- cena tylko w tekście strony: citizen.pl, Baltic, Stowa;
- brak mapy strony albo mapa bez produktów: Bulova, Błonie, Victorinox;
- odmowa dostępu: Casio (403), Sinn i Formex (robots.txt);
- błędy połączenia: Orient (HTTPS), Orient Star (adres nie istnieje), Squale (serwer zrywa połączenie);
- brak polskiej wersji: Mido.

Odrzuceni kandydaci (19.12.2026, wiersze w Sklepy):
- fabrykazegarkow.pl: brak mapy, wyszukiwarka zabroniona;
- yes.pl: Cloudflare;
- e-zegarki.pl: od razu kod 429;
- strojny.pl i zegarkinareke.pl: błędny certyfikat;
- zegarkionline.pl: brak mapy i wyszukiwarki;
- jubitom.com: przekierowuje do apart.pl;
- zegarkiclub.pl: przekierowuje na inną stronę;
- mastersintime.com: sklep zagraniczny bez mapy.

Poza listą: swiss.com.pl (dużo złych opinii o zakupach online). Na Allegro, Amazonie i Kauflandzie trzeba sprawdzać sprzedawcę.

## Jak powstały Warianty

Ze starej Bazy (sklepy) według reguł na numer i nazwę dla każdej rodziny (skrypt jednorazowy, niedołączony), plus warianty z map stron producentów:
- Hamilton: ceny w zł z hamiltonwatch.com/pl-pl;
- Henry Archer, Brew, Nomos: w kolumnie Model jest końcówka adresu strony, bo adresy nie mają numerów;
- Sinn: numery z Zatoki;
- Raymond Weil: sku;
- ręcznie: BM8180, Longines Spirit L3.810, Tudor M79950, Grand Seiko SBGX261, MoonSwatch SO33M100.

Ten sam numer zapisany inaczej (Junghans 027/3700.02 i 27/3700.02, Laco LA-861688.2 i 861688.2) jest jednym wierszem z Inne numery.

**Poprawki z 19.12.2026** (kopia sprzed zmian: scratchpad `diag\historia_przed_poprawkami_1912.xlsx`):
- Numery: GA-B2100 -3AER → GA-B2100-3AER; NY004009EE → NY0040-09EE; GMW-B5000EH-1 → GMW-B5000EH-1ER.
- Maurice Lacroix: obcięte AI6008-SS001-130 i AI6008-SS001-430- były duplikatami wierszy …-130-1 i …-430-1. Usunięte, a dawny zapis trafił do Inne numery tych wierszy, bo zegarkicentrum ma go w adresie.
- Usunięte warianty spoza rodziny: Timex TW2Y05900 i TW2Y06000 (Q 1982 Ana-Digi 33 mm w rodzinie Q Reissue 38) oraz Oris Lady 36 mm (2 warianty w rodzinie 40 mm).
- Usunięty duplikat RA-AP0003S, bo jest wiersz RA-AP0003S30B; jego oferta w `ceny.db` przeniesiona na RA-AP0003S30B.
- Dopisane 27 wariantów Christopher Ward: C63 Sealander Automatic (5), C60 Trident Pro 300 (9), The Twelve (13).
- Do przejrzenia, ale zostawione: wariant regionalny Orient Kamasu „RA-AA0820R19BVDCLXSB” (taki numer jest w adresie zegarek.net); cena regularna GA-2100CC-3AER 1500 zł (Coca-Cola, zegaris.pl), choć inne sklepy chcą 799-990 zł.

**Modele bez wariantów (17):**
- Mido (8 modeli);
- Hamilton Intra-Matic Auto i Jazzmaster Performer (nie ma ich w polskim sklepie Hamiltona);
- Baltic Aquascaphe, Stowa Flieger Klassik, Formex Essence, Zodiac Super Sea Wolf, Victorinox FieldForce GMT, Swatch Scuba Fifty Fathoms, Brew Metric Manual Wind.

MoonSwatch i Scuba Fifty Fathoms Swatch sprzedaje tylko w salonach (swatch.com ma online tylko paski). Grand Seiko i Tudor mają warianty, ale żaden sprawdzany sklep nie podaje ceny online (wkruk.pl je sprzedaje: możliwe, że znajdzie po numerze ze strony).

## Opinia (`opinie.py`)

Stałe reguły: klasa marki, cena względem mediany podobnych (`MIN_DO_WZORCA` = 5), obniżka względem ceny regularnej z arkusza Zegarki, minusy. SUPER to wąskie sito na wyjątkowe okazje. Cena poniżej 40% najtańszej w innych sklepach (albo ceny regularnej) dostaje „podejrzanie tanio - sprawdź” i najwyżej RACZEJ TAK (`PODEJRZANIE_TANIO`). Reguła o szkle mineralnym usunięta 19.12 (dane o szkle były tylko w dawnej Bazie). Mechanizm pochodzi z kolumny Mechanizm użytkownika (`mechanizm_z_opisu`). 18.12 poprawiona literówka „Tisso ” (Tissot był „mało znaną marką”) i dopisane marki z listy (Hamilton, Mido, Nomos, Sinn, Tudor, Grand Seiko i inne).

## Przyjęte zasady, których warto się trzymać

- Nie obchodzić blokad, CAPTCHA ani robots.txt. Przy odmowie skrypt prosi o ręczne sprawdzenie.
- Nie skracać przerw między zapytaniami (3 s, więcej, gdy robots.txt każe). Skrypt służy do użytku prywatnego, raz lub dwa razy dziennie.
- Nie scrapować Ceneo.
- Nie pokazywać niedostępnej oferty jako najtańszej.

## Co wiadomo o stronach sklepów

- zegarek.net: JSON-LD w `@graph`, meta `product:price:amount`; brak towaru: „obecnie wybrany produkt nie jest dostępny”. Mapa ok. 140 tys. adresów (250 MB, 2 min).
- zegarownia.pl: cena także dla wyprzedanych; `OutOfStock` lub „chwilowo niedostępny”.
- dolinski.pl: `@type` jako pełny adres, `offers` lista.
- zegaris.pl, zegarki.zgora.pl: cena w meta, dostępność w mikrodanych.
- zegarkicentrum.pl: cena bywa tylko w `priceSpecification`.
- zegarmistrz.com: kilka bloków JSON-LD o tym samym `@id` (`scal_po_id`).
- zatokazegarkow.pl: cena w mikrodanych; mapa produktów pod `/console/integration/execute/name/GoogleSitemap/...`.
- Mapy stron są zapamiętywane w `mapy_sklepow/` na 30 dni; nazwa pliku zależy od kolumny Mapa strony.

## Znane ograniczenia

- Skrypt nie widzi kodów rabatowych ani cen po negocjacji (np. dolinski.pl XMAS, zegaris.pl „Zapytaj o rabaty”).
- Ceny w obcej walucie to przybliżenie (kurs NBP, bez kosztów dostawy i cła).
- Model nowy w sklepie może być niewidoczny do 30 dni (mapa w `mapy_sklepow/`).
- zegarownia.pl i zegaris.pl: lista pokazuje tylko część zegarków; brakujący link można dopisać w Historii (Model i Link).
- Adres Sinna `sinn-u50-s-bs` jest liczony jako U50 S (wariant BS nie ma numeru na stronie).

## Następne kroki

1. Po przebiegu 22.12 (blokady wygasają 21.12 ok. 22:00, czyli po przebiegu z 21.12 o 12:00) sprawdzić, czy wspólna kolejka Shopify wystarcza (czy brew, balticus, timex.eu, doxa i henryarcher znów nie dostają 429).
2. Po przebiegu 22.12 sprawdzić Alpinę w `logi/` i `ceny.db`. Jeśli znowu nie ma numerów albo jest 429, może pomóc dopisanie w Inne numery końcówek adresów (np. `pilot-automatic-1`), tak jak przy Sinnie. Do tego trzeba wiedzieć, który wariant jest na której stronie.
3. Uzupełnić warianty 17 modeli bez numerów, jeśli użytkownik zechce (np. ręcznie w arkuszu Warianty).
4. Gdy użytkownik wybierze 2-3 modele, porównać ich ceny i dostępność.
