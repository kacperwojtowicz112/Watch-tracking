# ⌚ Watch-tracking: porównywarka cen zegarków

Skrypt w Pythonie, który codziennie sprawdza ceny wybranych zegarków w polskich sklepach i u producentów. Pokazuje, gdzie zegarek jest dziś najtańszy, czy oferta jest dostępna i czy cena jest dobra na tle historii.

Wyniki trafiają do jednego pliku Excela. Jest w nim lista modeli z najniższą ceną, warianty każdego modelu, ceny w każdym sklepie i pełna historia zmian.

## Co robi

- **Sprawdza ceny w 28 sklepach.** Są wśród nich polskie sklepy z zegarkami (np. zegarek.net, zegarki.pl, zegarownia.pl, apart.pl, timetrend.pl, happytime.com.pl) i sklepy producentów (np. Tissot, Hamilton, Longines, Nomos, Junghans, Christopher Ward).
- **Zna warianty modeli.** Model z listy, np. „Tissot PRX 40 Powermatic 80”, to rodzina wielu numerów katalogowych (kolory tarcz, paski, bransolety). Skrypt sprawdza każdy wariant i pokazuje najtańszy z tych, które dziś są dostępne.
- **Nie pokazuje wyprzedanych ofert jako najtańszych.** Dostępność czyta ze strony produktu.
- **Zapisuje historię cen.** Jeden wiersz to okres, w którym cena się nie zmieniała. Dzięki temu widać najniższą cenę w historii i średnią.
- **Ocenia, czy zegarek jest wart swojej ceny.** Bierze pod uwagę klasę marki, ceny podobnych zegarków i obniżkę względem ceny regularnej. Oceny: SUPER, TAK, RACZEJ TAK, RACZEJ NIE. Podejrzanie niska cena dostaje ostrzeżenie.
- **Przelicza waluty.** Ceny w EUR, USD, GBP, CHF i DKK przelicza po średnim kursie NBP. Do cen spoza UE dolicza VAT.

## Wymagania

- Python 3.9 lub nowszy
- biblioteki: `requests`, `beautifulsoup4`, `openpyxl`, `lxml`

```
pip install -r requirements.txt
```

## Użycie

```
python porownaj_zegarki.py                 # pełny przebieg: najpierw śledzone modele, potem wszystkie warianty
python porownaj_zegarki.py --minuty 60     # strony produktów sprawdzane najwyżej przez 60 minut
python porownaj_zegarki.py H70455140       # tylko wybrane: numer, nazwa wariantu lub modelu, producent
python porownaj_zegarki.py --zapisz        # przepisuje zapamiętane ceny do Excela, bez internetu
```

Pełny przebieg trwa ok. 30-40 minut. `Ctrl+C` przerywa go i zapisuje to, co już zebrano.

**Otwarty Excel nie przeszkadza.** Gdy `historia_cen.xlsx` jest otwarty, skrypt sprawdza ceny normalnie, a przed zapisem czeka do godziny, aż zamkniesz plik. Jeśli się nie doczeka, ceny i tak są w `ceny.db`: wystarczy zamknąć plik i uruchomić `python porownaj_zegarki.py --zapisz`.

### Log przebiegów

Każde uruchomienie zostawia ślad w folderze `logi/`:

- `przebiegi.txt` to jedna linia na uruchomienie: start i koniec, polecenie, wynik (OK, przerwany, błąd), czy Excel został zapisany i liczba ostrzeżeń;
- `RRRR-MM-DD_GGMMSS.txt` to pełny tekst z okna danego uruchomienia, razem z ewentualnym błędem. Zostaje 30 ostatnich.

### Automatyczne uruchamianie (Windows)

`uruchom_codziennie.cmd` służy do startu z Harmonogramu zadań Windows. Uruchamia skrypt w swoim folderze i dopisuje start oraz kod wyjścia do `logi/przebiegi.txt`. Po udanym przebiegu wysyła `historia_cen.xlsx` na GitHuba, a wynik wysyłki też trafia do logu. Zadanie startuje przy zalogowaniu i przy odblokowaniu komputera (2 minuty później, tylko z dostępem do sieci). Pełny przebieg idzie raz dziennie: gdy w `logi/przebiegi.txt` jest już dzisiejszy „pełny przebieg | OK”, kolejny start tego dnia od razu się kończy. Po błędzie zostawia okno otwarte, żeby było widać, co się stało. Ścieżkę do Pythona trzeba dopasować do swojego komputera.

## Aplikacja z filtrami (Streamlit)

`aplikacja/app.py` to przeglądarka danych z `historia_cen.xlsx` w przeglądarce internetowej. Plik Excela jest tylko czytany.

**Na komputerze:** na Windows wystarczy dwukliknąć `aplikacja.cmd`. Za pierwszym razem tworzy on środowisko `.venv` z bibliotekami z `aplikacja/requirements.txt` (2-3 minuty), potem otwiera aplikację. Nowe dane po przebiegu skryptu pojawiają się same. Ręcznie:

```
pip install -r aplikacja/requirements.txt
streamlit run aplikacja/app.py
```

**Online (Streamlit Community Cloud, za darmo):**

1. Wejdź na [share.streamlit.io](https://share.streamlit.io) i zaloguj się kontem GitHub.
2. Kliknij **Create app**, a potem **Deploy a public app from GitHub**.
3. Ustaw repozytorium `Watch-tracking`, gałąź `main` i plik `aplikacja/app.py`. Możesz też wybrać własny adres, np. `watch-tracking.streamlit.app`.
4. Kliknij **Deploy**. Biblioteki zainstalują się same z `aplikacja/requirements.txt`.

Aplikacja online pokazuje `historia_cen.xlsx` z GitHuba, więc nowe ceny widać w niej po każdym wysłaniu pliku na GitHuba (push). Odświeża się sama w ciągu kilku minut. Po udanym przebiegu z Harmonogramu `uruchom_codziennie.cmd` sam robi commit i push samego `historia_cen.xlsx`. Do tego Git musi mieć zapisane logowanie do GitHuba (`git config --global credential.helper manager` i jeden ręczny `git push`).

Co można zrobić:

- **Okazje dnia:** na górze strony karty z modelami, które dziś są najmocniej tańsze niż zwykle, z przyciskiem do oferty.
- **Filtrować zegarki:** wyszukiwanie tekstem, marka, styl, rodzaj mechanizmu, opinia skryptu, werdykt, najtańszy sklep, a także zakres ceny dziś i ceny regularnej, średnica, minimalna ocena i cena wobec regularnej (np. „najwyżej -20%”, czyli co najmniej 20% taniej). Można też pokazać tylko dostępne albo tylko śledzone.
- **Zegarki:** tabela z klikalnymi linkami do ofert, sortowaniem i eksportem do CSV. Obok dzisiejszej ceny jest „średnia na co dzień”: średnia z najniższych cen, za które model dało się kupić w kolejnych dniach (ostatnie 30 dni). Lepiej niż cena regularna pokazuje, ile zegarek naprawdę kosztuje i czy dziś jest okazja.
- **Zmiany od wczoraj:** co potaniało, podrożało, pojawiło się w sprzedaży albo zniknęło w ostatnim przebiegu, w porównaniu ze stanem z poprzedniego dnia. Pokazuje osobno najniższe ceny modeli i każdą zmienioną ofertę. Zmiany ceny wynikające tylko z kursu euro, korony czy dolara są domyślnie ukryte. Sklep, którego nie udało się sprawdzić, nie daje fałszywych zmian.
- **Najniżej w historii:** modele i warianty, których dzisiejsza cena jest najniższą, jaką skrypt zanotował. Domyślnie tylko nowe minima i oferty, które naprawdę potaniały. Kolumna „Spadek” mówi, o ile procent ta sama oferta była wcześniej droższa.
- **Szczegóły modelu:** warianty z ceną w każdym sklepie, wykres historii cen według sklepów (kliknięcie sklepu w legendzie go wyróżnia) i lista odczytów.

Wygląd aplikacji (kolory, czcionki) ustawia plik `.streamlit/config.toml`. W tabelach opinia ma te same kolory co w Excelu, a obniżki są zielone, podwyżki czerwone.
- **Wszystkie warianty, Sklepy:** tabele z własnymi filtrami.

## Plik wyników: `historia_cen.xlsx`

| Arkusz | Zawartość |
|---|---|
| **Zegarki** | Jeden wiersz na model. Najniższa cena dziś, wariant, sklep, link, najniższa i średnia cena w historii, ocena. Kolumna **Śledzony** = „tak” oznacza modele sprawdzane w pierwszej kolejności. |
| **Warianty** | Numery katalogowe każdego modelu, z ceną w każdym sklepie. Wiersze można dopisywać i usuwać ręcznie. |
| **Sklepy** | Lista sklepów: czy sprawdzać, adres mapy strony, filtry adresów, uwagi. Tu włącza się i wyłącza sklepy. |
| **Historia** | Wszystkie odczyty cen: od kiedy do kiedy, sklep, cena, dostępność, link. |
| **Opis listy** | Uwagi do listy zegarków. |

Lista modeli pochodzi z pliku `Zegarki męskie do 2000 zł – ceny regularne.xlsx`. Są w nim zegarki do 2000 zł, a do 3000 zł tylko te, w których jakość i opinie przewyższają cenę. Od 24.12.2026 ta lista zastąpiła dawną listę 500–10 000 zł, która została w historii repozytorium.

## Jak to działa

1. **Etap 1, modele śledzone.** Każdy wariant jest sprawdzany w każdym sklepie. Skrypt używa linków zapamiętanych z poprzednich przebiegów, a gdy ich nie ma, szuka strony produktu w mapie strony sklepu.
2. **Etap 2, wszystkie warianty.** Skrypt przegląda mapy stron sklepów i dopasowuje adresy produktów do numerów katalogowych. Sklepy bez aktualnej mapy strony (zegarownia.pl, zegaris.pl, happytime.com.pl) czyta z list kategorii.
3. **Odczyt ceny.** Cenę i dostępność skrypt bierze z danych strukturalnych strony (JSON-LD, mikrodane, meta tagi). Strony z innym produktem pod numerem zegarka, np. z samym paskiem, odrzuca.
4. **Zapis.** Każdy odczyt trafia od razu do `ceny.db` (SQLite), a na koniec do Excela.

## Zasady pobierania

Projekt jest do użytku prywatnego i stara się nie obciążać sklepów:

- respektuje `robots.txt`, w tym `Crawl-delay`;
- robi najwyżej jedno zapytanie na 3 sekundy do jednego sklepu, a sklepy na Shopify mają jedną wspólną kolejkę;
- nie obchodzi blokad, CAPTCHA ani ochrony typu Cloudflare. Sklep, który odmówi dostępu (401, 403, 429), jest pomijany przez 2 dni i trzeba go sprawdzić ręcznie;
- nie pobiera danych z porównywarek cen (np. Ceneo);
- mapy stron zapamiętuje na 30 dni, a listy kategorii na 12 godzin.

## Struktura projektu

| Plik | Rola |
|---|---|
| `porownaj_zegarki.py` | Główny skrypt: start, etap 1, odczyt cen ze stron, mapy stron, `robots.txt`, kursy walut |
| `ceny_bazy.py` | Etap 2, baza `ceny.db`, zapis Excela, dopasowanie numerów |
| `baza_zegarkow.py` | Listy kategorii zegarownia.pl, zegaris.pl i happytime.com.pl, zasady zapisu numerów katalogowych |
| `opinie.py` | Ocena, czy zegarek jest wart dzisiejszej ceny |
| `postep.py` | Paski postępu w konsoli |
| `uruchom_codziennie.cmd` | Start z Harmonogramu zadań Windows |
| `ceny.db` | Zapamiętane linki i odczyty cen |
| `historia_cen.xlsx` | Wyniki |
| `requirements.txt` | Potrzebne biblioteki |
| `aplikacja/` (`app.py`, `requirements.txt`), `aplikacja.cmd`, `.streamlit/config.toml` | Aplikacja z filtrami (Streamlit) i jej wygląd |

Foldery `mapy_sklepow/` i `strony_sklepow/` oraz pliki `kursy.json` i `odmowy.json` to pamięć podręczna, a `logi/` to zapis uruchomień. Skrypt tworzy je sam i nie ma ich w repozytorium.

## Ograniczenia

- Skrypt nie widzi kodów rabatowych ani cen do negocjacji.
- Ceny w obcej walucie są przybliżone: bez kosztów dostawy i ewentualnego cła.
- Nowy produkt w sklepie może być niewidoczny do 30 dni, czyli do odświeżenia zapamiętanej mapy strony.
- Części sklepów producentów (np. Seiko, Citizen, Casio, Oris) nie da się sprawdzać automatycznie: nie podają ceny w kodzie strony, blokują automaty albo nie mają mapy strony. Powody są w arkuszu **Sklepy**.
- Ceny ze skryptu warto przed zakupem sprawdzić na stronie sklepu.
