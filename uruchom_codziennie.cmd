@echo off
rem Uruchamiane codziennie o 12:00 przez Harmonogram zadan Windows (zadanie "Porownywarka cen zegarkow").
rem Okno mozna zamknac albo przerwac Ctrl+C - skrypt zapisuje to, co juz sprawdzil.
rem Slad kazdego uruchomienia: logi\przebiegi.txt (linie "Harmonogram" dopisuje ten plik, reszte skrypt).
rem Po udanym przebiegu historia_cen.xlsx idzie na GitHuba (commit + push), a aplikacja online sama sie odswieza.
rem Zadanie startuje o 12:00, 16:00 i 20:00 (zapas, gdy np. tryb gry Avasta wylaczy je na czas gry).
rem Po udanym przebiegu data trafia do logi\ostatni_udany.txt i kolejne starty tego dnia od razu sie koncza.
cd /d "%~dp0"
title Porownywarka cen zegarkow
if not exist logi mkdir logi
set DZIS=
if exist logi\ostatni_udany.txt set /p DZIS=<logi\ostatni_udany.txt
if "%DZIS%"=="%date%" (
    >> logi\przebiegi.txt echo %date% %time:~0,5% Harmonogram: dzis byl juz udany przebieg, pomijam
    call :dopchnij
    goto :eof
)
>> logi\przebiegi.txt echo %date% %time:~0,5% Harmonogram: start
"C:\Users\kacpe\anaconda3\python.exe" porownaj_zegarki.py
set KOD=%errorlevel%
>> logi\przebiegi.txt echo %date% %time:~0,5% Harmonogram: koniec, kod %KOD%
if "%KOD%"=="0" > logi\ostatni_udany.txt echo %date%
if "%KOD%"=="0" call :wyslij
if not "%KOD%"=="0" (
    echo.
    echo Skrypt nie dokonczyl pracy - przeczytaj komunikat powyzej albo plik w folderze logi.
    echo Okno zamknie sie samo za godzine.
    timeout /t 3600
) else (
    echo.
    echo Gotowe. Okno zamknie sie samo za 5 minut.
    timeout /t 300
)
goto :eof


:wyslij
rem Bez pytania o haslo: gdy logowanie wygaslo, push konczy sie bledem zamiast czekac na okno logowania.
set GIT_TERMINAL_PROMPT=0
set GCM_INTERACTIVE=never
where git >nul 2>nul || (>> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: nie ma programu git& goto :eof)
git diff --quiet -- historia_cen.xlsx
if not errorlevel 1 (
    >> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: historia_cen.xlsx bez zmian, nic do wyslania
    goto :eof
)
echo.
echo Wysylam historia_cen.xlsx na GitHuba...
rem tylko ten plik, nawet gdy inne zmiany czekaja w Kontroli zrodla
git commit -q -m "Ceny z %date%" -- historia_cen.xlsx
if errorlevel 1 (
    >> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: commit nie powiodl sie
    goto :eof
)
git push -q origin main
if not errorlevel 1 goto wyslane
rem push odrzucony, np. gdy na GitHubie jest nowszy commit: dociagnij go i sprobuj jeszcze raz
git pull -q --rebase --autostash origin main
if errorlevel 1 (
    git rebase --abort >nul 2>nul
    >> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: push i pull nie powiodly sie - commit czeka lokalnie, wyslij recznie
    goto :eof
)
git push -q origin main
if errorlevel 1 (
    >> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: push nie powiodl sie - commit czeka lokalnie, wyslij recznie
    goto :eof
)
:wyslane
>> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: wyslano historia_cen.xlsx
echo Wyslano.
goto :eof


:dopchnij
rem Przy pominietym przebiegu: commit z cenami, ktory wczesniej nie doszedl na GitHuba, idzie teraz.
set GIT_TERMINAL_PROMPT=0
set GCM_INTERACTIVE=never
where git >nul 2>nul || goto :eof
set CZEKA=0
for /f %%n in ('git rev-list --count origin/main..HEAD 2^>nul') do set CZEKA=%%n
if "%CZEKA%"=="0" goto :eof
git push -q origin main
if errorlevel 1 (
    >> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: zalegly commit nadal nie wyslany
) else (
    >> logi\przebiegi.txt echo %date% %time:~0,5% GitHub: wyslano zalegly commit
)
goto :eof
