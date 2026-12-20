@echo off
rem Uruchamiane codziennie o 12:00 przez Harmonogram zadan Windows (zadanie "Porownywarka cen zegarkow").
rem Okno mozna zamknac albo przerwac Ctrl+C - skrypt zapisuje to, co juz sprawdzil.
rem Slad kazdego uruchomienia: logi\przebiegi.txt (te dwie linie dopisuje ten plik, reszte skrypt).
cd /d "%~dp0"
title Porownywarka cen zegarkow
if not exist logi mkdir logi
echo %date% %time:~0,5% Harmonogram: start>> logi\przebiegi.txt
"C:\Users\kacpe\anaconda3\python.exe" porownaj_zegarki.py
set KOD=%errorlevel%
echo %date% %time:~0,5% Harmonogram: koniec, kod %KOD%>> logi\przebiegi.txt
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
