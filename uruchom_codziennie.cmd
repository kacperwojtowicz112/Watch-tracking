@echo off
rem Uruchamiane codziennie o 12:00 przez Harmonogram zadan Windows (zadanie "Porownywarka cen zegarkow").
rem Okno mozna zamknac albo przerwac Ctrl+C - skrypt zapisuje to, co juz sprawdzil.
cd /d "%~dp0"
title Porownywarka cen zegarkow
"C:\Users\kacpe\anaconda3\python.exe" porownaj_zegarki.py
if errorlevel 1 (
    echo.
    echo Skrypt nie dokonczyl pracy - przeczytaj komunikat powyzej.
    echo Okno zamknie sie samo za godzine.
    timeout /t 3600
) else (
    echo.
    echo Gotowe. Okno zamknie sie samo za 5 minut.
    timeout /t 300
)
