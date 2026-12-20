@echo off
rem Otwiera w przegladarce aplikacje z filtrami zegarkow (aplikacja\app.py). Zamkniecie tego okna wylacza aplikacje.
cd /d "%~dp0"
title Zegarki - aplikacja
if not exist ".venv\Scripts\streamlit.exe" (
    echo Tworze srodowisko .venv i instaluje biblioteki - tylko za pierwszym razem, ok. 2-3 minut.
    "C:\Users\kacpe\anaconda3\python.exe" -m venv .venv || goto blad
    ".venv\Scripts\python.exe" -m pip install --quiet --upgrade pip
    ".venv\Scripts\python.exe" -m pip install --quiet -r aplikacja\requirements.txt || goto blad
)
".venv\Scripts\streamlit.exe" run aplikacja\app.py --browser.gatherUsageStats false
goto :eof

:blad
echo.
echo Nie udalo sie przygotowac srodowiska - przeczytaj komunikat powyzej.
pause
