@echo off
setlocal
cd /d "%~dp0"
title Compilazione TraceSweep

where python >nul 2>&1
if errorlevel 1 (
    echo Python non trovato. Installa Python 3.10 o successivo e spunta "Add python.exe to PATH".
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo Creo l'ambiente virtuale...
    python -m venv .venv || goto errore
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip >nul
python -m pip install --upgrade -r requirements.txt pyinstaller || goto errore

echo.
echo Eseguo i test...
python -m unittest discover -s tests || goto errore

rem Versione a cartella: l'exe parte subito perche' le librerie sono gia'
rem decompresse nella sottocartella "librerie" accanto all'eseguibile.
pyinstaller --noconfirm --clean --onedir --windowed ^
    --name TraceSweep ^
    --contents-directory librerie ^
    --collect-all tkinterdnd2 ^
    --icon icona.ico ^
    --add-data "icona.ico;." ^
    --add-data "assets/icona.png;assets" ^
    tracesweep.py || goto errore

echo.
echo Creo lo zip da distribuire...
powershell -NoProfile -Command "Compress-Archive -Path 'dist\TraceSweep' -DestinationPath 'dist\TraceSweep-windows.zip' -Force" || goto errore

echo.
echo Programma pronto:  %~dp0dist\TraceSweep\TraceSweep.exe
echo Zip da copiare:    %~dp0dist\TraceSweep-windows.zip
echo Va copiata sempre l'intera cartella TraceSweep, non il solo exe.
pause
exit /b 0

:errore
echo.
echo Compilazione non riuscita: controlla i messaggi qui sopra.
pause
exit /b 1
