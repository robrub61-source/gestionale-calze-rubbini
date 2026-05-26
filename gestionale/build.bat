@echo off
REM ================================================================
REM  Gestionale Calze Terapeutiche - Ortopedia Rubbini
REM  Script di compilazione in file .EXE (Windows)
REM ================================================================
echo.
echo === Installazione dipendenze ===
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if errorlevel 1 goto :err

echo.
echo === Compilazione con PyInstaller ===
pyinstaller --onefile ^
    --name "GestionaleCalze" ^
    --icon static\logo.png ^
    --add-data "templates;templates" ^
    --add-data "static;static" ^
    --noconfirm ^
    app.py
if errorlevel 1 goto :err

echo.
echo ================================================================
echo  COMPILAZIONE COMPLETATA
echo  Eseguibile creato in:  dist\GestionaleCalze.exe
echo ================================================================
echo.
echo Puoi copiare GestionaleCalze.exe dove vuoi.
echo Al primo avvio crea automaticamente la cartella "data"
echo accanto all'EXE per il database SQLite (database.db).
echo.
pause
exit /b 0

:err
echo.
echo *** ERRORE durante la compilazione ***
pause
exit /b 1
