@echo off
REM ===============================================
REM  TicketStatusAbgleich – Build-Skript
REM  Erstellt eine portable EXE mit PyInstaller
REM ===============================================

setlocal

REM Projektverzeichnis bestimmen
set "PROJ_DIR=%~dp0"
cd /d "%PROJ_DIR%"

echo.
echo 🏗️  Erstelle TicketAbgleich.exe ...
echo ===============================================

REM Alte Build-Ordner aufräumen
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist __pycache__ rmdir /s /q __pycache__

REM Virtuelle Umgebung aktivieren (falls vorhanden)
if exist ".venv\Scripts\activate.bat" (
    call .venv\Scripts\activate.bat
    echo (Virtuelle Umgebung aktiviert)
)

REM PyInstaller aufrufen
pyinstaller --clean -F -w ^
  --name TicketAbgleich ^
  --add-data "templates;templates" ^
  --add-data "Data;Data" ^
  --add-data "config.json;." ^
  --collect-all pyodbc ^
  --collect-all sqlalchemy ^
  --collect-all openpyxl ^
  --collect-all pandas ^
  AbgleichVorschau.py

REM Erfolg prüfen
if exist "dist\TicketAbgleich.exe" (
    echo.
    echo ✅ Build erfolgreich!
    echo.
    echo 📂 Die fertige EXE befindet sich unter:
    echo     %PROJ_DIR%dist\TicketAbgleich.exe
) else (
    echo.
    echo ❌ Build FEHLGESCHLAGEN! Siehe obige Meldungen.
)

REM Virtuelle Umgebung deaktivieren
if defined VIRTUAL_ENV (
    deactivate
)

echo.
pause
endlocal
