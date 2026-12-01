@echo off
setlocal
set "PATH=%SystemRoot%\System32;%SystemRoot%;%SystemRoot%\System32\Wbem;%PATH%"
if exist "%SystemRoot%\System32\chcp.com" (
    "%SystemRoot%\System32\chcp.com" 65001 >nul 2>&1
)

title Cambridge CECP - Sistema Direzionale e Analisi Economica (IT000)
color 1F

echo ===============================================================================
echo     CAMBRIDGE CECP - SISTEMA DIREZIONALE E CONTROLLO DI GESTIONE (IT000)
echo ===============================================================================
echo.
echo  Avvio dell'applicazione desktop in corso...
echo.

cd /d "%~dp0"

REM Verifica Python
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERRORE] Python non e' stato trovato nel sistema o nel PATH.
    echo Per favore installa Python 3.10 o superiore.
    echo.
    pause
    exit /b 1
)

REM Avvia direttamente la finestra dell'applicazione
start "" python gui_cecp_app.py

exit /b 0
