@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
TITLE Gestionale Corsi AUO - En.A.P. Puglia
color 0A

:: Si posiziona nella cartella in cui si trova questo file batch
cd /d "%~dp0"

echo ========================================================
echo   Avvio in corso: Gestionale Formazione AUO...
echo ========================================================

if not exist "app.py" (
    echo.
    echo [ERRORE] File "app.py" non trovato nella cartella corrente:
    echo          %CD%
    echo.
    pause
    exit /b 1
)

:: Ambiente virtuale LOCALE al PC (fuori da Nextcloud/OneDrive per evitare conflitti tra PC diversi)
if "%LOCALAPPDATA%"=="" (
    set "VENV_DIR=%CD%\.venv_local"
) else (
    set "VENV_DIR=%LOCALAPPDATA%\gestione_corsi_auo\.venv"
)
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"

:: Rileva uv (se presente in PATH o nella cartella standard di installazione)
set "UV_CMD="
where uv >nul 2>&1
if not errorlevel 1 (
    set "UV_CMD=uv"
) else if exist "%USERPROFILE%\.local\bin\uv.exe" (
    set "UV_CMD=%USERPROFILE%\.local\bin\uv.exe"
)

:: Verifica se l'ambiente virtuale locale esiste ed e' funzionante
if exist "%VENV_PY%" (
    "%VENV_PY%" -c "import sys" >nul 2>&1
    if errorlevel 1 (
        echo [INFO] Ambiente virtuale locale non valido per questo PC. Ricreazione in corso...
        rmdir /s /q "%VENV_DIR%" >nul 2>&1
    )
)

:: Creazione ambiente virtuale locale se mancante
if not exist "%VENV_PY%" (
    echo [INFO] Configurazione ambiente Python locale in:
    echo        %VENV_DIR%
    if not exist "%VENV_DIR%" mkdir "%VENV_DIR%\.." >nul 2>&1

    if defined UV_CMD (
        echo [INFO] Uso di uv per creare l'ambiente e installare le dipendenze...
        "%UV_CMD%" venv "%VENV_DIR%" --python 3.12 --clear
        if errorlevel 1 (
            echo [ATTENZIONE] Tentativo con Python di sistema tramite uv...
            "%UV_CMD%" venv "%VENV_DIR%" --clear
        )
        if errorlevel 1 (
            echo [ERRORE] Impossibile creare l'ambiente virtuale con uv.
            pause
            exit /b 1
        )
        if exist "requirements.txt" (
            "%UV_CMD%" pip install --python "%VENV_PY%" -r requirements.txt
            if errorlevel 1 (
                echo [ERRORE] Installazione dipendenze da requirements.txt fallita.
                pause
                exit /b 1
            )
        )
    ) else (
        set "SYS_PY="
        set "SYS_PY_ARGS="
        where py >nul 2>&1
        if not errorlevel 1 (
            py -3 -c "import sys" >nul 2>&1
            if not errorlevel 1 (
                set "SYS_PY=py"
                set "SYS_PY_ARGS=-3"
            )
        )
        if not defined SYS_PY (
            for /f "delims=" %%P in ('where python 2^>nul') do (
                echo "%%P" | findstr /I "WindowsApps" >nul
                if errorlevel 1 (
                    "%%P" -c "import sys" >nul 2>&1
                    if not errorlevel 1 if not defined SYS_PY set "SYS_PY=%%P"
                )
            )
        )
        if not defined SYS_PY (
            echo.
            echo [ERRORE] Nessun interprete Python 3 valido trovato su questo PC.
            echo          Installa Python 3.12 ^(o uv^) e riprova:
            echo          - winget install Python.Python.3.12
            echo          - oppure winget install astral-sh.uv
            echo.
            pause
            exit /b 1
        )

        echo Creo l'ambiente virtuale locale con %SYS_PY% %SYS_PY_ARGS%...
        "%SYS_PY%" %SYS_PY_ARGS% -m venv "%VENV_DIR%"
        if errorlevel 1 (
            echo [ERRORE] Impossibile creare l'ambiente virtuale locale.
            pause
            exit /b 1
        )
        "%VENV_PY%" -m pip install --upgrade pip
        if exist "requirements.txt" (
            "%VENV_PY%" -m pip install -r requirements.txt
            if errorlevel 1 (
                echo [ERRORE] Installazione dipendenze da requirements.txt fallita.
                pause
                exit /b 1
            )
        )
    )
)

:: Controllo rapido dipendenze in %VENV_PY%
"%VENV_PY%" -c "import streamlit, pydantic, pandas, openpyxl, pulp, fpdf, xlrd" >nul 2>&1
if errorlevel 1 (
    echo [INFO] Aggiornamento dipendenze mancanti...
    if defined UV_CMD (
        "%UV_CMD%" pip install --python "%VENV_PY%" -r requirements.txt
    ) else (
        "%VENV_PY%" -m pip install -r requirements.txt
    )
    if errorlevel 1 (
        echo [ERRORE] Installazione dipendenze fallita. Controlla la connessione Internet.
        pause
        exit /b 1
    )
)

if "%GESTIONE_CORSI_PORT%"=="" set "GESTIONE_CORSI_PORT=8501"

:: Rileva indirizzo IP locale per accesso da altri PC sulla stessa rete
set "LAN_IP="
for /f "tokens=2 delims=:" %%A in ('ipconfig ^| findstr /R /C:"IPv4"') do (
    if not defined LAN_IP (
        for /f "tokens=* delims= " %%B in ("%%A") do set "LAN_IP=%%B"
    )
)

echo.
echo [OK] Ambiente pronto!
echo      - Accesso da questo PC:     http://localhost:%GESTIONE_CORSI_PORT%
if defined LAN_IP (
    echo      - Accesso da altri PC LAN:  http://%LAN_IP%:%GESTIONE_CORSI_PORT%
)
echo      ^(Per chiudere l'applicazione, chiudi questa finestra o premi CTRL+C^)
echo.

:: Previene il prompt interattivo Email al primo avvio di Streamlit su nuovi PC
if not exist "%USERPROFILE%\.streamlit" mkdir "%USERPROFILE%\.streamlit" >nul 2>&1
if not exist "%USERPROFILE%\.streamlit\credentials.toml" (
    (
        echo [general]
        echo email = ""
    ) > "%USERPROFILE%\.streamlit\credentials.toml"
)

:: Apre il browser su localhost e avvia Streamlit in ascolto su tutte le interfacce di rete
start "" "http://localhost:%GESTIONE_CORSI_PORT%"
"%VENV_PY%" -m streamlit run app.py --server.address 0.0.0.0 --server.port %GESTIONE_CORSI_PORT% --server.headless true
if errorlevel 1 (
    echo.
    echo [ERRORE] Streamlit si e' chiuso con un errore. Verifica i messaggi sopra.
)

echo.
pause
endlocal
