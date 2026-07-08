@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
set "SCRIPT_NAME=convert_bibliopuce_to_bcdi.py"
set "SCRIPT_PATH=%SCRIPT_DIR%%SCRIPT_NAME%"
set "VENV_DIR=%SCRIPT_DIR%.venv"
set "VENV_PYTHON=%VENV_DIR%\Scripts\python.exe"

if not exist "%SCRIPT_PATH%" (
    echo Script Python introuvable : %SCRIPT_PATH%
    pause
    exit /b 1
)

where py >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    set "PYTHON_CMD=py"
    set "PYTHON_ARGS=-3"
) else (
    where python >nul 2>nul
    if %ERRORLEVEL% EQU 0 (
        set "PYTHON_CMD=python"
        set "PYTHON_ARGS="
    ) else (
        echo Python non detecte. Installation en cours...
        winget install --id Python.Python.3.11 -e --source winget
        if %ERRORLEVEL% NEQ 0 (
            echo Echec de l'installation de Python. Installez Python manuellement puis relancez ce script.
            pause
            exit /b 1
        )
        where py >nul 2>nul
        if %ERRORLEVEL% EQU 0 (
            set "PYTHON_CMD=py"
            set "PYTHON_ARGS=-3"
        ) else (
            where python >nul 2>nul
            if %ERRORLEVEL% EQU 0 (
                set "PYTHON_CMD=python"
                set "PYTHON_ARGS="
            ) else (
                echo Python toujours introuvable apres installation.
                pause
                exit /b 1
            )
        )
    )
)

if not exist "%VENV_PYTHON%" (
    echo Creation de l'environnement virtuel dans %VENV_DIR%...
    %PYTHON_CMD% %PYTHON_ARGS% -m venv "%VENV_DIR%"
    if %ERRORLEVEL% NEQ 0 (
        echo Echec de la creation de l'environnement virtuel.
        pause
        exit /b 1
    )
    echo Installation des dependances dans l'environnement virtuel...
    "%VENV_PYTHON%" -m pip install --upgrade pip
)

"%VENV_PYTHON%" -m pip install pandas openpyxl
if %ERRORLEVEL% NEQ 0 (
    echo Echec de l'installation des dependances.
    pause
    exit /b 1
)

"%VENV_PYTHON%" "%SCRIPT_PATH%"

if %ERRORLEVEL% NEQ 0 (
    echo Une erreur s'est produite lors de l'execution du script.
)

pause
endlocal
