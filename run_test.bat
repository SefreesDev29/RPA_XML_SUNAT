@echo off
title RPA SUNAT - DEV
cd /d "%~dp0"

set APP_ENV=DEV

echo =======================================================
echo  EJECUTANDO AUTOMATIZACION EN ENTORNO: %APP_ENV%
echo =======================================================

call .venv\Scripts\python.exe Main_Single.py

set "EXIT_CODE=%ERRORLEVEL%"

if %EXIT_CODE% NEQ 0 (
    echo.
    echo [ERROR] El proceso finalizo con codigo de error: %EXIT_CODE%
    pause
    exit /b %ERRORLEVEL%
)

echo.
echo Proceso finalizado en DEV.
pause