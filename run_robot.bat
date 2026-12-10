@echo off
title RPA SUNAT - PROD
cd /d "%~dp0"

set APP_ENV=PROD

echo =======================================================
echo  EJECUTANDO AUTOMATIZACION EN ENTORNO: %APP_ENV%
echo =======================================================

call .venv\Scripts\python.exe Main.py

set "EXIT_CODE=%ERRORLEVEL%"

if %EXIT_CODE% NEQ 0 (
    echo.
    echo [ERROR] El proceso finalizo con codigo de error: %EXIT_CODE%
    echo La ventana se cerrara automaticamente en 10 segundos...
    timeout /t 10 2>nul
    exit /b %EXIT_CODE%
)

echo.
echo Proceso finalizado.