@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title Agente VISEC

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY goto :sin_python

if not exist ".env" (
    echo [ERROR] No existe el archivo .env - copia .env.example como .env y completalo.
    pause
    exit /b 1
)

if not exist "venv\Scripts\python.exe" (
    echo Primera ejecucion: preparando el entorno...
    %PY% -m venv venv || goto :error
)
if not exist "venv\instalado.txt" (
    "venv\Scripts\python.exe" -m pip install --upgrade pip
    "venv\Scripts\python.exe" -m pip install -r requirements.txt || goto :error
    "venv\Scripts\python.exe" -m playwright install chromium || goto :error
    echo ok> "venv\instalado.txt"
)

set PYTHONUTF8=1
"venv\Scripts\python.exe" agente_visec.py %*
echo.
pause
exit /b 0

:sin_python
echo [ERROR] No se encontro Python. Instalalo desde https://www.python.org/downloads/
echo Marca la casilla "Add python.exe to PATH" al instalar.
pause
exit /b 1

:error
echo [ERROR] Fallo la instalacion. Borra la carpeta venv y volve a intentar.
pause
exit /b 1
