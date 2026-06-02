@echo off
set "EXE=%~dp0MBA Consult - Active Cases BOT.exe"
set "SCRIPT=%~dp0Codigos\abrir_interface.ps1"

if exist "%EXE%" (
    start "" "%EXE%"
    exit /b 0
)

if not exist "%SCRIPT%" (
    echo Arquivo de inicializacao nao encontrado:
    echo %SCRIPT%
    pause
    exit /b 1
)

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%"
if errorlevel 1 (
    echo.
    pause
    exit /b 1
)

exit /b 0
