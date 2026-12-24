@echo off
setlocal EnableExtensions

title M365 ODT Helper (Launcher)

:: Verifica privilegios de Administrador
net session >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo [ERRO] Execute este arquivo como Administrador ^(clique direito ^> Executar como administrador^).
    pause
    exit /b 1
)

set "SCRIPT_DIR=%~dp0"
set "PS_SCRIPT=%SCRIPT_DIR%m365-odt-helper.ps1"

if not exist "%PS_SCRIPT%" (
    echo [ERRO] Script principal nao encontrado em:
    echo        "%PS_SCRIPT%"
    echo Certifique-se de manter m365-odt-helper.bat e m365-odt-helper.ps1 na mesma pasta.
    pause
    exit /b 1
)

where powershell.exe >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo [ERRO] powershell.exe nao encontrado no PATH.
    pause
    exit /b 1
)

:: Executa o script PowerShell repassando todos os argumentos recebidos
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%PS_SCRIPT%" %*
set "EXIT_CODE=%ERRORLEVEL%"

exit /b %EXIT_CODE%
