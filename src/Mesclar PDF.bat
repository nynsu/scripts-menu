@echo off
chcp 65001 > nul

set "TARGET=%~1"
if "%TARGET%"=="" set "TARGET=%CD%"

set "MESCLAR_SEM_PAUSA=1"

:: Tenta executar via Python (se Python + docx2pdf + pypdf estiverem instalados)
python -c "import docx2pdf, pypdf" > nul 2>&1
if %ERRORLEVEL% equ 0 (
    python "%~dp0Mesclar PDF.py" "%TARGET%"
    set "EXIT_CODE=%ERRORLEVEL%"
) else (
    :: Fallback automatico: PowerShell nativo + Word COM + PdfSharp.dll (sem Python)
    echo [Info] Python ou pacotes ^(docx2pdf/pypdf^) nao detectados.
    echo [Info] Executando via modo nativo Windows ^(PowerShell + Word + PdfSharp^)...
    echo.
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Mesclar PDF.ps1" "%TARGET%"
    set "EXIT_CODE=%ERRORLEVEL%"
)

set "MESCLAR_SEM_PAUSA="

if %EXIT_CODE% neq 0 (
    echo.
    pause
    exit /b %EXIT_CODE%
)

echo.
:PERGUNTAR_RENOMEAR
set "RESP_RENOMEAR="
set /p RESP_RENOMEAR="Deseja executar o Renomear agora neste projeto? [S/N] (ENTER = N): "
if "%RESP_RENOMEAR%"=="" exit /b 0
if /i "%RESP_RENOMEAR%"=="S" goto EXECUTAR_RENOMEAR
if /i "%RESP_RENOMEAR%"=="SIM" goto EXECUTAR_RENOMEAR
if /i "%RESP_RENOMEAR%"=="N" exit /b 0
if /i "%RESP_RENOMEAR%"=="NAO" exit /b 0
echo Resposta invalida. Digite S para sim ou N para nao.
goto PERGUNTAR_RENOMEAR

:EXECUTAR_RENOMEAR
echo.
call "%~dp0Renomear.bat" "%TARGET%"
