@echo off
setlocal

REM Gera executavel standalone usando PyInstaller.
REM Requer 'pip install pyinstaller'.

set SCRIPT_DIR=%~dp0
set SCRIPT=%SCRIPT_DIR%script_conciliacao_final.py

if not exist "%SCRIPT%" (
    echo Arquivo principal nao encontrado: %SCRIPT%
    exit /b 1
)

pyinstaller --onefile --name conciliacao_pix ^
    --collect-data openpyxl ^
    "%SCRIPT%"

if errorlevel 1 (
    echo Falha ao gerar o executavel.
    exit /b 1
)

echo.
echo Executavel gerado em: dist\conciliacao_pix.exe
echo.
endlocal
