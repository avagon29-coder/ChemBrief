@echo off
setlocal

echo ============================================
echo   ChemBrief - a iniciar...
echo ============================================
echo.

cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo [ERRO] Python nao foi encontrado no PATH.
    echo Instala o Python em https://www.python.org/downloads/
    echo IMPORTANTE: no instalador, marca a opcao "Add Python to PATH".
    pause
    exit /b 1
)

if not exist "venv\" (
    echo A criar ambiente virtual...
    python -m venv venv
)

call venv\Scripts\activate.bat

echo A instalar dependencias...
pip install -r requirements.txt --quiet

echo.
echo ============================================
echo   A abrir o ChemBrief em http://127.0.0.1:5000
echo   ^(deixa esta janela aberta enquanto usas^)
echo ============================================
echo.

start "" http://127.0.0.1:5000

cd app
python main.py

pause
