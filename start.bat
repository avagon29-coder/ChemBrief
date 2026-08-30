@echo off
REM =============================================================
REM  ChemBrief - arranque local (Windows)
REM  Duplo clique para: criar venv (se necessario), instalar
REM  dependencias, iniciar o Flask e abrir o browser.
REM =============================================================

setlocal

set VENV_DIR=%~dp0.venv
set PYTHON_EXE=%VENV_DIR%\Scripts\python.exe

echo.
echo === ChemBrief ===
echo.

REM --- 1) Criar ambiente virtual se ainda nao existir -----------
if not exist "%PYTHON_EXE%" (
    echo [1/4] A criar ambiente virtual...
    python -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo ERRO: nao foi possivel criar o ambiente virtual. Verifica se o Python esta instalado e no PATH.
        pause
        exit /b 1
    )
) else (
    echo [1/4] Ambiente virtual ja existe, a ignorar criacao.
)

REM --- 2) Instalar dependencias -----------------------------------
echo [2/4] A instalar dependencias...
"%PYTHON_EXE%" -m pip install --upgrade pip >nul
"%PYTHON_EXE%" -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 (
    echo ERRO: falha ao instalar dependencias.
    pause
    exit /b 1
)

REM --- 3) Abrir o browser (com um pequeno atraso para o servidor arrancar) ----
echo [3/4] A abrir o browser em http://localhost:5000 ...
start "" cmd /c "timeout /t 2 >nul && start http://localhost:5000"

REM --- 4) Iniciar a aplicacao Flask -------------------------------
echo [4/4] A iniciar o ChemBrief...
echo.
set FLASK_APP=app.main
"%PYTHON_EXE%" -m flask --app app.main run --host=0.0.0.0 --port=5000

pause
