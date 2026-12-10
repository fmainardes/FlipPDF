@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>&1
if not errorlevel 1 (
    for /f "usebackq delims=" %%P in (`py -c "import sys; print(sys.executable)" 2^>nul`) do set "PYTHON_EXE=%%P"
    if defined PYTHON_EXE goto check_requirements
)

where python >nul 2>&1
if not errorlevel 1 (
    for /f "usebackq delims=" %%P in (`python -c "import sys; print(sys.executable)" 2^>nul`) do set "PYTHON_EXE=%%P"
    if defined PYTHON_EXE goto check_requirements
)

echo Nao foi encontrado um interpretador Python.
echo Instale o Python e execute novamente este arquivo.
pause
exit /b 1

:check_requirements
echo Python selecionado: %PYTHON_EXE%
echo.
"%PYTHON_EXE%" -m pip install --dry-run --no-index -r requirements.txt >nul 2>&1
if not errorlevel 1 goto run_app

echo Uma ou mais dependencias de requirements.txt nao estao instaladas
echo no Python que sera usado para abrir o PDF Tools.
echo.
choice /C SN /N /M "Deseja instalar agora? [S/N]: "
if errorlevel 2 goto run_without_install

echo.
"%PYTHON_EXE%" -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo Nao foi possivel instalar todas as dependencias.
    pause
    exit /b 1
)
goto run_app

:run_without_install
echo.
echo Continuando sem instalar. O programa avisara se uma dependencia essencial impedir a abertura.

:run_app
"%PYTHON_EXE%" pdf-tools.py
if errorlevel 1 pause
endlocal
