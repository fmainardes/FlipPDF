@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title Gerar FlipPDF.exe

rem IMPORTANTE PARA ALTERACOES FUTURAS:
rem - Novos arquivos usados pelo programa devem ser adicionados aos --add-data abaixo.
rem - Novos pacotes com imports dinamicos podem exigir --collect-all ou --hidden-import.
rem - Bibliotecas necessarias em tempo de execucao devem permanecer em requirements.txt.

set "SOURCE_FILE=%~dp0pdf-tools.py"
set "ICON_FILE=%~dp0flipPDF.ico"
set "ICONS_DIR=%~dp0icons"
set "OUTPUT_FILE=%~dp0dist\FlipPDF.exe"
set "BUILD_DIR=%TEMP%\FlipPDF-build-%RANDOM%-%RANDOM%"

if not exist "%SOURCE_FILE%" goto missing_source
if not exist "%ICON_FILE%" goto missing_icon
if not exist "%ICONS_DIR%" goto missing_icons
if not exist "%~dp0requirements.txt" goto missing_requirements
if not exist "%~dp0requirements-ocr.txt" goto missing_requirements

if exist "%LocalAppData%\Programs\Python\Python312\python.exe" (
    set "PYTHON_EXE=%LocalAppData%\Programs\Python\Python312\python.exe"
    goto python_found
)

where py >nul 2>&1
if not errorlevel 1 (
    for /f "usebackq delims=" %%P in (`py -c "import sys; print(sys.executable)" 2^>nul`) do set "PYTHON_EXE=%%P"
    if defined PYTHON_EXE goto python_found
)

where python >nul 2>&1
if not errorlevel 1 (
    for /f "usebackq delims=" %%P in (`python -c "import sys; print(sys.executable)" 2^>nul`) do set "PYTHON_EXE=%%P"
    if defined PYTHON_EXE goto python_found
)

echo Nao foi encontrado um interpretador Python.
pause
exit /b 1

:python_found
echo Python selecionado:
echo %PYTHON_EXE%
echo.

"%PYTHON_EXE%" -m pip install --dry-run --no-index -r requirements.txt -r requirements-ocr.txt >nul 2>&1
if not errorlevel 1 goto check_pyinstaller

echo Faltam dependencias para compilar o executavel com suporte a OCR.
choice /C SN /N /M "Deseja instalar agora? [S/N]: "
if errorlevel 2 exit /b 1
"%PYTHON_EXE%" -m pip install -r requirements.txt -r requirements-ocr.txt
if errorlevel 1 goto dependency_error

:check_pyinstaller
"%PYTHON_EXE%" -m PyInstaller --version >nul 2>&1
if not errorlevel 1 goto build

echo O PyInstaller nao esta instalado neste Python.
choice /C SN /N /M "Deseja instalar o PyInstaller agora? [S/N]: "
if errorlevel 2 exit /b 1
"%PYTHON_EXE%" -m pip install PyInstaller
if errorlevel 1 goto pyinstaller_error

:build
echo.
echo Gerando FlipPDF.exe...
echo O processo pode demorar alguns minutos.
echo.

"%PYTHON_EXE%" -m PyInstaller --noconfirm --clean --onefile --windowed --name FlipPDF --icon "flipPDF.ico" --add-data "icons;icons" --add-data "flipPDF.ico;." --collect-all ocrmypdf --distpath "dist" --workpath "%BUILD_DIR%" --specpath "." "pdf-tools.py"

if errorlevel 1 goto build_error
if not exist "%OUTPUT_FILE%" goto build_error
if exist "%BUILD_DIR%" rmdir /s /q "%BUILD_DIR%"

echo.
echo Executavel gerado com sucesso:
echo %OUTPUT_FILE%
echo.
echo As configuracoes e a sessao ficam na pasta FlipPDF de dados locais do usuario.
pause
exit /b 0

:missing_source
echo Nao foi encontrado: %SOURCE_FILE%
goto fatal

:missing_icon
echo Nao foi encontrado: %ICON_FILE%
goto fatal

:missing_icons
echo Nao foi encontrada a pasta: %ICONS_DIR%
goto fatal

:missing_requirements
echo Nao foi encontrado requirements.txt ou requirements-ocr.txt.
goto fatal

:dependency_error
echo.
echo Nao foi possivel instalar as dependencias da compilacao.
goto fatal

:pyinstaller_error
echo.
echo Nao foi possivel instalar o PyInstaller.
goto fatal

:build_error
echo.
echo A geracao do executavel nao foi concluida.
if exist "%BUILD_DIR%" rmdir /s /q "%BUILD_DIR%"

:fatal
pause
exit /b 1
