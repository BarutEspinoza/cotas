@echo off
setlocal EnableExtensions DisableDelayedExpansion
pushd "%~dp0" || exit /b 1

set "COTAS_PYTHON=.venv\Scripts\python.exe"
set "COTAS_CHECK=import sys, tkinter, fitz, docx, cv2, numpy; from PIL import Image, ImageTk; assert sys.prefix != sys.base_prefix and sys.version_info >= (3, 10)"

if not exist "cotas.py" goto missing_files
if not exist "requirements.txt" goto missing_files

if exist ".venv\pyvenv.cfg" if exist "%COTAS_PYTHON%" (
    "%COTAS_PYTHON%" -I -c "%COTAS_CHECK%" >nul 2>&1
    if not errorlevel 1 goto launch
    "%COTAS_PYTHON%" -I -c "import sys, tkinter; assert sys.prefix != sys.base_prefix and sys.version_info >= (3, 10)" >nul 2>&1
    if not errorlevel 1 goto install
)

echo Preparando el entorno .venv...
py -3 -I -c "import sys, tkinter; assert sys.version_info >= (3, 10)" >nul 2>&1
if not errorlevel 1 (
    py -3 -I -m venv ".venv"
    if errorlevel 1 goto setup_error
    goto install
)
python -I -c "import sys, tkinter; assert sys.version_info >= (3, 10)" >nul 2>&1
if errorlevel 1 goto python_missing
python -I -m venv ".venv"
if errorlevel 1 goto setup_error

:install
echo Instalando los modulos de Cotas...
"%COTAS_PYTHON%" -I -m pip --require-virtualenv install -r "requirements.txt"
if errorlevel 1 goto setup_error
"%COTAS_PYTHON%" -I -c "%COTAS_CHECK%"
if errorlevel 1 goto setup_error

:launch
where tesseract >nul 2>&1
if errorlevel 1 if not exist "%ProgramFiles%\Tesseract-OCR\tesseract.exe" if not exist "%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe" (
    echo Instalando Tesseract OCR, necesario para leer las cotas del plano...
    winget install --id UB-Mannheim.TesseractOCR -e --silent --accept-package-agreements --accept-source-agreements
    if errorlevel 1 echo No se pudo instalar Tesseract automaticamente. Instalalo desde https://github.com/UB-Mannheim/tesseract/wiki y vuelve a abrir este BAT.
)
"%COTAS_PYTHON%" -E "cotas.py"
if errorlevel 1 goto launch_error
popd
exit /b 0

:python_missing
echo Instala Python 3.10 o posterior con Tcl/Tk y el lanzador py, o agrega Python al PATH.
goto failed

:missing_files
echo Extrae el ZIP completo. cotas.py y requirements.txt deben estar junto a este BAT.
goto failed

:setup_error
echo No se pudo preparar .venv. Revisa el mensaje anterior y vuelve a abrir este BAT.
goto failed

:launch_error
echo La aplicacion de Cotas se cerro con un error. Revisa el mensaje anterior.

:failed
popd
pause
exit /b 1
