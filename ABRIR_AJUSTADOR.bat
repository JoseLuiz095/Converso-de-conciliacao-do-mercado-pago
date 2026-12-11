Attempting to perform the InitializeDefaultDrives operation on the 'FileSystem' provider failed.
@echo off
setlocal
cd /d "%~dp0"
if exist "%LOCALAPPDATA%\Programs\AjustadorExcel\runtime\python.exe" (
    "%LOCALAPPDATA%\Programs\AjustadorExcel\runtime\python.exe" main.py
    if errorlevel 1 goto :falha
    exit /b 0
)
call "scripts\PREPARAR_PYTHON.bat"
if errorlevel 1 goto :falha

".venv\Scripts\python.exe" -c "import openpyxl; assert openpyxl.__version__ == '3.1.5'" >nul 2>&1
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt
    if errorlevel 1 goto :falha_dependencias
)
".venv\Scripts\python.exe" main.py
if errorlevel 1 goto :falha
exit /b 0

:falha_dependencias
echo Nao foi possivel instalar a dependencia openpyxl. Confira a mensagem do pip acima.
goto :pausar

:falha
echo Nao foi possivel abrir o Ajustador Excel.
:pausar
pause
exit /b 1

