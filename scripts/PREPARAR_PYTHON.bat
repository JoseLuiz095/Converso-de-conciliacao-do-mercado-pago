@echo off
setlocal
cd /d "%~dp0.."

call :validar_ambiente
if not errorlevel 1 exit /b 0

call :criar_ambiente
if not errorlevel 1 exit /b 0

echo.
echo Nenhum Python 3.11 ou mais recente com Tkinter foi localizado.
where py.exe >nul 2>&1
if errorlevel 1 goto :instalacao_manual
choice /c SN /n /m "Instalar o Python 3.12 agora pelo gerenciador do Python? [S/N] "
if not "%errorlevel%"=="1" goto :instalacao_manual
py install 3.12
if errorlevel 1 goto :instalacao_manual
call :criar_ambiente
if not errorlevel 1 exit /b 0

:instalacao_manual
echo Instale o Python 3.12 em https://www.python.org/downloads/windows/
echo Marque a opcao de adicionar Python ao PATH e execute este BAT novamente.
exit /b 1

:criar_ambiente
where py.exe >nul 2>&1
if not errorlevel 1 (
    for %%V in (3.12 3.13 3.14 3.11) do (
        call :tentar_versao %%V
        if not errorlevel 1 exit /b 0
    )
)
where python.exe >nul 2>&1
if errorlevel 1 exit /b 1
python -c "import tkinter, venv, sys; assert sys.version_info >= (3, 11)" >nul 2>&1
if errorlevel 1 exit /b 1
python -m venv ".venv"
if errorlevel 1 exit /b 1
goto :validar_ambiente

:tentar_versao
py -%1 -c "import tkinter, venv" >nul 2>&1
if errorlevel 1 exit /b 1
py -%1 -m venv ".venv"
if errorlevel 1 exit /b 1
goto :validar_ambiente

:validar_ambiente
if not exist ".venv\Scripts\python.exe" exit /b 1
".venv\Scripts\python.exe" -c "import tkinter, pip, sys; assert sys.version_info >= (3, 11)" >nul 2>&1
exit /b %errorlevel%
