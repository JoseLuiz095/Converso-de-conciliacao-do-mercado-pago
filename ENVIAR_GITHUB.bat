@echo off
setlocal
cd /d "%~dp0"
where git.exe >nul 2>&1
if errorlevel 1 (
    echo Instale Git for Windows em https://git-scm.com/download/win
    echo Feche esta janela e execute o BAT novamente.
    pause
    exit /b 1
)
call "scripts\PREPARAR_PYTHON.bat"
if errorlevel 1 (
    pause
    exit /b 1
)
".venv\Scripts\python.exe" publicar_github.py
set "RESULTADO=%ERRORLEVEL%"
echo.
pause
exit /b %RESULTADO%
