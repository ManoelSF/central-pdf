@echo off
cd /d "%~dp0"

if not exist "Organizador_Outlook.py" (
    echo.
    echo ERRO: Arquivo "Organizador_Outlook.py" nao encontrado nesta pasta.
    echo Pasta atual: %~dp0
    echo.
    pause
    exit /b
)

:: Abre SEM janela de console, uma unica vez
where pyw >nul 2>&1
if not errorlevel 1 (
    start "" pyw -3 -W ignore "Organizador_Outlook.py"
    exit /b
)
where pythonw >nul 2>&1
if not errorlevel 1 (
    start "" pythonw -W ignore "Organizador_Outlook.py"
    exit /b
)

:: Ultimo recurso: python normal (mostra os erros)
python "Organizador_Outlook.py"
if errorlevel 1 (
    echo.
    echo ERRO ao abrir o programa. Rode primeiro o Instalar_Dependencias.bat
    echo.
    pause
)