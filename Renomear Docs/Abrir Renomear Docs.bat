@echo off
cd /d "%~dp0"

if not exist "Renomear_Docs.py" (
    echo.
    echo ERRO: Arquivo "Renomear_Docs.py" nao encontrado nesta pasta.
    echo Pasta atual: %~dp0
    echo.
    pause
    exit /b
)

:: Abre SEM janela de console, uma unica vez
where pyw >nul 2>&1
if not errorlevel 1 (
    start "" pyw -3 -W ignore "Renomear_Docs.py"
    exit /b
)
where pythonw >nul 2>&1
if not errorlevel 1 (
    start "" pythonw -W ignore "Renomear_Docs.py"
    exit /b
)

:: Ultimo recurso: python normal (mostra os erros)
python "Renomear_Docs.py"
if errorlevel 1 (
    echo.
    echo ERRO ao abrir o programa. Rode primeiro o Instalar_Dependencias.bat
    echo.
    pause
)
