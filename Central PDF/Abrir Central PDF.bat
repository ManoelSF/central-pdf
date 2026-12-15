@echo off
cd /d "%~dp0"

if not exist "Editor_centralizado_de_PDF.py" (
    echo.
    echo ERRO: Arquivo "Editor_centralizado_de_PDF.py" nao encontrado nesta pasta.
    echo Pasta atual: %~dp0
    echo.
    pause
    exit /b
)

:: Abre SEM janela de console, uma unica vez
where pyw >nul 2>&1
if not errorlevel 1 (
    start "" pyw -3 -W ignore "Editor_centralizado_de_PDF.py" %*
    exit /b
)
where pythonw >nul 2>&1
if not errorlevel 1 (
    start "" pythonw -W ignore "Editor_centralizado_de_PDF.py" %*
    exit /b
)

:: Ultimo recurso: python normal (mostra os erros)
python "Editor_centralizado_de_PDF.py" %*
if errorlevel 1 (
    echo.
    echo ERRO ao abrir o programa. Rode primeiro o Instalar_Dependencias.bat
    echo.
    pause
)
