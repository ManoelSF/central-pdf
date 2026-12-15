@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"
title Instalador - Organizador Outlook
echo ============================================================
echo   Instalador - Organizador de e-mails do Outlook
echo ============================================================
echo.

set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY ( where python >nul 2>&1 && set "PY=python" )
if not defined PY (
    echo [ERRO] Python nao encontrado.
    echo Instale o Python 3.10 ou superior em https://www.python.org/downloads/
    echo e MARQUE a opcao "Add python.exe to PATH" na primeira tela.
    echo Depois rode este instalador de novo.
    echo.
    pause
    exit /b 1
)
echo Python encontrado:
%PY% --version
echo.

echo Instalando a biblioteca pywin32 (precisa de internet)...
%PY% -m pip install --upgrade pip
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo [ERRO] Falha ao instalar as bibliotecas. Veja a mensagem acima.
    pause
    exit /b 1
)
echo.
echo Bibliotecas instaladas.
echo.
echo LEMBRETE: este programa precisa do Outlook CLASSICO instalado (o "novo Outlook" nao permite automacao).
echo.

choice /c SN /m "Criar atalho 'Organizador Outlook' na Area de Trabalho"
if not errorlevel 2 (
    powershell -NoProfile -Command "$w=New-Object -ComObject WScript.Shell; $l=$w.CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Organizador Outlook.lnk'); $l.TargetPath='%~dp0Abrir Organizador Outlook.bat'; $l.WorkingDirectory='%~dp0'; $l.IconLocation='%~dp0organizador_outlook.ico,0'; $l.WindowStyle=7; $l.Save()"
    echo Atalho criado na Area de Trabalho.
)
echo.
echo ============================================================
echo   Pronto. Para abrir o programa use: Abrir Organizador Outlook.bat
echo ============================================================
pause