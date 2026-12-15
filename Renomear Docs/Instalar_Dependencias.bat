@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"
title Instalador de dependencias - Renomear Docs
echo ============================================================
echo   Instalador de dependencias - Renomear Docs
echo ============================================================
echo.

:: 1) Python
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

:: 2) Bibliotecas Python
echo [1/3] Instalando bibliotecas Python (pode demorar alguns minutos)...
%PY% -m pip install --upgrade pip
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo [ERRO] Falha ao instalar as bibliotecas. Veja a mensagem acima.
    echo Confira a internet e tente de novo.
    pause
    exit /b 1
)
echo.
echo Bibliotecas instaladas.
echo.


:: 2b) Poppler - OBRIGATORIO neste programa (converte PDF em imagem)
echo [2/3] Verificando o Poppler...
set "POP="
if exist "%~dp0poppler\Library\bin\pdftoppm.exe" set "POP=1"
where pdftoppm >nul 2>&1 && set "POP=1"
if exist "C:\poppler\Library\bin\pdftoppm.exe" set "POP=1"
for /d %%D in ("C:\poppler*") do if exist "%%D\Library\bin\pdftoppm.exe" set "POP=1"
for /d %%D in ("C:\Program Files\poppler*") do if exist "%%D\Library\bin\pdftoppm.exe" set "POP=1"
if not defined POP (
    echo Poppler NAO encontrado. Sem ele o programa nao le PDFs digitalizados.
    choice /c SN /m "Baixar e instalar o Poppler em C:\ agora (precisa de internet)"
    if not errorlevel 2 (
        powershell -NoProfile -Command "try { $u='https://github.com/oschwartz10612/poppler-windows/releases/download/v24.08.0-0/Release-24.08.0-0.zip'; $z=Join-Path $env:TEMP 'poppler.zip'; Invoke-WebRequest -Uri $u -OutFile $z -ErrorAction Stop; Expand-Archive -Path $z -DestinationPath 'C:\' -Force; 'Poppler instalado em C:\poppler-24.08.0' } catch { 'FALHA: ' + $_.Exception.Message }"
        for /d %%D in ("C:\poppler*") do if exist "%%D\Library\bin\pdftoppm.exe" set "POP=1"
    )
)
if not defined POP (
    echo.
    echo [ATENCAO] Instale o Poppler manualmente:
    echo   baixe em https://github.com/oschwartz10612/poppler-windows/releases
    echo   extraia em C:\  ^(fica C:\poppler-XX\Library\bin^) ou informe a pasta bin na tela do programa.
    echo.
) else (
    echo Poppler OK.
)
echo.

:: 3) Tesseract (OCR) - programa externo
echo [2/3] Verificando o Tesseract OCR...
set "TESS="
for %%P in ("C:\Program Files\Tesseract-OCR\tesseract.exe" "C:\Program Files (x86)\Tesseract-OCR\tesseract.exe" "%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe" "%USERPROFILE%\Tesseract-OCR\tesseract.exe") do (
    if exist %%P set "TESS=%%~P"
)
if not defined TESS ( where tesseract >nul 2>&1 && for /f "delims=" %%T in ('where tesseract') do set "TESS=%%T" )

set "QUER="
if defined TESS (
    echo Tesseract encontrado: !TESS!
    choice /c NS /m "Instalar o Tesseract do pacote mesmo assim (normalmente nao precisa)"
    if errorlevel 2 set "QUER=1"
) else (
    echo Tesseract NAO encontrado. Ele e necessario para ler paginas digitalizadas.
    choice /c SN /m "Instalar o Tesseract OCR que acompanha o pacote agora"
    if not errorlevel 2 set "QUER=1"
)
if defined QUER (
    echo Instalando o Tesseract que acompanha este pacote...
    set "TSETUP="
    for %%F in ("%~dp0ferramentas\tesseract-ocr-w64-setup*.exe") do set "TSETUP=%%~fF"
    if defined TSETUP (
        "!TSETUP!" /S /D=%LOCALAPPDATA%\Programs\Tesseract-OCR
        if exist "%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe" set "TESS=%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"
        if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" set "TESS=C:\Program Files\Tesseract-OCR\tesseract.exe"
        if not defined TESS (
            echo A instalacao silenciosa nao concluiu. Abrindo o instalador normal - siga as telas ate o fim.
            start /wait "" "!TSETUP!"
            for %%P in ("C:\Program Files\Tesseract-OCR\tesseract.exe" "C:\Program Files (x86)\Tesseract-OCR\tesseract.exe" "%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe" "%USERPROFILE%\Tesseract-OCR\tesseract.exe") do (
                if exist %%P set "TESS=%%~P"
            )
        )
    ) else (
        echo Instalador do Tesseract nao encontrado na pasta "ferramentas".
        where winget >nul 2>&1
        if not errorlevel 1 (
            choice /c SN /m "Instalar o Tesseract agora pelo winget (precisa de internet)"
            if not errorlevel 2 (
                winget install -e --id UB-Mannheim.TesseractOCR --accept-package-agreements --accept-source-agreements
                if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" set "TESS=C:\Program Files\Tesseract-OCR\tesseract.exe"
            )
        )
    )
)
if not defined TESS (
    echo.
    echo [ATENCAO] Instale o Tesseract manualmente:
    echo   https://github.com/UB-Mannheim/tesseract/wiki
    echo   Na instalacao, em "Additional language data", marque PORTUGUESE.
    echo Depois rode este instalador de novo para conferir o idioma.
    echo.
    goto :fim
)
echo Tesseract: !TESS!

:: 4) Idioma portugues
echo.
echo [3/3] Verificando o idioma portugues do Tesseract...
"!TESS!" --list-langs 2>nul | findstr /x "por" >nul
if errorlevel 1 (
    for %%D in ("!TESS!") do set "TDIR=%%~dpD"
    if exist "%~dp0ferramentas\por.traineddata" (
        echo Copiando o idioma portugues que acompanha o pacote...
        copy /y "%~dp0ferramentas\por.traineddata" "!TDIR!tessdata\por.traineddata" >nul
    )
)
"!TESS!" --list-langs 2>nul | findstr /x "por" >nul
if errorlevel 1 (
    echo Idioma "por" ainda nao encontrado. Tentando baixar...
    powershell -NoProfile -Command "try { Invoke-WebRequest -Uri 'https://github.com/tesseract-ocr/tessdata_fast/raw/main/por.traineddata' -OutFile ('!TDIR!tessdata\por.traineddata') -ErrorAction Stop; 'Idioma portugues instalado.' } catch { 'FALHA: ' + $_.Exception.Message }"
    "!TESS!" --list-langs 2>nul | findstr /x "por" >nul
    if errorlevel 1 (
        echo.
        echo [ATENCAO] Nao consegui instalar o idioma portugues automaticamente.
        echo Execute este instalador COMO ADMINISTRADOR (botao direito ^> Executar como administrador^)
        echo ou baixe "por.traineddata" em https://github.com/tesseract-ocr/tessdata_fast
        echo e copie para: !TDIR!tessdata
    )
) else (
    echo Idioma portugues OK.
)

:fim
echo.
choice /c SN /m "Criar atalho 'Renomear Docs' na Area de Trabalho"
if not errorlevel 2 (
    powershell -NoProfile -Command "$w=New-Object -ComObject WScript.Shell; $l=$w.CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Renomear Docs.lnk'); $l.TargetPath='%~dp0Abrir Renomear Docs.bat'; $l.WorkingDirectory='%~dp0'; $l.IconLocation='%~dp0icones\renomear_docs.ico,0'; $l.WindowStyle=7; $l.Save()"
    echo Atalho criado na Area de Trabalho.
)
echo.
echo ============================================================
echo   Pronto. Para abrir o programa use: Abrir Renomear Docs.bat
echo ============================================================
pause
