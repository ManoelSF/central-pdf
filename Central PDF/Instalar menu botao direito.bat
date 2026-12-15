@echo off
:: Acrescenta "Abrir no Central PDF" ao menu do botao direito dos arquivos .pdf (so para o SEU usuario do Windows).
:: Tambem tira o item antigo "Abrir no Editor PDF" (o Editor foi unificado ao Central PDF).
:: Para tirar depois: rode "Remover menu botao direito.bat".
cd /d "%~dp0"
if not exist "Abrir Central PDF.bat" (
    echo ERRO: "Abrir Central PDF.bat" nao esta nesta pasta.
    pause
    exit /b 1
)
reg delete "HKCU\Software\Classes\SystemFileAssociations\.pdf\shell\EditorPDF" /f >nul 2>&1
del "%APPDATA%\Microsoft\Windows\SendTo\Editor PDF.lnk" >nul 2>&1
set "CHAVE=HKCU\Software\Classes\SystemFileAssociations\.pdf\shell\CentralPDF"
reg add "%CHAVE%" /ve /d "Abrir no Central PDF" /f >nul
reg add "%CHAVE%" /v Icon /d "%~dp0icones\central_pdf.ico" /f >nul 2>&1
reg add "%CHAVE%\command" /ve /d "\"%~dp0Abrir Central PDF.bat\" \"%%1\"" /f >nul
if errorlevel 1 (
    echo Nao consegui gravar. Tente de novo ou use o menu "Enviar para" (criado pelo instalador).
    pause
    exit /b 1
)
echo Pronto! Clique com o botao direito em um PDF: aparece "Abrir no Central PDF".
echo (No Windows 11 ele fica em "Mostrar mais opcoes" ou use Shift + botao direito.)
pause
