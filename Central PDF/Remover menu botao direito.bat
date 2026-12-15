@echo off
:: Tira o item "Abrir no Central PDF" (e o antigo "Abrir no Editor PDF") do menu do botao direito, e os atalhos do menu "Enviar para".
reg delete "HKCU\Software\Classes\SystemFileAssociations\.pdf\shell\CentralPDF" /f >nul 2>&1
reg delete "HKCU\Software\Classes\SystemFileAssociations\.pdf\shell\EditorPDF" /f >nul 2>&1
del "%APPDATA%\Microsoft\Windows\SendTo\Central PDF.lnk" >nul 2>&1
del "%APPDATA%\Microsoft\Windows\SendTo\Editor PDF.lnk" >nul 2>&1
echo Pronto: os itens do botao direito e os atalhos do menu "Enviar para" foram removidos.
pause
