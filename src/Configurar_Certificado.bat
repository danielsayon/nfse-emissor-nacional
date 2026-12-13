@echo off
cd /d "%~dp0"
echo Configurando o Edge para usar o certificado da empresa automaticamente no Emissor Nacional...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Configurar_Certificado.ps1" %*
echo.
pause
