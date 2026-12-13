@echo off
cd /d "%~dp0"
echo === Envio de NFS-e: configurar a senha de app do e-mail remetente (config.json) ===
echo Uma janela vai pedir a senha. Ela fica so no Gerenciador de Credenciais do Windows.
where py >nul 2>nul && (py enviar_nf.py --configurar & pause & exit /b)
python enviar_nf.py --configurar
pause
