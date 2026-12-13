@echo off
cd /d "%~dp0"
echo === Instalacao do emissor local de NFS-e da empresa ===
where py >nul 2>nul && (set PY=py) || (set PY=python)
%PY% --version >nul 2>nul || (echo Python nao encontrado. Instale em https://www.python.org/downloads/ marcando "Add python.exe to PATH" e rode este arquivo de novo. & pause & exit /b 1)
%PY% -m pip install --upgrade playwright openpyxl pypdf
if errorlevel 1 (echo Falha ao instalar pacotes. & pause & exit /b 1)
echo Criando atalho na Area de Trabalho...
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Emitir NFS-e.lnk');$s.TargetPath='%~dp0Emitir_NF.bat';$s.WorkingDirectory='%~dp0';$s.WindowStyle=7;$s.Save()"
echo.
echo Pronto. Use o atalho "Emitir NFS-e" na Area de Trabalho.
pause
