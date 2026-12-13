@echo off
cd /d "%~dp0"
echo Modo diagnostico: percorre as telas SEM dados de cliente (tomador nao informado).
echo NAO clique em Emitir. Os arquivos ficam na pasta "diagnostico".
where py >nul 2>nul && (py nf_emissor.py --diagnostico) || (python nf_emissor.py --diagnostico)
pause
