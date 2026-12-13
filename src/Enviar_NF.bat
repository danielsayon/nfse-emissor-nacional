@echo off
cd /d "%~dp0"
where py >nul 2>nul && (py enviar_nf.py & exit /b)
python enviar_nf.py
