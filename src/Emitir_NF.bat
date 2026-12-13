@echo off
cd /d "%~dp0"
where pyw >nul 2>nul && (start "" pyw nf_emissor.py & exit /b)
where pythonw >nul 2>nul && (start "" pythonw nf_emissor.py & exit /b)
python nf_emissor.py
