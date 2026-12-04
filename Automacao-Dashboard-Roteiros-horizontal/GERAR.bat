@echo off
cd /d "%~dp0"
python gerar_relatorios.py %*
pause
