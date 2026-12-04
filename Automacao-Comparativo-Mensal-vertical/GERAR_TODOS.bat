@echo off
cd /d "%~dp0"
echo Gerando todos os comparativos de lista.csv...
python gerar_comparativo.py
pause
