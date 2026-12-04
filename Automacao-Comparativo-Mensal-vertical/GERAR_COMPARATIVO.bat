@echo off
cd /d "%~dp0"
set /p BASE=Nome da base: 
set /p LOTE=Numero do lote: 
python gerar_comparativo.py --base "%BASE%" --lote %LOTE%
pause
