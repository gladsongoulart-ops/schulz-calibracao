@echo off
REM Apaga o banco e os certificados para comecar a gravacao do zero
cd /d "%~dp0"
if exist schulz_calibracao.db del /q schulz_calibracao.db
if exist certificados rmdir /s /q certificados
echo Pasta limpa. Pode gravar.
pause
