@echo off
REM Mostra o conteudo do banco SQLite (certificados, JOIN e medicoes)
cd /d "%~dp0"
chcp 65001 >nul
py -3 -X utf8 consultar_banco.py
echo.
pause
