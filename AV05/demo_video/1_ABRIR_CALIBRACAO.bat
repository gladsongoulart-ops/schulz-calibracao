@echo off
REM Abre o Schulz Calibracao (mesmo programa do .exe) pelo Python instalado
cd /d "%~dp0"
start "" pyw -3 07_gerador_certificado.py
