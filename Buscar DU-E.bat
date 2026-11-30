@echo off
rem Duplo clique: escolhe o Excel, escolhe o certificado e gera a planilha em saida\
cd /d "%~dp0"
".venv\Scripts\python.exe" buscar_due.py %*
echo.
pause
