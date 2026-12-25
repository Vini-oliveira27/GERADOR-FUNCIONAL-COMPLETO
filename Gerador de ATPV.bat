@echo off
title Gerador de ATPV e Protocolos
cd /d "%~dp0"

where pythonw >nul 2>&1
if %errorlevel%==0 (
  start "" pythonw "%~dp0interface.py"
  exit /b 0
)

where python >nul 2>&1
if %errorlevel%==0 (
  start "" python "%~dp0interface.py"
  exit /b 0
)

echo Nao foi possivel encontrar o Python neste computador.
echo Instale o Python 3 e marque a opcao "Add python.exe to PATH".
pause
exit /b 1
