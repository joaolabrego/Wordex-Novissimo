@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -File "%~dp0Testar-CSharp.ps1" %*
if errorlevel 1 echo Teste nao concluido com sucesso.
pause
