@echo off
cd /d "%~dp0"
chcp 65001 >nul
where node >nul 2>nul
if errorlevel 1 (
 echo Instale Node.js 22 ou superior.
 pause
 exit /b 1
)
node wordex.js
pause
