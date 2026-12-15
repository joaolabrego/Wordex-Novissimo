@echo off
setlocal
cd /d "%~dp0"
title WORDEX - Servidor de IA
where node.exe >nul 2>nul
if errorlevel 1 (
    echo Node.js nao encontrado no PATH.
    pause
    exit /b 1
)
if not exist "%~dp0wordex.js" (
    echo wordex.js nao encontrado.
    pause
    exit /b 1
)
node.exe "%~dp0wordex.js"
exit /b %errorlevel%
