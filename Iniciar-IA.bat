@echo off
setlocal
cd /d "%~dp0"
title WORDEX - Servidor PDF e IA
where node.exe >nul 2>nul
if errorlevel 1 (
    echo Node.js nao encontrado no PATH.
    pause
    exit /b 1
)
if not exist "%~dp0js\wordex.js" (
    echo js\wordex.js nao encontrado.
    pause
    exit /b 1
)
node.exe "%~dp0js\wordex.js"
exit /b %errorlevel%
