@echo off
setlocal
cd /d "%~dp0"
if not exist "server-csharp\bin\publish\Wordex.Server.exe" (
    echo Execute primeiro Publicar-CSharp.bat.
    pause
    exit /b 1
)
"server-csharp\bin\publish\Wordex.Server.exe" --root "%~dp0.." %*
if errorlevel 1 pause
