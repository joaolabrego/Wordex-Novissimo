@echo off
setlocal
cd /d "%~dp0"
where dotnet >nul 2>&1
if errorlevel 1 (
    echo Instale o SDK .NET 10, ou use o Visual Studio 2026.
    pause
    exit /b 1
)
dotnet publish "Wordex.LicenseManager.csproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=None -p:DebugSymbols=false -o "bin\publish"
if errorlevel 1 (
    echo Falha de compilacao ou publicacao.
    pause
    exit /b 1
)
echo.
echo Executavel em bin\publish\Wordex.LicenseManager.exe
pause
