@echo off
setlocal
cd /d "%~dp0"
where dotnet >nul 2>&1
if errorlevel 1 (
    echo O SDK .NET 10 nao foi encontrado. Use o Visual Studio 2026 com o SDK .NET 10.
    pause
    exit /b 1
)
echo Publicando o servidor Wordex C# para Windows x64...
dotnet publish "server-csharp\Wordex.Server.csproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=None -p:DebugSymbols=false -o "server-csharp\bin\publish"
if errorlevel 1 (
    echo Falha na publicacao. Verifique o SDK e os pacotes de runtime da Microsoft.
    pause
    exit /b 1
)
echo.
echo Executavel gerado em server-csharp\bin\publish\Wordex.Server.exe
echo Encerre o servidor Node.js antes de executar Iniciar-IA-CSharp.bat.
pause
