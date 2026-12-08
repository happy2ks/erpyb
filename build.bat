@echo off
cd /d "%~dp0"
dotnet build -c Release
if errorlevel 1 (
    echo Build failed.
) else (
    echo Build succeeded. Output: bin\Release\erptj26.exe
)
pause
