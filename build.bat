@echo off
rem .NET SDK가 필요해요: https://dotnet.microsoft.com/download
dotnet build "%~dp0WorkTool.csproj" -c Release
if errorlevel 1 exit /b 1
echo.
echo 완료: %~dp0bin\Release\WorkTool.exe
