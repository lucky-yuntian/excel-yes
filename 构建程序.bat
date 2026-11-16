@echo off
chcp 65001 >nul
dotnet publish "%~dp0Excel定时保存桌面\Excel定时保存桌面.csproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o "%~dp0发布"
if errorlevel 1 exit /b %errorlevel%
echo.
echo 构建完成：%~dp0发布\Excel定时保存.exe
pause
