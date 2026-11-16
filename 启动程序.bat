@echo off
chcp 65001 >nul
set "APP=%~dp0发布\Excel定时保存.exe"
if not exist "%APP%" (
  echo 程序尚未构建，请先运行“构建程序.bat”。
  pause
  exit /b 1
)
start "" "%APP%"
