@echo off
setlocal
title WebGudang Launcher

set "ROOT_DIR=%~dp0"
set "PS_SCRIPT=%ROOT_DIR%Launcher.ps1"

if not exist "%PS_SCRIPT%" (
  echo [ERROR] File Launcher.ps1 tidak ditemukan di folder: %ROOT_DIR%
  pause
  exit /b 1
)

where powershell >nul 2>&1
if %errorlevel%==0 (
  start "" powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File "%PS_SCRIPT%"
  exit /b 0
)

where pwsh >nul 2>&1
if %errorlevel%==0 (
  start "" pwsh -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File "%PS_SCRIPT%"
  exit /b 0
)

echo [ERROR] PowerShell tidak ditemukan di sistem ini.
pause
exit /b 1
