@echo off
powershell.exe -STA -ExecutionPolicy Bypass -NoProfile -File "%~dp0SPFileManager.ps1"
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo An error occurred. Press any key to close.
    pause >nul
)
