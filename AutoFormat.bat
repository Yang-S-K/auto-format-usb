@echo off
REM USB auto-format: runs while this window is open, close it to stop.

REM ===== Settings (edit here) =====
set FS=exFAT
set LABEL=USB
set MAXGB=2000
set DELAY=1
REM ================================

REM Request admin rights if not already elevated
net session >nul 2>&1
if %errorlevel% neq 0 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

set "DIR=%~dp0"
set "DIR=%DIR:~0,-1%"
REM Load the .ps1 explicitly as UTF-8 so Chinese text works with or without BOM
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$d=$env:DIR; $code=[IO.File]::ReadAllText((Join-Path $d 'AutoFormatUSB.ps1'),[Text.Encoding]::UTF8); & ([scriptblock]::Create($code)) -ScriptDir $d -FileSystem $env:FS -Label $env:LABEL -MaxSizeGB $env:MAXGB -DelaySeconds $env:DELAY"
echo.
pause
