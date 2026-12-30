@echo off
setlocal
chcp 65001 >nul
set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"
cd /d "%ROOT%"

set "PS_EXE=powershell.exe"
where pwsh >nul 2>nul
if %errorlevel%==0 set "PS_EXE=pwsh.exe"

where wt >nul 2>nul
if %errorlevel%==0 (
    start "" wt.exe -d "%ROOT%" --title "Argos" -- %PS_EXE% -NoProfile -ExecutionPolicy Bypass -File "_sistem\run_daily.ps1" %*
    exit /b 0
)

%PS_EXE% -NoProfile -ExecutionPolicy Bypass -File "%ROOT%\_sistem\run_daily.ps1" %*
exit /b %errorlevel%
