@echo off
setlocal
cd /d "%~dp0"

set "PS_EXE=powershell.exe"
where pwsh >nul 2>nul
if %errorlevel%==0 set "PS_EXE=pwsh.exe"

where wt >nul 2>nul
if %errorlevel%==0 (
    start "" wt.exe -d "%~dp0" --title "Argos" %PS_EXE% -NoProfile -ExecutionPolicy Bypass -File "%~dp0_sistem\run_daily.ps1" %*
    exit /b 0
)

%PS_EXE% -NoProfile -ExecutionPolicy Bypass -File "%~dp0_sistem\run_daily.ps1" %*
exit /b %errorlevel%
