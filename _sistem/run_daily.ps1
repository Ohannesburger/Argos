# -*- coding: utf-8 -*-
$ErrorActionPreference = "Stop"

try {
    [Console]::InputEncoding  = [System.Text.UTF8Encoding]::new($false)
    [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
} catch {}

$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$env:ARGOS_ANSI = "1"
$env:PYTHONIOENCODING = "utf-8"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir   = Split-Path -Parent $ScriptDir
Set-Location $RootDir

$VersionFile = Join-Path $RootDir "VERSION.txt"
$Version = if (Test-Path $VersionFile) { (Get-Content $VersionFile -Raw).Trim() } else { "1.5.0" }

try { $Host.UI.RawUI.WindowTitle = "Argos v$Version — Günlük Satış Raporlama" } catch {}

$esc = [char]27
$b   = "$esc[1m"
$dim = "$esc[2m"
$cyn = "$esc[36m"
$red = "$esc[31m"
$rst = "$esc[0m"

Write-Host ""
Write-Host "${cyn}╭──────────────────────────────────────────────────────────────────╮${rst}"
Write-Host "${cyn}│${rst}  ${b}ARGOS v$Version${rst}  •  Günlük E-Ticaret Satış Raporlama Sistemi     ${cyn}│${rst}"
Write-Host "${cyn}│${rst}  ${dim}Çalışma Dizini: $($RootDir.Substring(0, [Math]::Min($RootDir.Length, 48)))${rst}"
Write-Host "${cyn}╰──────────────────────────────────────────────────────────────────╯${rst}"
Write-Host ""

$pyCmd = $null
$pyPrefix = @()
if (Get-Command py -ErrorAction SilentlyContinue) {
    try {
        & py -3 -V *> $null
        if ($LASTEXITCODE -eq 0) { $pyCmd = "py"; $pyPrefix = @("-3") }
    } catch {}
}
if (-not $pyCmd -and (Get-Command python -ErrorAction SilentlyContinue)) {
    try {
        & python -V *> $null
        if ($LASTEXITCODE -eq 0) { $pyCmd = "python"; $pyPrefix = @() }
    } catch {}
}

if (-not $pyCmd) {
    Write-Host "${red}[HATA] Python 3 bulunamadı!${rst}"
    Write-Host "Lütfen https://www.python.org/downloads/ adresinden Python 3.9+ kurun"
    Write-Host "(kurulumda 'Add Python to PATH' kutusunu işaretleyin)."
    Write-Host ""
    Read-Host "Çıkmak için Enter'a basın"
    exit 1
}

$cliPath = Join-Path $ScriptDir "cli.py"
$cliArgs = @($pyPrefix) + @($cliPath, "daily", "--interactive") + $args

& $pyCmd @cliArgs
$exitCode = $LASTEXITCODE

if ($exitCode -ne 0) {
    Write-Host ""
    Write-Host "${red}╭──────────────────────────────────────────────────────────────────╮${rst}"
    Write-Host "${red}│  [HATA] İşlem hata kodu ($exitCode) ile sonlandı. Yukarıyı kontrol edin. │${rst}"
    Write-Host "${red}╰──────────────────────────────────────────────────────────────────╯${rst}"
    Write-Host ""
    Read-Host "Çıkmak için Enter'a basın"
    exit $exitCode
}

exit 0
