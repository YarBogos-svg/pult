$ErrorActionPreference = "Stop"
$Repo = Split-Path -Parent $PSScriptRoot
$Exe = Join-Path $Repo "dist\Pult\Pult.exe"
if (-not (Test-Path -LiteralPath $Exe)) {
    throw "Нет $Exe"
}

$smokeDir = Join-Path $env:TEMP "pult-smoke-data"
if (Test-Path $smokeDir) { Remove-Item $smokeDir -Recurse -Force }
New-Item -ItemType Directory -Path $smokeDir | Out-Null
$env:PULT_DATA_DIR = $smokeDir
$crashLog = Join-Path $smokeDir "logs\pult-crash.log"
$TimeoutMs = 45000

function Show-CrashLog {
    if (Test-Path -LiteralPath $crashLog) {
        Write-Host "----- pult-crash.log -----"
        Get-Content -LiteralPath $crashLog -ErrorAction SilentlyContinue | ForEach-Object { Write-Host $_ }
        Write-Host "----- end crash log -----"
    } else {
        Write-Host "pult-crash.log ещё нет: $crashLog"
    }
}

function Invoke-Pult([string[]]$PultArgs) {
    if (-not $PultArgs -or $PultArgs.Count -eq 0) {
        throw "Invoke-Pult вызван без аргументов: Pult.exe нельзя запускать в GUI-режиме во время smoke-теста"
    }
    $label = "Pult.exe $($PultArgs -join ' ')"
    Write-Host "Running $label..."
    $p = Start-Process -FilePath $Exe -ArgumentList $PultArgs -PassThru -NoNewWindow
    $null = $p.Handle
    if (-not $p.WaitForExit($TimeoutMs)) {
        try { $p.Kill() } catch {}
        try { $null = $p.WaitForExit(5000) } catch {}
        Show-CrashLog
        throw "$label завис дольше $($TimeoutMs / 1000) с и был остановлен"
    }
    $p.Refresh()
    $code = $p.ExitCode
    if ($null -eq $code) { $code = 0 }
    if ($code -ne 0) {
        Show-CrashLog
        throw "$label завершился с кодом $code"
    }
    Write-Host "$label OK"
}

Invoke-Pult @("--smoke-test")
foreach ($name in @("gng", "parts", "pm", "agri", "grenar")) {
    Invoke-Pult @("--run-parser", $name, "--help")
}

$report = Join-Path $smokeDir "logs\smoke-test.json"
if (-not (Test-Path $report)) {
    Show-CrashLog
    throw "Smoke-тест не записал $report"
}
Write-Host "Smoke-тест Windows-сборки прошёл"
