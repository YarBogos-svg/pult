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

function Invoke-Pult([string[]]$Args) {
    $p = Start-Process -FilePath $Exe -ArgumentList $Args -Wait -PassThru -NoNewWindow
    if ($p.ExitCode -ne 0) {
        throw "Pult.exe $($Args -join ' ') завершился с кодом $($p.ExitCode)"
    }
}

Invoke-Pult @("--smoke-test")
foreach ($name in @("gng", "parts", "pm", "agri", "grenar")) {
    Invoke-Pult @("--run-parser", $name, "--help")
}

$report = Join-Path $smokeDir "logs\smoke-test.json"
if (-not (Test-Path $report)) {
    throw "Smoke-тест не записал $report"
}
Write-Host "Smoke-тест Windows-сборки прошёл"
