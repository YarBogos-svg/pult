$ErrorActionPreference = "Stop"
$Repo = Split-Path -Parent $PSScriptRoot
$App = Join-Path $Repo "windows-pult"
$Dist = Join-Path $Repo "dist"
$Build = Join-Path $Repo "build"
$Python = if ($env:PULT_PYTHON) { $env:PULT_PYTHON } else { "python" }

Write-Host "Python: $Python"
& $Python -m pip install --upgrade pip
& $Python -m pip install -r (Join-Path $App "requirements-build.txt")

if (Test-Path $Dist) { Remove-Item $Dist -Recurse -Force }
if (Test-Path $Build) { Remove-Item $Build -Recurse -Force }

Push-Location $App
try {
    & $Python -m PyInstaller --noconfirm --clean --distpath $Dist --workpath $Build (Join-Path $App "pult.spec")
} finally {
    Pop-Location
}

$Payload = Join-Path $Dist "Pult"
if (-not (Test-Path (Join-Path $Payload "Pult.exe"))) {
    throw "PyInstaller не собрал dist\Pult\Pult.exe"
}

Copy-Item (Join-Path $Repo "scripts\Install-Pult.ps1") (Join-Path $Payload "Install-Pult.ps1") -Force
Copy-Item (Join-Path $Repo "scripts\Install-Pult.bat") (Join-Path $Payload "Install-Pult.bat") -Force
Copy-Item (Join-Path $App "version.txt") (Join-Path $Payload "version.txt") -Force
Copy-Item (Join-Path $Repo "README.md") (Join-Path $Payload "README.md") -Force

$Zip = Join-Path $Repo "Pult-Windows.zip"
if (Test-Path $Zip) { Remove-Item $Zip -Force }
Compress-Archive -Path $Payload -DestinationPath $Zip -Force
Write-Host "Готово: $Zip"
