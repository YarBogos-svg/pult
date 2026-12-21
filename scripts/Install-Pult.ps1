$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$exe = Join-Path $here "Pult.exe"
if (-not (Test-Path -LiteralPath $exe)) {
    throw "Рядом нет Pult.exe. Распакуй весь архив Pult-Windows.zip и запусти Install-Pult.bat из папки Pult."
}

$target = Join-Path $env:LOCALAPPDATA "Programs\Pult"
New-Item -ItemType Directory -Path $target -Force | Out-Null
Copy-Item -Path (Join-Path $here "*") -Destination $target -Recurse -Force

$desktop = [Environment]::GetFolderPath("Desktop")
$startMenu = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs"
$shell = New-Object -ComObject WScript.Shell

function Save-Shortcut($path) {
    $link = $shell.CreateShortcut($path)
    $link.TargetPath = Join-Path $target "Pult.exe"
    $link.WorkingDirectory = $target
    $link.WindowStyle = 1
    $link.Description = "Пульт парсеров"
    $ico = Join-Path $target "pult.ico"
    if (Test-Path $ico) { $link.IconLocation = $ico }
    $link.Save()
}

Save-Shortcut (Join-Path $desktop "Пульт.lnk")
Save-Shortcut (Join-Path $startMenu "Пульт.lnk")

Write-Host "Пульт установлен в $target"
Start-Process -FilePath (Join-Path $target "Pult.exe") -WorkingDirectory $target
