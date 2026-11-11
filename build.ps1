$ErrorActionPreference = "Stop"
$Project = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Project

$PythonPath = @(
    (Join-Path $env:LOCALAPPDATA "Python\bin\python.exe"),
    (Join-Path $env:ProgramFiles "Python313\python.exe"),
    (Join-Path $env:ProgramFiles "Python312\python.exe"),
    (Join-Path $env:ProgramFiles "Python311\python.exe")
) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $PythonPath) {
    $PythonCommand = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($PythonCommand -and $PythonCommand.Source -notlike "*WindowsApps*") { $PythonPath = $PythonCommand.Source }
}
if (-not $PythonPath) { throw "Python 3.11+ diperlukan sekali untuk proses build. Pasang dari python.org, lalu jalankan build.ps1 lagi." }
& $PythonPath -m venv .venv-build
$VenvPython = Join-Path $Project ".venv-build\Scripts\python.exe"
& $VenvPython -m pip install --upgrade pip
& $VenvPython -m pip install -r requirements-build.txt
& $VenvPython -m PyInstaller --noconfirm --clean "SKP-Otomatis.spec"
& $VenvPython -m PyInstaller --noconfirm --clean --distpath (Join-Path $Project "dist\installer") --workpath (Join-Path $Project "build\setup") "setup.spec"
Write-Host "Build selesai: dist\SKP-Otomatis.exe"
Write-Host "Installer: dist\installer\SKP-Otomatis-Setup.exe"
