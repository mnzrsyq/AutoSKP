$ErrorActionPreference = "Stop"
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $PSCommandPath + '"')) -Wait
    exit $LASTEXITCODE
}
Add-Type -AssemblyName System.Windows.Forms
$uninstallKey = Get-ItemProperty -LiteralPath 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\SKP-Otomatis' -ErrorAction SilentlyContinue
$installDir = if ($uninstallKey.InstallLocation) { $uninstallKey.InstallLocation } else { Join-Path $env:ProgramFiles 'SKP Otomatis' }
$startMenu = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs\SKP Otomatis'
Remove-Item -LiteralPath $startMenu -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'SKP Otomatis.lnk') -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\SKP-Otomatis' -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $installDir -Recurse -Force -ErrorAction SilentlyContinue
[System.Windows.Forms.MessageBox]::Show('SKP Otomatis berhasil dihapus.', 'SKP Otomatis', 'OK', 'Information') | Out-Null
