# Change the app's picture and rebuild.
#   powershell -ExecutionPolicy Bypass -File set_icon.ps1 "C:\path\to\picture.png"
#   powershell -ExecutionPolicy Bypass -File set_icon.ps1            (restores the built-in icon)
param([string]$Image = "")
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$py = "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe"
if ($Image) {
    if (-not (Test-Path $Image)) { throw "Picture not found: $Image" }
    & $py tools\make_icon.py (Resolve-Path $Image).Path
} else {
    & $py tools\make_icon.py
}
if ($LASTEXITCODE -ne 0) { throw "Couldn't make the icon" }
Get-Process -Name 'Emerge Worklog' -ErrorAction SilentlyContinue | Stop-Process -Force
& "$PSScriptRoot\build.ps1"
Remove-Item build, "Emerge Worklog.spec" -Recurse -Force -ErrorAction SilentlyContinue
ie4uinit.exe -show
Write-Output "Done. The new icon is in the app, the sidebar and the desktop shortcut."
