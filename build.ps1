# Build "Emerge Worklog.exe".
#   powershell -ExecutionPolicy Bypass -File build.ps1          your own build + desktop shortcut
#   powershell -ExecutionPolicy Bypass -File build.ps1 -Clean   blank build for sharing (no personal defaults)
param([switch]$Clean)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$py = & "$PSScriptRoot\find_python.ps1"
Write-Output "Using Python: $py"
& $py -m pip install --disable-pip-version-check --quiet -r requirements.txt
if ($LASTEXITCODE -ne 0) { throw "Couldn't install the required Python packages" }

# Real names/schools/mileage (git-ignored) are bundled only in your own build.
$extra = @()
if (-not $Clean -and (Test-Path "worklog\assets\defaults.local.json")) {
    $extra = @("--add-data", "worklog\assets\defaults.local.json;worklog\assets")
}
$dist = if ($Clean) { "release" } else { "dist" }
$work = if ($Clean) { "build-release" } else { "build" }
# Shared builds are one .exe: nothing to extract, and Windows' download mark
# can't block its parts. Your own build stays a folder (starts faster).
$mode = if ($Clean) { "--onefile" } else { "--onedir" }
if ($Clean) { Remove-Item $dist -Recurse -Force -ErrorAction SilentlyContinue }

& $py -m PyInstaller --noconfirm --clean --windowed $mode --name "Emerge Worklog" `
    --icon "worklog\assets\icon.ico" `
    --add-data "ui;ui" `
    --add-data "worklog\assets\template.xlsx;worklog\assets" `
    @extra `
    --distpath $dist --workpath $work main.py
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }
Remove-Item $work, "Emerge Worklog.spec" -Recurse -Force -ErrorAction SilentlyContinue

if ($Clean) {
    $exe = Join-Path $PSScriptRoot "$dist\Emerge Worklog.exe"
    $bytes = [IO.File]::ReadAllBytes($exe)
    if ([Text.Encoding]::ASCII.GetString($bytes).Contains("defaults.local.json")) {
        throw "Clean build contains personal defaults. Not safe to share."
    }
    Write-Output "Built: $exe"
    return
}
$exe = Join-Path $PSScriptRoot "$dist\Emerge Worklog\Emerge Worklog.exe"
Write-Output "Built: $exe"

$lnk = Join-Path ([Environment]::GetFolderPath("Desktop")) "Emerge Worklog.lnk"
$sh = New-Object -ComObject WScript.Shell
$s = $sh.CreateShortcut($lnk)
$s.TargetPath = $exe
$s.WorkingDirectory = Split-Path $exe
$s.Description = "Emerge Consulting Group worklog"
$s.IconLocation = "$exe,0"
$s.Save()
Write-Output "Shortcut: $lnk"
