# Build "Emerge Worklog.exe" and put a shortcut on the desktop.
#   powershell -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$py = & "$PSScriptRoot\find_python.ps1"
Write-Output "Using Python: $py"
& $py -m pip install --disable-pip-version-check --quiet -r requirements.txt
if ($LASTEXITCODE -ne 0) { throw "Couldn't install the required Python packages" }

# Real names/schools/mileage (git-ignored) are bundled when present.
$extra = @()
if (Test-Path "worklog\assets\defaults.local.json") {
    $extra = @("--add-data", "worklog\assets\defaults.local.json;worklog\assets")
}

& $py -m PyInstaller --noconfirm --clean --windowed --name "Emerge Worklog" `
    --icon "worklog\assets\icon.ico" `
    --add-data "ui;ui" `
    --add-data "worklog\assets\template.xlsx;worklog\assets" `
    @extra `
    --distpath dist --workpath build main.py
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }

$exe = Join-Path $PSScriptRoot "dist\Emerge Worklog\Emerge Worklog.exe"
$lnk = Join-Path ([Environment]::GetFolderPath("Desktop")) "Emerge Worklog.lnk"
$sh = New-Object -ComObject WScript.Shell
$s = $sh.CreateShortcut($lnk)
$s.TargetPath = $exe
$s.WorkingDirectory = Split-Path $exe
$s.Description = "Emerge Consulting Group worklog"
$s.IconLocation = "$exe,0"
$s.Save()
Write-Output "Built: $exe"
Write-Output "Shortcut: $lnk"
