# Publish a ready-to-run download on GitHub Releases.
#   powershell -ExecutionPolicy Bypass -File release.ps1 1.2.0
# Makes a clean single-file build (no personal defaults), tests it the way a
# coworker would get it, and uploads it.
param([Parameter(Mandatory = $true)][string]$Version)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$tag = "v$($Version.TrimStart('v'))"

if (git status --porcelain) { throw "Commit and push your changes before releasing." }

& "$PSScriptRoot\build.ps1" -Clean
$exe = "release\Emerge Worklog.exe"

# Test it as a download: mark it "from the internet", run it with a blank
# data folder, and have it save an entry and export.
& "$PSScriptRoot\tests\test_download.ps1" -Exe $exe
if ($LASTEXITCODE -ne 0) { throw "The release build failed its download test. Not releasing." }

$asset = "release\Emerge-Worklog.exe"
Copy-Item $exe $asset -Force

# Notes go through a file: Windows PowerShell mangles quotes in arguments to other programs.
$notesFile = Join-Path $env:TEMP "emerge-worklog-release-notes.md"
$notes = @'
**Download `Emerge-Worklog.exe` below and double-click it.** Nothing to install or extract.

- The first time, Windows may say "Windows protected your PC". Click **More info**, then **Run anyway**.
- First launch opens **Settings**: enter your name, your schools (exactly as payroll codes them) and your mileage, then **Save settings**.
- Keep the file somewhere permanent (like Documents) and make a shortcut: right-click it, choose **Send to, Desktop (create shortcut)**.
- Updating: download the new file and replace the old one. Your entries and settings are kept.
'@
[IO.File]::WriteAllText($notesFile, $notes)   # UTF-8 without a byte-order mark
gh release create $tag $asset --title "Emerge Worklog $tag" --notes-file $notesFile --latest
Remove-Item $notesFile -ErrorAction SilentlyContinue
if ($LASTEXITCODE -ne 0) { throw "Couldn't create the GitHub release" }
Write-Output "Released $tag"
