# Publish a ready-to-run download on GitHub Releases.
#   powershell -ExecutionPolicy Bypass -File release.ps1 1.1.0
# Makes a clean build (no personal defaults), checks it, zips it and uploads it.
param([Parameter(Mandatory = $true)][string]$Version)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$tag = "v$($Version.TrimStart('v'))"

if (git status --porcelain) { throw "Commit and push your changes before releasing." }

& "$PSScriptRoot\build.ps1" -Clean

# Make sure nothing personal slipped into the build.
$folder = "release\Emerge Worklog"
$personal = 'REDACTED'
$hits = Get-ChildItem $folder -Recurse -File -Include *.json, *.js, *.html, *.css, *.txt |
    Select-String -Pattern $personal -CaseSensitive
if ($hits) { $hits | ForEach-Object { Write-Output $_ }; throw "Personal data found in the build. Not releasing." }

$zip = "release\Emerge-Worklog-$tag.zip"
Remove-Item $zip -ErrorAction SilentlyContinue
Compress-Archive -Path $folder -DestinationPath $zip

$notes = @"
**Download ``Emerge-Worklog-$tag.zip`` below**, then:

1. Right-click the ZIP and choose **Extract All…** (put it somewhere like Documents).
2. Open the extracted **Emerge Worklog** folder and double-click **Emerge Worklog.exe**.
3. First launch opens **Settings**: enter your name, your schools (exactly as payroll codes them) and your mileage, then **Save settings**.

Tip: right-click ``Emerge Worklog.exe`` and choose **Send to, Desktop (create shortcut)**.
Updating: extract the new ZIP over the old folder. Your entries and settings are kept.
"@
gh release create $tag $zip --title "Emerge Worklog $tag" --notes $notes
if ($LASTEXITCODE -ne 0) { throw "Couldn't create the GitHub release" }
Write-Output "Released $tag"
