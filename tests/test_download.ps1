# Run a built .exe the way a coworker gets it: marked "downloaded from the
# internet", in a fresh folder, with no saved data. The app's self-test saves
# an entry, exports a worklog and checks the screens load.
#   powershell -ExecutionPolicy Bypass -File tests\test_download.ps1 -Exe "release\Emerge Worklog.exe"
param([Parameter(Mandatory = $true)][string]$Exe)
$ErrorActionPreference = "Stop"

$root = Join-Path $env:TEMP ("wl-download-test-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Path $root | Out-Null
$copy = Join-Path $root "Emerge-Worklog.exe"
Copy-Item $Exe $copy
Set-Content -Path $copy -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3`r`nReferrerUrl=https://github.com/`r`n"
$marked = [bool](Get-Item $copy -Stream Zone.Identifier -ErrorAction SilentlyContinue)

$result = Join-Path $root "result.json"
$psi = New-Object System.Diagnostics.ProcessStartInfo $copy
$psi.UseShellExecute = $false          # skip the one-time "Run anyway" prompt a person clicks through
$psi.WorkingDirectory = $root
$psi.EnvironmentVariables["EMERGE_WORKLOG_DATA"] = Join-Path $root "data"
$psi.EnvironmentVariables["WORKLOG_SELFTEST"] = $result
$p = [System.Diagnostics.Process]::Start($psi)
$finished = $p.WaitForExit(120000)
if (-not $finished) { $p.Kill() }

$ok = $false
if ($marked -and $finished -and (Test-Path $result)) {
    $r = Get-Content $result -Raw | ConvertFrom-Json
    $ok = $r.saved -and $r.export_ok -and $r.ui_loaded -and -not $r.error
    Write-Output ("download test: marked={0} saved={1} exported={2} ui={3}" -f $marked, $r.saved, $r.export_ok, $r.ui_loaded)
    if ($r.error) { Write-Output $r.error }
} else {
    $log = Join-Path $root "data\error.log"
    Write-Output ("download test: marked={0} finished={1} result={2}" -f $marked, $finished, (Test-Path $result))
    if (Test-Path $log) { Get-Content $log -Tail 15 }
}
Remove-Item $root -Recurse -Force -ErrorAction SilentlyContinue
if ($ok) { Write-Output "download test: PASS"; exit 0 } else { Write-Output "download test: FAIL"; exit 1 }
