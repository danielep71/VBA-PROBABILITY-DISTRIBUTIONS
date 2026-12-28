param(
    [string]$RunId,
    [string]$ZipPath = (Join-Path $env:USERPROFILE 'Downloads\explorer-workbook-and-evidence.zip'),
    [string]$OutDirectory = 'test-results\desktop-acceptance',
    [string]$ExpectedSha256,
    [string]$Repository = 'danielep71/vba-probability-distributions'
)
# Guided desktop acceptance of the demo workbook (#253, #262): the part that
# the self-hosted runner cannot do, a person looking at every sheet and
# clicking the Ribbon, the navigation bar and the Home links with the mouse.
#
# The script does everything else. It fetches the workbook of an Explorer
# run (with the GitHub CLI when -RunId is given, otherwise from the
# downloaded artifact zip), checks its SHA-256, opens it in the person's own
# Excel, reads the Excel version and bitness, asks one yes/no question per
# check, checks after Excel closes that the file was not saved, and writes the
# answers as JSON next to the workbook and to the clipboard. It changes
# nothing in Excel and never saves the workbook.
#
# Windows PowerShell 5.1, no administrator rights, from the repository root:
#   .\tools\demobuild\Record-DesktopAcceptance.ps1 -RunId <run>
# The exit code is 1 when a check fails or the file changed, 0 otherwise; a
# check not done is recorded as SKIPPED and the status says PASS_WITH_SKIPS.
$ErrorActionPreference = 'Stop'
$artifact = 'explorer-workbook-and-evidence'
New-Item -ItemType Directory -Force -Path $OutDirectory | Out-Null
$directory = (Resolve-Path $OutDirectory).Path

# Fetch the artifact through the REST API (gh run download uses GraphQL,
# whose rate limit is separate and can be spent), or take the downloaded zip.
$gh = Get-Command gh -ErrorAction SilentlyContinue
$zip = $null
$fromRun = $false
if ($RunId -and $gh) {
    Write-Host "Downloading $artifact of run $RunId ..."
    try {
        $listing = & gh api "repos/$Repository/actions/runs/$RunId/artifacts?per_page=100" | Out-String | ConvertFrom-Json
        $item = $listing.artifacts | Where-Object { $_.name -eq $artifact -and -not $_.expired } | Select-Object -First 1
        if (-not $item) { throw "Run $RunId has no unexpired artifact $artifact." }
        $token = (& gh auth token | Out-String).Trim()
        $zip = Join-Path $directory "$artifact.zip"
        $headers = @{Authorization = "Bearer $token"; Accept = 'application/vnd.github+json'}
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $item.archive_download_url -Headers $headers -OutFile $zip -UseBasicParsing
        $fromRun = $true
    } catch {
        Write-Warning "Download through the GitHub API failed: $($_.Exception.Message)"
        $zip = $null
    }
}
if (-not $zip) {
    if (-not (Test-Path $ZipPath)) {
        throw "No download and no zip at $ZipPath. Download $artifact from the run page, or pass -ZipPath."
    }
    $zip = $ZipPath
}
Expand-Archive -Path $zip -DestinationPath $directory -Force
$workbook = Join-Path $directory 'Probability-Distributions-Demo.xlsm'
Unblock-File $workbook
$hash = (Get-FileHash $workbook -Algorithm SHA256).Hash
if ($ExpectedSha256 -and $hash -ne $ExpectedSha256.ToUpperInvariant()) {
    throw "SHA-256 $hash differs from the expected $ExpectedSha256."
}
# A zip taken from Downloads may come from another run: name the run only when
# the artifact came from it, or the workbook matches the expected digest.
$runVerified = $fromRun -or [bool]$ExpectedSha256
if ($RunId -and -not $runVerified) {
    Write-Warning "The zip was not downloaded from run $RunId and no -ExpectedSha256 was given: the record leaves workflow_run empty."
}
$manifestPath = Join-Path $directory 'manifest.json'
$commit = $null
if (Test-Path $manifestPath) { $commit = (Get-Content $manifestPath -Raw | ConvertFrom-Json).commit }
Write-Host "Workbook SHA-256 $hash, commit $commit"

# Open it in the person's Excel and read what Excel runs.
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw 'Excel is already open. Close it first, so the check runs in a fresh Excel.'
}
Start-Process $workbook
$process = $null
for ($i = 0; $i -lt 60 -and -not $process; $i++) {
    Start-Sleep -Seconds 1
    $process = Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -First 1
}
if (-not $process) { throw 'Excel did not start within 60 seconds.' }
$excelVersion = $null
try { $excelVersion = $process.MainModule.FileVersionInfo.ProductVersion } catch {
    if ($process.Path) { $excelVersion = (Get-Item $process.Path).VersionInfo.ProductVersion }
}
$platform = $null
try {
    $platform = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -Name Platform).Platform
} catch {
    if ($process.Path -like '*Program Files (x86)*') { $platform = 'x86' } elseif ($process.Path) { $platform = 'x64' }
}
$os = $null
try {
    $osInfo = Get-CimInstance Win32_OperatingSystem
    $os = "$($osInfo.Caption) $($osInfo.Version)"
} catch { $os = [Environment]::OSVersion.VersionString }
Write-Host "Excel $excelVersion, $platform; $os"

# One question per check; a KO asks for one line of what was seen.
$checks = @(
    @{id = 'open'; text = 'The workbook opened without a repair message and with macros enabled.'},
    @{id = 'ribbon_goto'; text = 'Ribbon: Home and every Go to entry, clicked, show the right sheet.'},
    @{id = 'ribbon_recalculate'; text = 'Ribbon: Recalculate, clicked, recalculates with no error.'},
    @{id = 'ribbon_navigation_bar'; text = 'Ribbon: Navigation bar, clicked twice, hides then shows column A and the bar.'},
    @{id = 'ribbon_reset'; text = 'Ribbon: Reset inputs on Probabilities: Cancel changes nothing, OK restores the inputs.'},
    @{id = 'bar_clicks'; text = 'Bar: a few buttons on two or three sheets go to the right sheet, the current one marked.'},
    @{id = 'home_links'; text = 'Home: every link of the table, clicked, goes to its sheet.'},
    @{id = 'visual'; text = 'Every sheet at 100% zoom: no clipped text, no #NAME?/#VALUE!, no empty chart.'},
    @{id = 'ribbon_single'; text = 'Ribbon: exactly one demo tab, no duplicated group or button; Alt shows its keytip.'},
    @{id = 'isolation_click'; text = 'Ctrl+N for a blank workbook, back to the demo, Ribbon Go to Explorer: the demo shows Explorer, the blank one is untouched. Close the blank one without saving.'},
    @{id = 'protection_explorer'; text = 'Explorer: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_probabilities'; text = 'Probabilities: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_parameters'; text = 'Parameters: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_comparison'; text = 'Comparison: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_tails'; text = 'Tails: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_discrete'; text = 'Discrete: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_risk'; text = 'Risk: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'protection_diagnostics'; text = 'Diagnostics: typing over a formula cell, Delete on it and Paste over it are refused with the protected-sheet message, the formula is unchanged; an input cell accepts a value (then Ctrl+Z).'},
    @{id = 'python_fallback'; text = 'Comparison: the Python column shows its stored values and no error, with no Python running.'},
    @{id = 'template_look'; text = 'Beside the template workbook: same bands, fonts, colours, table style and frozen panes on every sheet (S if the template is not at hand).'}
)
$results = @()
Write-Host ''
Write-Host 'Do each check in Excel, then answer here: Y (yes, as described), N (no) or S (not done).'
foreach ($check in $checks) {
    do { $answer = (Read-Host "$($check.text) [Y/N/S]").Trim().ToUpperInvariant() } until ($answer -in @('Y', 'N', 'S'))
    $entry = [ordered]@{id = $check.id; check = $check.text; result = 'PASS'}
    if ($answer -eq 'N') {
        $entry.result = 'FAIL'
        $entry.seen = Read-Host 'What did you see (one line)'
    } elseif ($answer -eq 'S') {
        # A check not done is recorded as skipped with its reason, never as a pass.
        $entry.result = 'SKIPPED'
        $entry.reason = Read-Host 'Why was it not done (one line)'
    }
    $results += [pscustomobject]$entry
}

# The workbook must come back unsaved.
Write-Host ''
Write-Host 'Close Excel now, choosing Do not save.'
while (Get-Process EXCEL -ErrorAction SilentlyContinue) { Start-Sleep -Seconds 1 }
$unchanged = ((Get-FileHash $workbook -Algorithm SHA256).Hash -eq $hash)

$failed = @($results | Where-Object { $_.result -eq 'FAIL' }).Count
$skipped = @($results | Where-Object { $_.result -eq 'SKIPPED' }).Count
$status = 'PASS'
if ($skipped -gt 0) { $status = 'PASS_WITH_SKIPS' }
if ($failed -gt 0 -or -not $unchanged) { $status = 'FAIL' }
$record = [ordered]@{
    recorded_date = (Get-Date -Format 'yyyy-MM-dd')
    workflow_run = $(if ($runVerified) { $RunId } else { $null })
    workflow_run_unverified = $(if ($runVerified) { $null } else { $RunId })
    source_commit = $commit
    workbook_sha256 = $hash
    excel_version = $excelVersion
    excel_platform = $platform
    os = $os
    artifact = $artifact
    scope = 'Physical mouse clicks on the Ribbon, the navigation bar and the Home links, a second workbook, the protected and editable cells of each thematic sheet, the Python column, and a look at every sheet beside the template, by a person at desktop Excel.'
    checks = $results
    workbook_unchanged_after_close = $unchanged
    status = $status
}
$json = $record | ConvertTo-Json -Depth 4
$out = Join-Path $directory 'desktop-acceptance.json'
[System.IO.File]::WriteAllText($out, $json, (New-Object System.Text.UTF8Encoding $false))
try { Set-Clipboard -Value $json; $copied = ' and copied to the clipboard' } catch { $copied = '' }
Write-Host ''
Write-Host $json
Write-Host "Status $status. Written to $out$copied."
if ($status -eq 'FAIL') { exit 1 }
