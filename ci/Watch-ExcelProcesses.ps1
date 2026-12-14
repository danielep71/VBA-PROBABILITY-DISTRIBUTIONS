param(
    [switch]$Snapshot,
    [switch]$Report,
    [switch]$Stop,
    [int]$GraceSeconds = 20,
    [string]$StateFile = '',
    [string]$ExcelProcessName = 'EXCEL'
)
# Which Excel processes does an Excel job leave behind on the runner (#570)?
#
#   -Snapshot  Record the Excel processes that exist now. Run it right after the Excel runner lock is
#              taken: the lock script has just waited for every other Excel to close, so the list is
#              normally empty.
#   -Report    List the Excel processes that exist now and were not in the snapshot: they started during
#              the job. Each one is reported with its id, its start time and whether it has a window, and
#              raises a warning annotation. A process that is still closing gets GraceSeconds to finish.
#   -Stop      With -Report, end the survivors that started during the job and hold nothing a person
#              could lose: no window at all, or a window titled just "Excel", which is an Excel with no
#              workbook open. That is what an automation step leaves behind when Quit does not end the
#              process. An Excel that was already there, or that shows a workbook, is reported and never
#              ended.
#
# After -Report the step prints every Excel process that remains, visible or not. It exits 1 only when a
# process that started during the job could not be ended. Run it before the lock is released.
$ErrorActionPreference = 'Stop'
if (-not $StateFile) {
    $base = if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }
    $StateFile = Join-Path $base 'excel-processes-snapshot.json'
}

function Get-ExcelProcesses {
    $list = @()
    foreach ($process in @(Get-Process -Name $ExcelProcessName -ErrorAction SilentlyContinue)) {
        $start = ''
        try { $start = $process.StartTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') } catch { }
        $window = $false
        try { $window = ($process.MainWindowHandle -ne [IntPtr]::Zero) } catch { }
        $list += [pscustomobject]@{
            pid = [int]$process.Id
            start = $start
            has_window = [bool]$window
            title = [string]$process.MainWindowTitle
        }
    }
    return $list
}

function Format-Process($Item) {
    $window = 'no window'
    if ($Item.has_window) { $window = 'window "' + $Item.title + '"' }
    return ('pid ' + $Item.pid + ', started ' + $Item.start + ' UTC, ' + $window)
}

function Test-Known($Item, $Known) {
    foreach ($old in $Known) {
        if ($old.pid -eq $Item.pid -and $old.start -eq $Item.start) { return $true }
    }
    return $false
}

if ($Snapshot -eq $Report) {
    Write-Output 'Give exactly one of -Snapshot and -Report.'
    exit 2
}

if ($Snapshot) {
    $now = @(Get-ExcelProcesses)
    $state = [ordered]@{
        taken = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        processes = $now
    }
    [System.IO.File]::WriteAllText($StateFile, ($state | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding $false))
    if ($now.Count -eq 0) { Write-Output 'Excel processes at the start of the job: none.' }
    foreach ($item in $now) { Write-Output ('Excel process at the start of the job: ' + (Format-Process $item)) }
    exit 0
}

$known = @()
if (Test-Path $StateFile) {
    $known = @((Get-Content $StateFile -Raw | ConvertFrom-Json).processes)
} else {
    Write-Output ('No snapshot at ' + $StateFile + ': every Excel process is treated as one that was already there.')
    $known = @(Get-ExcelProcesses)
}

# Give a process that is still closing a moment to finish.
$deadline = (Get-Date).AddSeconds($GraceSeconds)
do {
    $started = @(Get-ExcelProcesses | Where-Object { -not (Test-Known $_ $known) })
    if ($started.Count -eq 0) { break }
    Start-Sleep -Seconds 2
} while ((Get-Date) -lt $deadline)

$failed = $false
if ($started.Count -eq 0) {
    Write-Output 'No Excel process started by this job is still running.'
}
foreach ($item in $started) {
    Write-Output ('::warning::An Excel process started during this job is still running: ' + (Format-Process $item))
    if ($Stop -and ((-not $item.has_window) -or $item.title -eq 'Excel')) {
        Stop-Process -Id $item.pid -Force -ErrorAction SilentlyContinue
        $gone = $false
        for ($i = 0; $i -lt 10 -and -not $gone; $i++) {
            Start-Sleep -Seconds 1
            $gone = -not (Get-Process -Id $item.pid -ErrorAction SilentlyContinue)
        }
        if ($gone) { Write-Output ('  ended: pid ' + $item.pid) }
        else { Write-Output ('  could not end pid ' + $item.pid); $failed = $true }
    } elseif ($Stop) {
        Write-Output ('  shows a workbook: left alone, pid ' + $item.pid)
    }
}

$remaining = @(Get-ExcelProcesses)
if ($remaining.Count -eq 0) { Write-Output 'Excel processes on the runner now, visible or not: none.' }
foreach ($item in $remaining) {
    $origin = 'started during this job'
    if (Test-Known $item $known) { $origin = 'already there at the start' }
    Write-Output ('Excel process on the runner now: ' + (Format-Process $item) + ' (' + $origin + ')')
}
if ($failed) { exit 1 }
exit 0
