# Temporary (#262): end one Excel process left by a cancelled run of this branch, by pid and start time.
param([Parameter(Mandatory=$true)][int]$ProcessId, [Parameter(Mandatory=$true)][string]$Start)
$ErrorActionPreference = 'Stop'
$process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
if ($null -eq $process -or $process.ProcessName -ne 'EXCEL') { Write-Output "No Excel process $ProcessId." }
else {
    $started = $process.StartTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    if ($started -ne $Start) { throw "Excel $ProcessId started at $started, not ${Start}: left alone." }
    Stop-Process -Id $ProcessId -Force
    Start-Sleep -Seconds 3
    Write-Output "Ended pid $ProcessId."
}
$left = @(Get-Process EXCEL -ErrorAction SilentlyContinue)
if ($left.Count -eq 0) { Write-Output 'Excel processes on the runner now, visible or not: none.' }
foreach ($item in $left) { Write-Output ("Excel process on the runner now: pid {0}, started {1:u}, window '{2}'" -f $item.Id, $item.StartTime.ToUniversalTime(), $item.MainWindowTitle) }
