param([switch]$Cleanup, [switch]$StopStray, [int]$ProcessId = 0, [string]$Start = '')
# TEMPORARY, #570 test only; removed before the pull request is ready. -Plant starts a hidden Excel that
# an automation step "forgets" (Visible toggled, UserControl set, no Quit), to prove that the report step of
# demo-explorer.yml finds and ends it. -Cleanup ends it if the report did not, so a failed test never leaves
# an Excel on the runner.
$ErrorActionPreference = 'Stop'
if ($StopStray) {
    # One-off: end the Excel that the test run 49238219324 left on the runner (pid, start time and the bare
    # "Excel" window must all match, so no other process can be hit), then list what remains.
    $process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($null -eq $process -or $process.ProcessName -ne 'EXCEL') { Write-Output "pid $ProcessId is not an Excel process now: nothing to end." }
    else {
        $started = $process.StartTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        if ($started -ne $Start -or $process.MainWindowTitle -ne 'Excel') {
            Write-Output "pid $ProcessId does not match (started $started, window '$($process.MainWindowTitle)'): left alone."
        } else {
            Stop-Process -Id $ProcessId -Force
            Start-Sleep -Seconds 3
            Write-Output "Ended pid $ProcessId."
        }
    }
    $left = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
    if ($left.Count -eq 0) { Write-Output 'Excel processes on the runner now, visible or not: none.' }
    foreach ($p in $left) { Write-Output ("Excel process on the runner now: pid $($p.Id), started $($p.StartTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')) UTC, window '$($p.MainWindowTitle)'") }
    exit 0
}
$file = Join-Path $(if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }) 'planted-excel.txt'
if ($Cleanup) {
    if (-not (Test-Path $file)) { Write-Output 'No planted Excel to clean.'; exit 0 }
    $planted = [int](Get-Content $file -Raw).Trim()
    if (Get-Process -Id $planted -ErrorAction SilentlyContinue) {
        Write-Output ("The planted Excel (pid $planted) SURVIVED the report step: the report did not end it.")
        Stop-Process -Id $planted -Force
    } else {
        Write-Output "The planted Excel (pid $planted) was already ended by the report step."
    }
    Remove-Item $file -Force
    exit 0
}
$before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $true
$excel.Visible = $false
$excel.UserControl = $true
Start-Sleep -Seconds 3
$after = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$planted = @($after | Where-Object { $before -notcontains $_ })
if ($planted.Count -ne 1) { throw ('Expected one new Excel process, found ' + $planted.Count) }
Set-Content -Path $file -Value $planted[0]
[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
Write-Output ("Planted a hidden Excel, pid " + $planted[0] + '.')
