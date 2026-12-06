param(
    [switch]$Acquire,
    [switch]$Release,
    [string]$LockDirectory = 'C:\ProgramData\excel-runner-lock',
    [int]$WaitMinutes = 90,
    [int]$ExcelWaitMinutes = 10,
    [int]$PollSeconds = 15,
    [int]$OwnerProcessId = 0,
    [string]$ExcelProcessName = 'EXCEL'
)
# One Excel job at a time on the runner machine (#524). The machine hosts the runners of several
# repositories, and their jobs drive Excel in the same interactive session: two at once lose their Excel
# processes. Every such job takes this lock after its checkout and releases it in a last step that always
# runs. Every repository that shares the machine runs the same code; this copy is the reference. A copy may
# differ in this opening comment, its folder and its line endings: it is compared on its code, not its bytes.
#
#   -Acquire   Take the lock, waiting up to WaitMinutes while another job holds it. Then wait up to
#              ExcelWaitMinutes for any Excel that is already open to close. Exit 1 on either timeout; the
#              lock is not held after a failure.
#   -Release   Remove the lock if this job holds it. Always exit 0.
#
# The lock is the file excel.lock in LockDirectory. It names its holder: the repository, the run, and the
# process id and start time of the Runner.Worker of the job, which lives exactly as long as the job. A lock
# whose Runner.Worker is gone is abandoned (a crash, a cancelled job, a restart) and is taken over.
# A named mutex makes "look, then create or take over" one step for the processes of the machine.
#
# OwnerProcessId replaces the search for Runner.Worker; ExcelProcessName replaces EXCEL. Both exist for the
# tests, which need neither a runner nor Excel.
$ErrorActionPreference = 'Stop'
$LockVersion = 1
$LockPath = Join-Path $LockDirectory 'excel.lock'
$MutexName = 'Global\ExcelRunnerLock.Guard'

function Get-StartStamp([System.Diagnostics.Process]$Process) {
    # Ticks, not a date text: ConvertFrom-Json of PowerShell 7 turns an ISO date text into a DateTime.
    return [string]$Process.StartTime.ToUniversalTime().Ticks
}

function Test-SameStart([string]$Recorded, [System.Diagnostics.Process]$Process) {
    # The same process, read twice, within two seconds: Windows gives one start time, Linux derives it
    # from the uptime and gives values a few milliseconds apart. A process id is not reused that fast.
    $ticks = [long]0
    if (-not [long]::TryParse($Recorded, [ref]$ticks)) { return $false }
    return [Math]::Abs($ticks - $Process.StartTime.ToUniversalTime().Ticks) -le 20000000
}

function Get-Owner {
    # The process the lock is tied to: the given one, or the Runner.Worker above this script.
    if ($OwnerProcessId -gt 0) {
        return Get-Process -Id $OwnerProcessId
    }
    $id = $PID
    for ($depth = 0; $depth -lt 12 -and $id -gt 0; $depth++) {
        $row = Get-CimInstance Win32_Process -Filter "ProcessId = $id"
        if ($null -eq $row) { break }
        if ($row.Name -ieq 'Runner.Worker.exe') { return Get-Process -Id $id }
        $id = [int]$row.ParentProcessId
    }
    throw 'No Runner.Worker above this process: run inside a job, or give -OwnerProcessId.'
}

function Read-Holder {
    # The lock's content, $null when there is no lock, or a holder with unreadable = $true.
    if (-not (Test-Path -LiteralPath $LockPath)) { return $null }
    try {
        $holder = Get-Content -LiteralPath $LockPath -Raw | ConvertFrom-Json
        if ($null -eq $holder -or $null -eq $holder.pid -or $null -eq $holder.started) { throw 'incomplete' }
        return $holder
    } catch {
        return [pscustomobject]@{ unreadable = $true }
    }
}

function Test-HolderAlive($Holder) {
    # FALSE when the holder's process is gone, or its id now belongs to a process started at another time.
    if ($Holder.unreadable) { return $false }
    $process = Get-Process -Id ([int]$Holder.pid) -ErrorAction SilentlyContinue
    if ($null -eq $process) { return $false }
    try { return Test-SameStart ([string]$Holder.started) $process } catch { return $true }
}

function Test-HolderIsOwner($Holder, [System.Diagnostics.Process]$Owner) {
    if ($null -eq $Holder -or $Holder.unreadable) { return $false }
    return ([int]$Holder.pid -eq $Owner.Id) -and (Test-SameStart ([string]$Holder.started) $Owner)
}

function Format-Holder($Holder) {
    if ($Holder.unreadable) { return 'an unreadable lock' }
    return ('{0} run {1} (process {2}, since {3})' -f $Holder.repository, $Holder.run_id, $Holder.pid, $Holder.taken)
}

function Invoke-Guarded([scriptblock]$Body) {
    # Run Body while holding the machine-wide mutex.
    $mutex = New-Object System.Threading.Mutex($false, $MutexName)
    $held = $false
    try {
        try { $held = $mutex.WaitOne([TimeSpan]::FromSeconds(60)) }
        catch [System.Threading.AbandonedMutexException] { $held = $true }
        if (-not $held) { throw 'The guard mutex of the Excel runner lock was not released within 60 seconds.' }
        return & $Body
    } finally {
        if ($held) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}

function Remove-OwnLock([System.Diagnostics.Process]$Owner) {
    return Invoke-Guarded {
        $holder = Read-Holder
        if ($null -eq $holder) { return 'absent' }
        if (-not (Test-HolderIsOwner $holder $Owner)) { return ('held by ' + (Format-Holder $holder)) }
        Remove-Item -LiteralPath $LockPath -Force
        return 'released'
    }
}

if ($Acquire -eq $Release) {
    Write-Output 'Give exactly one of -Acquire and -Release.'
    exit 2
}

if ($Release) {
    try {
        $state = Remove-OwnLock (Get-Owner)
        if ($state -eq 'released') { Write-Output 'Excel runner lock released.' }
        elseif ($state -eq 'absent') { Write-Output 'Excel runner lock: nothing to release.' }
        else { Write-Output ('Excel runner lock not released: it is ' + $state + '.') }
    } catch {
        Write-Output ('Excel runner lock not released: ' + $_.Exception.Message)
    }
    exit 0
}

try {
    $owner = Get-Owner
    $record = [ordered]@{
        version    = $LockVersion
        repository = [string]$env:GITHUB_REPOSITORY
        run_id     = [string]$env:GITHUB_RUN_ID
        job        = [string]$env:GITHUB_JOB
        pid        = $owner.Id
        started    = Get-StartStamp $owner
        taken      = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') + ' UTC'
    }
    if (-not (Test-Path -LiteralPath $LockDirectory)) {
        New-Item -ItemType Directory -Path $LockDirectory -Force | Out-Null
    }

    $deadline = (Get-Date).AddMinutes($WaitMinutes)
    $lastReport = ''
    while ($true) {
        $outcome = Invoke-Guarded {
            $holder = Read-Holder
            if ($null -ne $holder -and (Test-HolderIsOwner $holder $owner)) { return 'already held by this job' }
            if ($null -ne $holder -and (Test-HolderAlive $holder)) { return ('wait:' + (Format-Holder $holder)) }
            $note = 'taken'
            if ($null -ne $holder) {
                $note = 'taken over from ' + (Format-Holder $holder) + ', whose process is gone'
                Remove-Item -LiteralPath $LockPath -Force
            }
            $stream = [System.IO.File]::Open($LockPath, [System.IO.FileMode]::CreateNew,
                [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try {
                $bytes = [System.Text.Encoding]::UTF8.GetBytes(($record | ConvertTo-Json))
                $stream.Write($bytes, 0, $bytes.Length)
            } finally {
                $stream.Dispose()
            }
            return $note
        }
        if (-not $outcome.StartsWith('wait:')) {
            Write-Output ('Excel runner lock ' + $outcome + '.')
            break
        }
        if ((Get-Date) -ge $deadline) {
            Write-Output ("Excel runner lock not taken in $WaitMinutes minutes: held by " + $outcome.Substring(5) + '.')
            exit 1
        }
        if ($outcome -ne $lastReport) {
            Write-Output ('Waiting for the Excel runner lock: held by ' + $outcome.Substring(5) + '.')
            $lastReport = $outcome
        }
        Start-Sleep -Seconds $PollSeconds
    }

    # With the lock held, an Excel that is still open belongs to someone who did not take it.
    $deadline = (Get-Date).AddMinutes($ExcelWaitMinutes)
    $reported = $false
    while (@(Get-Process -Name $ExcelProcessName -ErrorAction SilentlyContinue).Count -gt 0) {
        if ((Get-Date) -ge $deadline) {
            Write-Output ("Excel is open on the runner and did not close in $ExcelWaitMinutes minutes. " +
                'The job does not close an Excel it did not start.')
            Write-Output ('Excel runner lock: ' + (Remove-OwnLock $owner) + '.')
            exit 1
        }
        if (-not $reported) {
            Write-Output 'Excel is open on the runner; waiting for it to close.'
            $reported = $true
        }
        Start-Sleep -Seconds $PollSeconds
    }
    exit 0
} catch {
    Write-Output ('Excel runner lock failed: ' + $_.Exception.Message)
    exit 1
}
