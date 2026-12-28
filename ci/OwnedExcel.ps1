# Ends the Excel process that a script started, and only that one (#604).
#
# Dot-source it, take the process id right after New-Object -ComObject Excel.Application, and close
# with Close-OwnedExcel in the script's finally block:
#
#     . (Join-Path $PSScriptRoot 'OwnedExcel.ps1')
#     $excel = New-Object -ComObject Excel.Application
#     $excelProcessId = Get-OwnedExcelProcessId $excel
#     ...
#     } finally { Close-OwnedExcel -Excel $excel -Book $book -ProcessId $excelProcessId -Script 'Test-X' }
#
# Quit() returning does not mean the process ends: while the script still holds references to Excel
# objects (sheets, ranges, enumerators) the process stays alive, and a Close that throws in a finally
# block used to skip Quit() altogether. Close-OwnedExcel closes the workbook and quits Excel each in its
# own try, releases the two references, collects the runtime's remaining wrappers, and waits for the
# owned process to end. If it is still running after WaitSeconds, it says so in the log, with the
# script's name, and stops that process by id; only a process that survives the stop raises a warning.
# An Excel the script did not start is never touched. Messages go to the host, never to the pipeline,
# so a function that closes Excel does not return them.
if (-not ('OwnedExcelNative' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class OwnedExcelNative {
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
}
'@
}

function Get-OwnedExcelProcessId($Excel) {
    $processId = [uint32]0
    try { [void][OwnedExcelNative]::GetWindowThreadProcessId([IntPtr][long]$Excel.Hwnd, [ref]$processId) } catch { }
    if ($processId -eq 0) { return $null }
    return [int]$processId
}

function Close-OwnedExcel {
    param($Excel, $Book, $ProcessId, [string]$Script = 'script', [int]$WaitSeconds = 5)
    if ($null -ne $Excel) { try { $Excel.DisplayAlerts = $false } catch { } }
    if ($null -ne $Book) {
        try { $Book.Close($false) } catch { Write-Host "${Script}: the workbook did not close: $($_.Exception.Message)" }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Book) } catch { }
    }
    if ($null -ne $Excel) {
        try { $Excel.Quit() } catch { Write-Host "${Script}: Excel did not quit: $($_.Exception.Message)" }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Excel) } catch { }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    if ($null -eq $ProcessId) { return }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while ($watch.Elapsed.TotalSeconds -lt $WaitSeconds) {
        if ($null -eq (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) {
            Write-Host ("${Script}: the owned Excel process $ProcessId ended {0:N1} s after Quit." -f $watch.Elapsed.TotalSeconds)
            return
        }
        Start-Sleep -Milliseconds 250
    }
    $left = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($null -eq $left) { return }
    $window = 'no window'
    try { if ($left.MainWindowHandle -ne [IntPtr]::Zero) { $window = 'window "' + $left.MainWindowTitle + '"' } } catch { }
    Write-Host "${Script}: the owned Excel process $ProcessId ($window) was still running $WaitSeconds s after Quit; stopping it."
    Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 1
    if ($null -ne (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) {
        Write-Host "::warning::${Script}: the owned Excel process $ProcessId could not be stopped."
    }
}
