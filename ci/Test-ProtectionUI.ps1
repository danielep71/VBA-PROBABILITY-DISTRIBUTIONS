param([Parameter(Mandatory=$true)][string]$PackageDirectory)
# The protection of the delivered demo workbook, as a user meets it (#600). On each of the eight thematic sheets,
# in a read-only copy that is never saved:
#   1. Macros disabled, in a fresh Excel instance: the file's own protection, without the user-interface-only mode
#      that only Workbook_Open adds, so an automation write is judged as a user's. An input accepts a value;
#      writing, clearing, deleting and pasting over a formula are refused; the formula is unchanged.
#   2. Macros enabled, through the native interface of the owned Excel window: a key typed or Delete pressed on a
#      formula, and the Ribbon's Paste over it, are refused with Excel's protected-sheet message or a disabled
#      command; the formula and the input are unchanged, the sheet recalculates and stays protected for the user
#      interface only. If posted keys do not reach the grid, the key refusals are recorded as not run.
#   3. The Probabilities grid grows and shrinks under protection, with its chart.
# Keys are posted to the grid window of the owned Excel process and dialogs are answered through Windows UI
# Automation in that process; nothing is sent to the foreground desktop.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class ProtectionUiNative {
    public delegate bool ChildProc(IntPtr window, IntPtr data);
    [DllImport("user32.dll")]
    public static extern bool EnumChildWindows(IntPtr parent, ChildProc callback, IntPtr data);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern int GetClassName(IntPtr window, System.Text.StringBuilder name, int size);
    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
    // Every window below this one, at any depth, as "handle:class".
    public static string[] Descendants(IntPtr parent) {
        var found = new System.Collections.Generic.List<string>();
        EnumChildWindows(parent, (window, data) => {
            var name = new System.Text.StringBuilder(256);
            GetClassName(window, name, name.Capacity);
            found.Add(window.ToInt64() + ":" + name);
            return true;
        }, IntPtr.Zero);
        return found.ToArray();
    }
}
// While Excel is busy or a cell is being edited it rejects automation calls (RPC_E_CALL_REJECTED); this filter
// retries a rejected call for up to ten seconds instead of failing it at once.
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IProtectionUiMessageFilter {
    [PreserveSig] int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int rejectType);
    [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
}
public class ProtectionUiMessageFilter : IProtectionUiMessageFilter {
    [DllImport("ole32.dll")]
    private static extern int CoRegisterMessageFilter(IProtectionUiMessageFilter filter, out IProtectionUiMessageFilter old);
    public static void Register() { IProtectionUiMessageFilter old; CoRegisterMessageFilter(new ProtectionUiMessageFilter(), out old); }
    public static void Revoke() { IProtectionUiMessageFilter old; CoRegisterMessageFilter(null, out old); }
    public int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info) { return 0; }
    // Milliseconds a rejected call is retried; zero lets a probe see the rejection at once.
    public static int RetryFor = 10000;
    public int RetryRejectedCall(IntPtr callee, int tick, int rejectType) { return (rejectType == 2 && tick < RetryFor) ? 250 : -1; }
    public int MessagePending(IntPtr callee, int tick, int pendingType) { return 2; }
}
'@
[ProtectionUiMessageFilter]::Register()
$directory = (Resolve-Path $PackageDirectory).Path
$path = Join-Path $directory 'Probability-Distributions-Demo.xlsm'
$report = [ordered]@{ status = 'FAIL'; sha256 = (Get-FileHash $path -Algorithm SHA256).Hash }
$excel = $null
$book = $null
$dialogJob = $null
$window = $null
$excelProcessId = $null

$plans = @(Get-ChildItem -LiteralPath $directory -Filter '*-plan.json' | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json } |
    Where-Object { $null -ne $_.PSObject.Properties['layout'] -and $null -ne $_.layout.PSObject.Properties['inputs'] })
if ($plans.Count -ne 8) { throw "Expected eight sheet plans with inputs, found $($plans.Count)" }

function Wait-Ready {
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { return } } catch { }; Start-Sleep -Milliseconds 250 }
    throw 'Excel did not become ready'
}

# Excel rejects automation calls while a cell is being edited; Ready alone does not always report it, so a
# probe read of the active cell, not retried, decides.
function Test-EditMode {
    [ProtectionUiMessageFilter]::RetryFor = 0
    try {
        if (-not $excel.Ready) { return $true }
        $null = $excel.ActiveCell.Formula2
        return $false
    } catch { return $true } finally { [ProtectionUiMessageFilter]::RetryFor = 10000 }
}

# The first locked formula cell of a sheet, and the anchor of a spilled range if there is one. SpecialCells is not
# used: it fails on a protected sheet.
function Find-Formulas($Sheet) {
    $found = @{ cell = $null; spill = $null }
    $used = $Sheet.UsedRange
    $texts = $used.Formula2
    $rows = $texts.GetLength(0)
    $columns = $texts.GetLength(1)
    $count = 0
    for ($row = 1; $row -le $rows -and $null -eq $found.spill; $row++) {
        for ($column = 1; $column -le $columns; $column++) {
            if (-not ([string]$texts[$row, $column]).StartsWith('=')) { continue }
            $cell = $used.Cells.Item($row, $column)
            if (-not $cell.HasFormula -or -not $cell.Locked) { continue }
            if ($null -eq $found.cell) { $found.cell = $cell }
            if ($cell.HasSpill -and [int]$cell.SpillingToRange.Rows.Count -gt 1) { $found.spill = $cell; break }
            if (++$count -gt 400) { break }
        }
        if ($count -gt 400) { break }
    }
    if ($null -eq $found.cell) { throw "$($Sheet.Name) has no locked formula" }
    return $found
}

# Run an action that the protection must refuse: it must throw, and leave the cell's formula as it was.
function Assert-Refused([string]$What, $Cell, [scriptblock]$Action) {
    $before = [string]$Cell.Formula2
    $refused = $false
    try { & $Action } catch { $refused = $true }
    if (-not $refused) { throw "$What was accepted" }
    if ([string]$Cell.Formula2 -ne $before) { throw "$What changed the formula $before to $($Cell.Formula2)" }
}

# The grid window (class EXCEL7) of the workbook, at any depth below the frame of its window or of Excel.
function Grid-Handle {
    $frames = @()
    try { $frames += [long]$book.Windows.Item(1).Hwnd } catch { }
    $frames += [long]$excel.Hwnd
    $classes = @()
    foreach ($frame in $frames) {
        foreach ($child in [ProtectionUiNative]::Descendants([IntPtr]$frame)) {
            $handle, $class = $child.Split(':', 2)
            if ($class -eq 'EXCEL7') { return [IntPtr][long]$handle }
            $classes += $class
        }
    }
    $report.window_classes = @($classes | Select-Object -Unique)
    throw 'The Excel grid window was not found'
}

# Post a key to the grid window of the owned Excel process: a key press, and with -Character also the
# character Excel would have translated it to.
function Send-GridKey([int]$VirtualKey, [int]$Character = 0) {
    $grid = Grid-Handle
    [void][ProtectionUiNative]::PostMessage($grid, 0x0100, [IntPtr]$VirtualKey, [IntPtr]1)
    if ($Character -ne 0) { [void][ProtectionUiNative]::PostMessage($grid, 0x0102, [IntPtr]$Character, [IntPtr]1) }
    [void][ProtectionUiNative]::PostMessage($grid, 0x0101, [IntPtr]$VirtualKey, [IntPtr]([int64]0xC0000001))
}

# A worker that waits for a window of the owned Excel process whose text names a protected sheet, presses its
# OK button and returns the text. It never sends keystrokes to the foreground desktop.
function Start-ProtectedWorker {
    return Start-Job -ArgumentList $excelProcessId, ([long]$excel.Hwnd) -ScriptBlock {
        param($OwnedProcessId, $MainWindowHandle)
        $ErrorActionPreference = 'Stop'
        Add-Type -AssemblyName UIAutomationClient
        Add-Type -AssemblyName UIAutomationTypes
        Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class ProtectedDialogNative {
    [DllImport("user32.dll")]
    public static extern IntPtr GetDlgItem(IntPtr parent, int id);
    [DllImport("user32.dll", SetLastError=true)]
    public static extern IntPtr SendMessageTimeout(IntPtr window, uint message,
        UIntPtr wParam, IntPtr lParam, uint flags, uint timeout, out UIntPtr result);
}
'@
        $owned = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$OwnedProcessId)
        $windows = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::Window)
        $deadline = [DateTime]::UtcNow.AddSeconds(25)
        do {
            $candidates = @()
            foreach ($root in [Windows.Automation.AutomationElement]::RootElement.FindAll([Windows.Automation.TreeScope]::Children, $owned)) {
                $candidates += $root
                foreach ($inner in $root.FindAll([Windows.Automation.TreeScope]::Descendants, $windows)) { $candidates += $inner }
            }
            foreach ($candidate in $candidates) {
                # The main window and the workbook area hold the grid, not a message.
                if ([long]$candidate.Current.NativeWindowHandle -eq [long]$MainWindowHandle -or
                    $candidate.Current.ClassName -in @('XLDESK', 'EXCEL7')) { continue }
                $text = $null
                foreach ($item in $candidate.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)) {
                    $name = [string]$item.Current.Name
                    if ($name -match 'protected sheet') { $text = $name; break }
                }
                if ($null -eq $text) { continue }
                $ok = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, 'OK')
                $button = $candidate.FindFirst([Windows.Automation.TreeScope]::Descendants, $ok)
                $invoke = $null
                if ($null -ne $button -and $button.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern, [ref]$invoke)) {
                    $invoke.Invoke()
                    return $text
                }
                foreach ($buttonId in @(1, 2)) {
                    $handle = [ProtectedDialogNative]::GetDlgItem([IntPtr]$candidate.Current.NativeWindowHandle, $buttonId)
                    if ($handle -eq [IntPtr]::Zero) { continue }
                    $result = [UIntPtr]::Zero
                    $sent = [ProtectedDialogNative]::SendMessageTimeout($handle, 0xF5, [UIntPtr]::Zero, [IntPtr]::Zero, 2, 5000, [ref]$result)
                    if ($sent -eq [IntPtr]::Zero) { throw 'The dialog button did not respond' }
                    return $text
                }
                throw 'The protected-sheet message has no OK button'
            }
            Start-Sleep -Milliseconds 100
        } while ([DateTime]::UtcNow -lt $deadline)
        $seen = @($candidates | ForEach-Object { "$($_.Current.ClassName)|$($_.Current.Name)" } | Select-Object -Unique -First 20)
        throw "No protected-sheet message was observed; windows of the owned process: $($seen -join '; ')"
    }
}

function Complete-Worker($Job) {
    $completed = Wait-Job $Job -Timeout 40
    if ($null -eq $completed -or $Job.State -ne 'Completed') {
        $report.dialog_worker_errors = @($Job.ChildJobs[0].Error | ForEach-Object { $_.Exception.Message }) +
            @($Job.ChildJobs[0].JobStateInfo.Reason | Where-Object { $null -ne $_ } | ForEach-Object { $_.Message })
        throw 'The protected-sheet message was not shown'
    }
    $text = [string](Receive-Job $Job -ErrorAction Stop)
    Remove-Job $Job
    return $text
}

function Wait-NotEditing([string]$What) {
    for ($wait = 0; $wait -lt 40; $wait++) { if (-not (Test-EditMode)) { return }; Start-Sleep -Milliseconds 250 }
    throw "$What left Excel editing a cell"
}

# A visible control of the Ribbon, by name: an element inside the workbook area (XLDESK), such as the tab of the
# Home sheet, is not one.
function Find-Control([string]$Name, [string]$Type = '') {
    $condition = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, $Name)
    $walker = [Windows.Automation.TreeWalker]::ControlViewWalker
    foreach ($item in $window.FindAll([Windows.Automation.TreeScope]::Descendants, $condition)) {
        if ($item.Current.IsOffscreen) { continue }
        if ($Type -and $item.Current.ControlType.ProgrammaticName -ne $Type) { continue }
        $inside = $false
        $parent = $walker.GetParent($item)
        while ($null -ne $parent -and -not $inside) {
            if ($parent.Current.ClassName -eq 'XLDESK') { $inside = $true }
            $parent = $walker.GetParent($parent)
        }
        if (-not $inside) { return $item }
    }
    throw "Visible Ribbon control not found in the owned Excel window: $Name"
}

function Select-Tab([string]$Name) {
    $tab = Find-Control $Name 'ControlType.TabItem'
    $pattern = $null
    if ($tab.TryGetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern, [ref]$pattern)) { $pattern.Select() }
    else { $tab.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke() }
    Start-Sleep -Milliseconds 300
}

# The element of a control that runs its command: of a split button, its first button part (the command, not the
# arrow that opens the menu of paste options); otherwise the control itself.
function Get-Invoke($Control) {
    $invoke = $null
    $button = [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::Button)
    $parts = @($Control.FindAll([Windows.Automation.TreeScope]::Children, $button))
    $report.paste_control = "$($Control.Current.ControlType.ProgrammaticName); parts: $(@($parts | ForEach-Object { $_.Current.Name }) -join ', ')"
    foreach ($part in $parts) {
        if ($part.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern, [ref]$invoke)) { return $invoke }
    }
    if ($Control.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern, [ref]$invoke)) { return $invoke }
    return $null
}

try {
    # 1. The saved protection, macros disabled.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($path, 0, $true)
    Wait-Ready
    $report.excel_version = $excel.Version
    $report.excel_build = $excel.Build
    $saved = [ordered]@{}
    foreach ($plan in $plans) {
        $sheet = $book.Worksheets.Item([string]$plan.sheet)
        if (-not $sheet.ProtectContents -or $sheet.ProtectionMode) { throw "$($sheet.Name) does not open with the saved protection alone" }
        $entry = $sheet.Range([string]$plan.layout.inputs).Cells.Item(1, 1)
        $entry.Formula2 = [string]$entry.Formula2
        $formulas = Find-Formulas $sheet
        $cell = $formulas.cell
        Assert-Refused "$($sheet.Name): a value typed over $($cell.Address(0, 0))" $cell { $cell.Value2 = 0.0 }
        Assert-Refused "$($sheet.Name): a formula typed over $($cell.Address(0, 0))" $cell { $cell.Formula2 = '=1' }
        Assert-Refused "$($sheet.Name): clearing $($cell.Address(0, 0))" $cell { [void]$cell.ClearContents() }
        Assert-Refused "$($sheet.Name): deleting $($cell.Address(0, 0))" $cell { [void]$cell.Delete(-4162) }
        Assert-Refused "$($sheet.Name): pasting an input over $($cell.Address(0, 0))" $cell { [void]$entry.Copy($cell) }
        $result = [ordered]@{ input = $entry.Address(0, 0); formula = $cell.Address(0, 0) }
        if ($null -ne $formulas.spill) {
            $child = $formulas.spill.Offset(1, 0)
            Assert-Refused "$($sheet.Name): pasting over the spilled $($child.Address(0, 0))" $formulas.spill { [void]$entry.Copy($child) }
            $result.spill = $formulas.spill.Address(0, 0)
        }
        if (-not $sheet.ProtectContents) { throw "$($sheet.Name) lost its protection" }
        $saved[[string]$plan.sheet] = $result
    }
    $report.saved_protection_refusals = $saved
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    $book = $null
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $excel = $null

    # 2. The native interface, macros enabled.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $true
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($path, 0, $true)
    Wait-Ready
    $excel.WindowState = -4137
    $window = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$excel.Hwnd)
    $excelProcessId = $window.Current.ProcessId
    $report.scope = 'Saved protection with macros disabled; keys posted to the grid window and the Ribbon Paste through Windows UI Automation, in an owned Excel process, with macros enabled; no global keyboard or mouse input.'
    $native = [ordered]@{}
    $keyMethod = $null
    foreach ($plan in $plans) {
        $sheet = $book.Worksheets.Item([string]$plan.sheet)
        $sheet.Activate()
        if (-not ($sheet.ProtectContents -and $sheet.ProtectionMode)) { throw "$($sheet.Name) is not protected for the user interface only" }
        $entry = $sheet.Range([string]$plan.layout.inputs).Cells.Item(1, 1)
        $entryBefore = [string]$entry.Formula2
        $entryAddress = $entry.Address(0, 0)
        $cell = (Find-Formulas $sheet).cell
        $formulaBefore = [string]$cell.Formula2
        $charts = [int]$sheet.ChartObjects().Count
        try { $window.SetFocus() } catch { }

        # A key typed on a formula, and Delete pressed on it, posted to the grid window: Excel's protected-sheet
        # message, answered by the worker, shows both that the key reached Excel and that it was refused. Excel
        # ends a cell edit to serve an automation call, so an input is not used as a control: it would be changed.
        # When no message is observed on the first sheet, keys posted to a window that is not in the foreground
        # do not reach the grid on this runner; the typed-key and Delete refusals are then recorded as not run,
        # left to the desktop acceptance, and the Ribbon's Paste below still runs on every sheet.
        $sheetName = [string]$sheet.Name
        $result = [ordered]@{}
        foreach ($attempt in @(@('typed', 0x31), @('delete', 0x2E))) {
            if ($keyMethod -eq 'none') { $result[$attempt[0]] = 'not run'; continue }
            $report.step = "${sheetName}: $($attempt[0]) on $($cell.Address(0, 0))"
            [void]$cell.Select()
            $dialogJob = Start-ProtectedWorker
            Start-Sleep -Milliseconds 300
            Send-GridKey $attempt[1]
            $completed = Wait-Job $dialogJob -Timeout 40
            if ($null -ne $completed -and $dialogJob.State -eq 'Completed') {
                $result[$attempt[0]] = [string](Receive-Job $dialogJob -ErrorAction Stop)
                $keyMethod = 'posted key'
            } else {
                $report.dialog_worker_errors = @($dialogJob.ChildJobs[0].Error | ForEach-Object { $_.Exception.Message })
                if ($null -ne $keyMethod) { throw "${sheetName}: $($attempt[0]) on $($cell.Address(0, 0)) showed no protected-sheet message" }
                $keyMethod = 'none'
                $result[$attempt[0]] = 'not run'
            }
            Stop-Job $dialogJob -ErrorAction SilentlyContinue
            Remove-Job $dialogJob -Force
            $dialogJob = $null
            Wait-NotEditing "${sheetName}: $($attempt[0]) on $($cell.Address(0, 0))"
            if ([string]$cell.Formula2 -ne $formulaBefore) { throw "${sheetName}: $($attempt[0]) changed the formula of $($cell.Address(0, 0))" }
            if ([string]$entry.Formula2 -ne $entryBefore) { throw "${sheetName}: $($attempt[0]) changed the input" }
        }

        $native[$sheetName] = $result
        $report.native_refusals = $native

        # The Ribbon's Paste over a formula: a disabled command or the protected-sheet message. The Invoke runs in
        # a second runspace, because it does not return while Excel shows the message the worker answers.
        $report.step = "$($sheet.Name): Paste over $($cell.Address(0, 0))"
        [void]$entry.Copy()
        [void]$cell.Select()
        Select-Tab 'Home'
        $paste = Find-Control 'Paste'
        if (-not $paste.Current.IsEnabled) {
            $result.paste = 'disabled'
        } else {
            $invoke = Get-Invoke $paste
            if ($null -eq $invoke) { throw "$($sheet.Name): the Paste control cannot be invoked" }
            $dialogJob = Start-ProtectedWorker
            Start-Sleep -Seconds 2
            $pasteRun = [PowerShell]::Create().AddScript({ param($Pattern) $Pattern.Invoke() }).AddArgument($invoke)
            $pasteAsync = $pasteRun.BeginInvoke()
            try {
                $result.paste = Complete-Worker $dialogJob
                $dialogJob = $null
                if (-not $pasteAsync.AsyncWaitHandle.WaitOne(30000)) { throw "${sheetName}: Paste did not return after the message was answered" }
            } finally {
                if ($pasteAsync.IsCompleted) { $pasteRun.Dispose() } else { [void]$pasteRun.BeginStop($null, $null) }
            }
        }
        Wait-Ready
        # Late bound: the typed property accepts only xlCopy or xlCut, not False, which ends the copy mode.
        [void][System.__ComObject].InvokeMember('CutCopyMode', [Reflection.BindingFlags]::SetProperty, $null, $excel, @($false))
        if ([string]$cell.Formula2 -ne $formulaBefore) { throw "$($sheet.Name): Paste changed the formula of $($cell.Address(0, 0))" }
        if ([string]$entry.Formula2 -ne $entryBefore) { throw "$($sheet.Name): the refusals changed the input" }

        # The sheet still recalculates, keeps its charts and stays protected for the user interface only.
        $excel.Calculate()
        if ([int]$sheet.ChartObjects().Count -ne $charts) { throw "$($sheet.Name) lost a chart" }
        if (-not ($sheet.ProtectContents -and $sheet.ProtectionMode)) { throw "$($sheet.Name) lost its protection" }
        $native[[string]$plan.sheet] = $result
    }
    $report.key_method = $keyMethod
    if ($keyMethod -eq 'none') { $report.key_refusals = 'not run: keys posted to the grid did not reach Excel; left to the desktop acceptance' }
    $report.native_refusals = $native

    # 3. The Probabilities grid grows and shrinks under protection, and its chart follows.
    $report.step = 'Probabilities: the grid grows and shrinks'
    $sheet = $book.Worksheets.Item('Probabilities')
    $sheet.Activate()
    $excel.EnableEvents = $true
    $sheet.Range('D6').Value2 = 'Binomial'
    Wait-Ready
    $rows = [ordered]@{}
    foreach ($trials in @(10.0, 80.0, 20.0)) {
        $sheet.Range('D7').Value2 = $trials
        $excel.Calculate()
        $grid = $sheet.Range('F20').SpillingToRange
        if ($null -eq $grid) { throw "Binomial n=$trials does not spill the grid" }
        $count = [int]$grid.Rows.Count
        foreach ($column in @('G', 'H', 'I')) {
            $spill = $sheet.Range($column + '20').SpillingToRange
            if ($null -eq $spill -or [int]$spill.Rows.Count -ne $count) { throw "Binomial n=${trials}: column $column does not spill over the grid" }
        }
        $points = @($sheet.ChartObjects(1).Chart.SeriesCollection(1).Values).Count
        if ($points -ne $count) { throw "Binomial n=${trials}: the chart has $points points for $count rows" }
        $rows[[string]$trials] = $count
    }
    if (-not ($rows['80'] -gt $rows['10'] -and $rows['20'] -lt $rows['80'])) { throw "The grid did not grow and shrink: $($rows | ConvertTo-Json -Compress)" }
    if (-not ($sheet.ProtectContents -and $sheet.ProtectionMode)) { throw 'Probabilities lost its protection when the grid changed' }
    $report.spill_rows = $rows
    $report.spill_under_protection = 'PASS'
    if ((Get-FileHash $path -Algorithm SHA256).Hash -ne $report.sha256) { throw 'The delivered workbook changed' }
    $report.status = 'PASS'
} catch {
    $report.error = $_.Exception.Message
    $report.position = $_.InvocationInfo.PositionMessage
    throw
} finally {
    # The report first: closing an Excel left editing a cell or showing a message can itself fail.
    $report | ConvertTo-Json -Depth 6 | Set-Content -Encoding UTF8 (Join-Path $directory 'protection-ui-report.json')
    $report | ConvertTo-Json -Depth 6 | Write-Output
    if ($null -ne $dialogJob) { Stop-Job $dialogJob; Remove-Job $dialogJob }
    $ownedId = $excelProcessId
    if ($null -ne $excel) { try { $excel.DisplayAlerts = $false } catch { } }
    if ($null -ne $book) {
        try { $book.Close($false) } catch {
            try { Send-GridKey 0x1B; Start-Sleep -Milliseconds 500; $book.Close($false) } catch { Write-Warning "The workbook did not close: $($_.Exception.Message)" }
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { Write-Warning "Excel did not quit: $($_.Exception.Message)" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    # The Excel process this script started, if it is still running, is never left behind on the runner.
    if ($null -ne $ownedId) {
        Start-Sleep -Seconds 3
        $left = Get-Process -Id $ownedId -ErrorAction SilentlyContinue
        if ($null -ne $left) { Write-Warning "Stopping the owned Excel process $ownedId"; Stop-Process -Id $ownedId -Force }
    }
    [ProtectionUiMessageFilter]::Revoke()
}
