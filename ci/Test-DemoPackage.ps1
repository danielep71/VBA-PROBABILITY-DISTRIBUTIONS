param(
    [Parameter(Mandatory=$true)][string]$PackageDirectory,
    [ValidateSet('Com', 'NativeUI')][string]$SaveMode = 'NativeUI'
)
. (Join-Path $PSScriptRoot 'OwnedExcel.ps1')
$ErrorActionPreference = 'Stop'
$directory = (Resolve-Path $PackageDirectory).Path
$path = Join-Path $directory 'Probability-Distributions-Demo.xlsm'
$copy = Join-Path $directory 'Excel-roundtrip.xlsm'
# #262: the save checks run on a copy, so the delivered file stays the one every report names.
$work = Join-Path $directory 'Excel-save-test.xlsm'
Copy-Item -LiteralPath $path -Destination $work -Force
$report = @{ status = 'FAIL'; workbook = $path; sha256 = (Get-FileHash $path -Algorithm SHA256).Hash }
$excel = $null
$book = $null
$other = $null
function Test-HomeLinks($Workbook, $Application) {
    $homeSheet = $Workbook.Worksheets.Item('Home')
    $count = 0
    foreach ($link in $homeSheet.Hyperlinks) {
        # msoHyperlinkRange: the Home table, excluding drawing hyperlinks.
        if ($link.Type -ne 0) { continue }
        if ($link.Address) { throw 'Home contains an unexpected external hyperlink' }
        $expected = $Workbook.Names.Item($link.SubAddress).RefersToRange.Worksheet.CodeName
        $Workbook.Activate()
        $homeSheet.Activate()
        $link.Follow()
        if ($Application.ActiveWorkbook.FullName -ne $Workbook.FullName -or
            $Application.ActiveSheet.CodeName -ne $expected) {
            throw "Home hyperlink reached the wrong workbook or sheet: $($link.SubAddress)"
        }
        $count++
    }
    if ($count -ne 9) { throw "Expected nine Home links, observed $count" }
    return $count
}
try {
    $excel = New-Object -ComObject Excel.Application
    $excelProcessId = Get-OwnedExcelProcessId $excel
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $report.excel_version = $excel.Version
    $report.excel_build = $excel.Build
    # Read the executable PE machine field, not the PowerShell process bitness.
    $reader = [IO.BinaryReader]::new([IO.File]::OpenRead((Join-Path $excel.Path 'EXCEL.EXE')))
    try {
        $reader.BaseStream.Position = 0x3c
        $peOffset = $reader.ReadInt32()
        $reader.BaseStream.Position = $peOffset
        if ($reader.ReadUInt32() -ne 0x4550) { throw 'Invalid Excel PE signature' }
        $machine = $reader.ReadUInt16()
        $report.excel_architecture = switch ($machine) {
            0x8664 { 'x64' }
            0x014c { 'x86' }
            0xaa64 { 'ARM64' }
            default { throw "Unrecognized Excel machine type: $machine" }
        }
    } finally { $reader.Dispose() }
    # Normal open only: never request Excel's repair/extract-data modes.
    $book = $excel.Workbooks.Open($work, 0, $false)
    # Excel may still be loading or calculating the sheets after the workbook opens: a COM call is rejected until it is ready.
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    if ($book.Worksheets.Count -ne 10) { throw 'Expected ten worksheets' }
    if ($book.HasVBProject -ne $true) { throw 'VBA project missing' }
    $report.open = 'PASS'
    # #600: the file itself is protected, read with macros disabled before anything changes it.
    if (-not $book.ProtectStructure) { throw 'The saved workbook structure is not protected' }
    foreach ($sheet in $book.Worksheets) {
        if (-not ($sheet.ProtectContents -and $sheet.ProtectDrawingObjects -and $sheet.ProtectScenarios)) {
            throw "The saved sheet $($sheet.Name) is not protected as the policy says"
        }
    }
    $report.saved_protection = 'PASS'
    $book.SaveCopyAs($copy)
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    $book = $null
    $book = $excel.Workbooks.Open($copy, 0, $true)
    # Excel may still be loading or calculating the sheets after the workbook opens: a COM call is rejected until it is ready.
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    if ($book.Worksheets.Count -ne 10) { throw 'Round-trip lost worksheets' }
    if ($book.HasVBProject -ne $true) { throw 'Round-trip lost VBA project' }
    $report.roundtrip = 'PASS'
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    $book = $null
    # Do not reuse a VBA project first loaded with macros forcibly disabled.
    Close-OwnedExcel -Excel $excel -ProcessId $excelProcessId -Script 'Test-DemoPackage'
    $excel = New-Object -ComObject Excel.Application
    $excelProcessId = Get-OwnedExcelProcessId $excel
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    # Macro execution is confined to this owned Excel process; Trust Center is unchanged.
    $excel.Visible = ($SaveMode -eq 'NativeUI')
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($work, 0, $false)
    # Excel may still be loading or calculating the sheets after the workbook opens: a COM call is rejected until it is ready.
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    # #600: Workbook_Open restored the user-interface-only mode, which the file does not keep.
    foreach ($sheet in $book.Worksheets) {
        if (-not $sheet.ProtectContents) { throw "$($sheet.Name) is not protected after a macro-enabled open" }
        if (-not $sheet.ProtectionMode) { throw "$($sheet.Name) is not protected for the user interface only after Workbook_Open" }
    }
    $report.macro_enabled_protection = 'PASS'
    $prefix = "'" + $book.Name + "'!"
    $value = $excel.Run($prefix + 'K_STATS_NormalStandard_Cumulative', 0.0)
    if ([Math]::Abs([double]$value - 0.5) -gt 1e-15) { throw 'Embedded VBA smoke result differs from 0.5' }
    $report.embedded_vba = 'PASS'
    # Home and README as Evolve-Home.ps1 writes them in the demo workbook (not in the shell that
    # build_demo.py makes, which has no home-plan.json): the build record of this package, every field filled.
    if (Test-Path (Join-Path $directory 'home-plan.json')) {
        $manifest = Get-Content (Join-Path $directory 'manifest.json') -Raw | ConvertFrom-Json
        $readme = $book.Worksheets.Item('README')
        $commitRow = $excel.WorksheetFunction.Match('Source commit', $readme.Range('C1:C60'), 0)
        if ([string]$readme.Range('D' + $commitRow).Value2 -ne [string]$manifest.commit) { throw 'README does not give the source commit of this package' }
        foreach ($name in @('Home', 'README')) {
            foreach ($cell in $book.Worksheets.Item($name).UsedRange.Cells) {
                if ([string]$cell.Value2 -match '\{(version|commit|excel)\}') { throw "An unfilled field remains in $name" }
            }
        }
        if ([string]$book.Worksheets.Item('Home').Range('C5').Value2 -ne 'What this workbook shows') { throw 'Home is not the planned page' }
        $report.home_and_readme = 'PASS'
    }
    $sheetMap = Get-Content (Join-Path $PSScriptRoot '..\examples\demo\sheets.json') -Raw | ConvertFrom-Json
    foreach ($section in $sheetMap.sections) {
        foreach ($entry in $section.sheets) {
            $control = 'pdGo' + $entry.code.Substring(2)
            $actual = $excel.Run($prefix + 'RibbonSheet', $control)
            if ($actual -ne $entry.code) { throw "Wrong Ribbon mapping: $control" }
            $target = $book.Names.Item('nav_' + $entry.code).RefersToRange
            if ($target.Worksheet.CodeName -ne $entry.code) { throw "Wrong navigation name: $control" }
        }
    }
    # COM marshals VBA vbNullString as $null, rather than an empty .NET string.
    $unknownTarget = $excel.Run($prefix + 'RibbonSheet', 'unknown-control')
    if (-not [string]::IsNullOrEmpty([string]$unknownTarget)) { throw "Unknown control has a destination: $unknownTarget" }
    $report.navigation_targets = 'PASS'
    $other = $excel.Workbooks.Add()
    $other.Worksheets.Item(1).Range('A1').Value2 = 'isolation sentinel'
    $other.Activate()
    $savedScreen = $excel.ScreenUpdating
    $savedFlag = $book.Saved
    $excel.Run($prefix + 'ShowNavigationBar', $false)
    foreach ($sheet in $book.Worksheets) {
        if (-not $sheet.Columns.Item(1).Hidden) { throw "Navigation column still visible: $($sheet.Name)" }
        foreach ($name in @('NavBarTop','NavBar')) {
            if ($sheet.Shapes.Item($name).Visible -ne 0) { throw "Navigation shape still visible: $name" }
        }
        if (-not ($sheet.ProtectContents -and $sheet.ProtectionMode)) { throw "Navigation toggle removed the protection of $($sheet.Name)" }
    }
    if ($excel.ScreenUpdating -ne $savedScreen -or $book.Saved -ne $savedFlag) { throw 'Navigation toggle leaked state' }
    if ($other.Worksheets.Item(1).Columns.Item(1).Hidden) { throw 'Navigation toggle changed another workbook' }
    if ($other.Worksheets.Item(1).Range('A1').Value2 -ne 'isolation sentinel') { throw 'Other workbook changed' }
    $report.hide_and_isolation = 'PASS'
    $excel.Run($prefix + 'RecalculateWorkbook')
    $report.events_enabled = $excel.EnableEvents
    $report.workbook_codename = $book.CodeName
    try {
        $report.vba_references = @($book.VBProject.References | ForEach-Object { $_.Name + ':' + $_.Guid })
        $component = $book.VBProject.VBComponents.Item('ThisWorkbook')
        $report.workbook_module_type = $component.Type
        $report.workbook_module_source = $component.CodeModule.Lines(1, $component.CodeModule.CountOfLines)
    } catch {
        $report.project_inspection = $_.Exception.Message
    }
    $excel.Run($prefix + 'NavigationBarBeforeSave')
    if ($book.Worksheets.Item(1).Columns.Item(1).Hidden) { throw 'Before-save helper did not show the navigation' }
    $excel.Run($prefix + 'NavigationBarAfterSave')
    if (-not $book.Worksheets.Item(1).Columns.Item(1).Hidden) { throw 'After-save helper did not restore session state' }
    $report.save_helpers = 'PASS'
    # Require an actual save even when the session-only toggle preserved Saved.
    $book.Saved = $false
    $book.Activate()
    $report.save_mode = $SaveMode
    if ($SaveMode -eq 'NativeUI') {
        if (-not $excel.CommandBars.GetEnabledMso('FileSave')) { throw 'Native FileSave is not available' }
        Write-Output 'Invoking native FileSave in the visible test instance.'
        $excel.CommandBars.ExecuteMso('FileSave')
    } else {
        $book.Save()
    }
    $report.saved_path = $book.FullName
    $report.read_only = $book.ReadOnly
    Copy-Item -LiteralPath $work -Destination (Join-Path $directory 'Excel-after-save.xlsm')
    if (-not $book.Worksheets.Item(1).Columns.Item(1).Hidden) { throw 'Save did not restore session-hidden bar' }
    $report.session_state_after_save = 'PASS'
    $book.Close($false)
    Copy-Item -LiteralPath $work -Destination (Join-Path $directory 'Excel-after-close.xlsm')
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    $book = $null
    $other.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($other)
    $other = $null
    Close-OwnedExcel -Excel $excel -ProcessId $excelProcessId -Script 'Test-DemoPackage'
    $excel = New-Object -ComObject Excel.Application
    $excelProcessId = Get-OwnedExcelProcessId $excel
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($work, 0, $true)
    # Excel may still be loading or calculating the sheets after the workbook opens: a COM call is rejected until it is ready.
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    foreach ($sheet in $book.Worksheets) {
        if ($sheet.Columns.Item(1).Hidden) { throw 'Saved file hides its navigation with macros disabled' }
        foreach ($name in @('NavBarTop','NavBar')) {
            if ($sheet.Shapes.Item($name).Visible -eq 0) { throw 'Saved file hides a navigation group' }
        }
    }
    $report.saved_navigation = 'PASS'
    # #600: a save from a macro-enabled session keeps the protection in the file.
    if (-not $book.ProtectStructure) { throw 'The workbook structure is not protected after a save' }
    foreach ($sheet in $book.Worksheets) {
        if (-not ($sheet.ProtectContents -and $sheet.ProtectDrawingObjects -and $sheet.ProtectScenarios)) {
            throw "$($sheet.Name) lost its protection in a save"
        }
    }
    $report.protection_after_save = 'PASS'
    $report.save_events = 'PASS'
    $report.macro_disabled_home_links = Test-HomeLinks $book $excel
    # Mutations are confined to the in-memory, read-only copy and never saved.
    $book.Unprotect()
    $explorer = $book.Worksheets.Item('Explorer')
    $originalName = $explorer.Name
    $explorer.Name = 'Renamed Explorer'
    if ($book.Names.Item('nav_shExplorer').RefersToRange.Worksheet.CodeName -ne 'shExplorer') {
        throw 'Renaming broke the stable navigation target'
    }
    $report.renamed_tab_home_links = Test-HomeLinks $book $excel
    $explorer.Name = $originalName
    $book.Protect([Type]::Missing, $true)
    if (-not $book.ProtectStructure) { throw 'Workbook structure protection was not restored' }
    # #600: the saved file reopened in a fresh instance with macros enabled: Workbook_Open restores the
    # user-interface-only mode on every sheet, and the navigation bar is shown.
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    $book = $null
    Close-OwnedExcel -Excel $excel -ProcessId $excelProcessId -Script 'Test-DemoPackage'
    $excel = New-Object -ComObject Excel.Application
    $excelProcessId = Get-OwnedExcelProcessId $excel
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($work, 0, $true)
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    if (-not $book.ProtectStructure) { throw 'The saved workbook structure is not protected in a fresh macro-enabled instance' }
    foreach ($sheet in $book.Worksheets) {
        if (-not ($sheet.ProtectContents -and $sheet.ProtectionMode)) { throw "$($sheet.Name) is not protected for the user interface only after a save and a fresh macro-enabled open" }
        if ($sheet.Columns.Item(1).Hidden) { throw "$($sheet.Name) hides its navigation after a save and a fresh open" }
    }
    $report.reopen_macro_enabled = 'PASS'
    $report.scope = 'Embedded VBA, navigation mapping, toggle, isolation, save events, macro-disabled Home hyperlink Follow and renamed-tab targets; physical Ribbon/link clicks remain manual.'
    if ((Get-FileHash $path -Algorithm SHA256).Hash -ne $report.sha256) { throw 'The delivered workbook changed during the save checks' }
    $report.original_unchanged = 'PASS'
    $report.status = 'PASS'
} catch {
    $report.error = $_.Exception.Message
    throw
} finally {
    if ($null -ne $other) {
        try { $other.Close($false) } catch { }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($other) } catch { }
    }
    Close-OwnedExcel -Excel $excel -Book $book -ProcessId $excelProcessId -Script 'Test-DemoPackage'
    $report | ConvertTo-Json | Set-Content -Encoding UTF8 (Join-Path $directory 'excel-open-report.json')
    $report | ConvertTo-Json | Write-Output
}
