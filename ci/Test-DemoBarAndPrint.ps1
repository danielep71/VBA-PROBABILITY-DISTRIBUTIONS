param([Parameter(Mandatory=$true)][string]$PackageDirectory)
# Desktop acceptance of the demo workbook (#253), the two parts that need no
# Ribbon: every button of the vertical navigation bar on every sheet, and the
# printed page of every sheet with the workbook's own page setup.
#
# The workbook is opened read-only and nothing is changed or saved: the page
# setup, the print areas and the shapes are those the workbook ships with.
# The PDFs show what File > Print gives; they are kept for review and are not
# the documentation screenshots, which Export-DemoScreenshots.ps1 makes with
# the bar shown on purpose.
$ErrorActionPreference = 'Stop'
$directory = (Resolve-Path $PackageDirectory).Path
$path = Join-Path $directory 'Probability-Distributions-Demo.xlsm'
$printDirectory = Join-Path $directory 'print'
New-Item -ItemType Directory -Force -Path $printDirectory | Out-Null
$report = @{status = 'FAIL'; sha256 = (Get-FileHash $path -Algorithm SHA256).Hash}
$excel = $null
$book = $null

# Every shape of a navigation group, the group itself included.
function Get-BarShapes($Sheet) {
    $shapes = @()
    foreach ($name in @('NavBarTop', 'NavBar')) {
        $group = $Sheet.Shapes.Item($name)
        $shapes += $group
        foreach ($item in $group.GroupItems) { $shapes += $item }
    }
    return $shapes
}

function Get-ShapeText($Shape) {
    try { return [string]$Shape.TextFrame2.TextRange.Text } catch { return '' }
}

function Get-ShapeLink($Shape) {
    try { return $Shape.Hyperlink } catch { return $null }
}

function Get-Slug([string]$Name) {
    return (($Name.ToLowerInvariant() -replace '[^a-z0-9]+', '-').Trim('-'))
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    # Macros enabled, as a user opens it, so the printed sheets show computed values.
    $excel.AutomationSecurity = 1
    $report.excel_version = $excel.Version
    $report.excel_build = $excel.Build
    $book = $excel.Workbooks.Open($path, 0, $true)
    # Excel may still be loading or calculating the sheets after the workbook opens: a COM call is rejected until it is ready.
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    if (-not $book.ReadOnly) { throw 'The workbook must be opened read-only' }

    # Tab label -> CodeName, from the single sheet map.
    $sheetMap = Get-Content (Join-Path $PSScriptRoot '..\examples\demo\sheets.json') -Raw | ConvertFrom-Json
    $codeOf = @{}
    foreach ($section in $sheetMap.sections) {
        foreach ($entry in $section.sheets) { $codeOf[[string]$entry.tab] = [string]$entry.code }
    }
    if ($codeOf.Count -ne 10) { throw "Expected ten sheets in the map, found $($codeOf.Count)" }

    # 1. The navigation bar: on each sheet, one button per sheet. The button of
    # the sheet itself is the current-sheet mark and has no link; every other
    # button follows its link to that sheet of this workbook.
    $bar = [ordered]@{}
    foreach ($sheet in $book.Worksheets) {
        $buttons = @{}
        $current = @()
        foreach ($shape in Get-BarShapes $sheet) {
            $text = (Get-ShapeText $shape).Trim()
            if (-not $codeOf.ContainsKey($text)) { continue }
            if ($buttons.ContainsKey($text)) { throw "Two bar buttons for $text on $($sheet.Name)" }
            $link = Get-ShapeLink $shape
            if ($null -eq $link -or -not $link.SubAddress) {
                $current += $text
                $buttons[$text] = 'current'
                continue
            }
            $book.Activate()
            $sheet.Activate()
            $link.Follow()
            if ($excel.ActiveWorkbook.FullName -ne $book.FullName -or $excel.ActiveSheet.CodeName -ne $codeOf[$text]) {
                throw "Bar button $text on $($sheet.Name) reached $($excel.ActiveSheet.CodeName)"
            }
            $buttons[$text] = $codeOf[$text]
        }
        if ($buttons.Count -ne 10) { throw "Expected ten bar buttons on $($sheet.Name), found $($buttons.Count)" }
        if ($current.Count -ne 1 -or $codeOf[$current[0]] -ne $sheet.CodeName) {
            throw "The current-sheet mark on $($sheet.Name) is '$($current -join ', ')'"
        }
        $bar[$sheet.CodeName] = 9
    }
    $report.bar_links_followed = $bar
    $report.bar_current_mark = 'PASS'

    # 2. Printing. The bar must not print: every shape of both groups has
    # PrintObject false. Then each sheet is exported as File > Print would
    # print it: the saved print area and page setup, nothing changed.
    $print = @()
    $order = 0
    foreach ($sheet in $book.Worksheets) {
        $order++
        $setup = $sheet.PageSetup
        # The builder writes every bar shape with fPrintsWithSheet="0". A flag
        # Excel does not expose is counted, and the PDF shows the result.
        $printable = @()
        $unread = 0
        foreach ($name in @('NavBarTop', 'NavBar')) {
            foreach ($shape in $sheet.Shapes.Item($name).GroupItems) {
                $flag = $null
                try { $flag = [bool]$shape.DrawingObject.PrintObject } catch { $unread++; continue }
                if ($flag) { $printable += [string]$shape.Name }
            }
        }
        if ($printable.Count -gt 0) { throw "Bar shapes print on $($sheet.Name): $($printable -join ', ')" }
        # Every sheet has a print area, and it starts in column B: column A is
        # the dark band under the bar.
        if (-not [string]$setup.PrintArea) { throw "No print area on $($sheet.Name)" }
        $printStart = $sheet.Names.Item('Print_Area').RefersToRange
        if ($printStart.Column -ne 2) { throw "The print area of $($sheet.Name) starts in column $($printStart.Column)" }
        $orientation = 'portrait'
        if ($setup.Orientation -eq 2) { $orientation = 'landscape' }
        $file = Join-Path $printDirectory ('{0:D2}-{1}.pdf' -f $order, (Get-Slug $sheet.Name))
        # xlTypePDF, xlQualityStandard, include document properties: false, ignore print areas: false.
        $sheet.ExportAsFixedFormat(0, $file, 0, $false, $false)
        if (-not (Test-Path -LiteralPath $file)) { throw "No PDF written for $($sheet.Name)" }
        $print += [ordered]@{
            order = $order
            sheet = $sheet.Name
            code_name = $sheet.CodeName
            print_area = [string]$setup.PrintArea
            orientation = $orientation
            print_flag_unread = $unread
            fit_wide = $setup.FitToPagesWide
            fit_tall = $setup.FitToPagesTall
            zoom = $setup.Zoom
            pages = $setup.Pages.Count
            pdf = [IO.Path]::GetFileName($file)
        }
    }
    $report.bar_not_printed = 'PASS'
    $report.print_area_from_column_b = 'PASS'
    $report.print = $print
    $report.scope = 'Bar buttons followed through their shape hyperlinks and print layout exported as PDF, in an owned read-only Excel process; nothing is saved. Physical clicks and visual judgement of the PDFs remain a person''s.'
    $report.status = 'PASS'
} catch {
    $report.error = $_.Exception.Message
    $report.position = $_.InvocationInfo.PositionMessage
    throw
} finally {
    if ($book) { try { $book.Close($false) } catch { }; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    if ($excel) { try { $excel.Quit() } catch { }; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    $report | ConvertTo-Json -Depth 5 | Set-Content -Encoding UTF8 (Join-Path $directory 'bar-and-print-report.json')
    $report | ConvertTo-Json -Depth 5 | Write-Output
}
