param(
    [Parameter(Mandatory=$true)][string]$PackageDirectory,
    [Parameter(Mandatory=$true)][string]$OutputDirectory
)
# Export every sheet of the completed demo workbook as a PDF of its printed
# page, for the documentation screenshots (#535). The workbook is opened
# read-only and every change below (page setup, printable navigation shapes,
# unprotection) stays in memory: the workbook is closed without saving.
# PDFs, not screen captures: nothing passes through the clipboard of the
# interactive session, and no window, user name, path or other workbook can
# appear in an image. Document properties are not written into the PDFs.
$ErrorActionPreference = 'Stop'
$directory = (Resolve-Path $PackageDirectory).Path
$path = Join-Path $directory 'Probability-Distributions-Demo.xlsm'
New-Item -ItemType Directory -Force -Path $OutputDirectory | Out-Null
$output = (Resolve-Path $OutputDirectory).Path
$manifest = [ordered]@{
    status = 'FAIL'
    commit = $env:GITHUB_SHA
    workbook_sha256 = (Get-FileHash $path -Algorithm SHA256).Hash
    sheets = @()
}
$excel = $null
$book = $null
function Get-Slug([string]$Name) {
    return (($Name.ToLowerInvariant() -replace '[^a-z0-9]+', '-').Trim('-'))
}
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    # Macros enabled, as the functional checks open it: the sheets keep the
    # values the library computes instead of #NAME? from a disabled project.
    $excel.AutomationSecurity = 1
    $manifest.excel_version = $excel.Version
    $manifest.excel_build = $excel.Build
    $book = $excel.Workbooks.Open($path, 0, $true)
    # Excel may still be loading or calculating the sheets after the workbook opens: a COM call is rejected until it is ready.
    for ($wait = 0; $wait -lt 240; $wait++) { try { if ($excel.Ready) { break } } catch { }; Start-Sleep -Milliseconds 500 }
    if (-not $book.ReadOnly) { throw 'The workbook must be opened read-only' }
    if ($book.Worksheets.Count -ne 10) { throw "Expected ten worksheets, observed $($book.Worksheets.Count)" }
    $order = 0
    $printWarnings = 0
    foreach ($sheet in $book.Worksheets) {
        $order++
        $slug = Get-Slug $sheet.Name
        if (-not $slug) { throw "Sheet name gives an empty file name: $($sheet.Name)" }
        # Protected without a password: unprotect the in-memory copy so the
        # page setup and the shapes can be changed for the export.
        if ($sheet.ProtectContents -or $sheet.ProtectDrawingObjects) { $sheet.Unprotect() }
        # The navigation bar is column A; keep it on the page and printable.
        $sheet.Columns.Item(1).Hidden = $false
        # Only the two navigation groups are made visible and printable; any
        # other shape keeps the state the workbook gives it.
        foreach ($name in @('NavBarTop', 'NavBar')) {
            $group = $sheet.Shapes.Item($name)
            $group.Visible = -1        # msoTrue
            # The builder writes each shape with fPrintsWithSheet="0". The
            # legacy DrawingObject carries that flag; a failure is recorded,
            # not fatal, and shows as a missing bar in the image.
            $targets = @($group)
            try { foreach ($item in $group.GroupItems) { $targets += $item } } catch { }
            foreach ($target in $targets) {
                try { $target.DrawingObject.PrintObject = $true } catch { $printWarnings++ }
            }
        }
        $setup = $sheet.PageSetup
        $setup.Orientation = 2          # xlLandscape
        $setup.Zoom = $false
        $setup.FitToPagesWide = 1
        $setup.FitToPagesTall = $false  # as many pages as the sheet needs
        $setup.PrintGridlines = $false
        $setup.CenterHorizontally = $true
        $file = Join-Path $output ('{0:D2}-{1}.pdf' -f $order, $slug)
        # xlTypePDF, xlQualityStandard, no document properties, print areas
        # ignored: a saved print area (Explorer's starts at column B) would
        # leave the navigation bar in column A off the page.
        $sheet.ExportAsFixedFormat(0, $file, 0, $false, $true)
        if (-not (Test-Path -LiteralPath $file)) { throw "No PDF written for $($sheet.Name)" }
        $manifest.sheets += [ordered]@{
            order = $order
            sheet = $sheet.Name
            code_name = $sheet.CodeName
            pdf = [IO.Path]::GetFileName($file)
            bytes = (Get-Item -LiteralPath $file).Length
        }
        Write-Output ("Exported {0} -> {1}" -f $sheet.Name, [IO.Path]::GetFileName($file))
    }
    $manifest.navigation_print_warnings = $printWarnings
    $manifest.status = 'PASS'
} catch {
    $manifest.error = $_.Exception.Message
    throw
} finally {
    if ($book) { try { $book.Close($false) } catch { }; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    if ($excel) { try { $excel.Quit() } catch { }; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    $manifest | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $output 'export-manifest.json') -Encoding UTF8
}
