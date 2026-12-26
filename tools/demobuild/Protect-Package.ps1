param([Parameter(Mandatory=$true)][string]$PackageDirectory)
# The last build step of the demo workbook (#600), after every sheet, chart and
# print area: applies the one protection policy to every sheet and saves it in
# the file, so that the workbook is protected also with macros disabled.
# Every cell is locked, then the input range of each sheet plan
# (*-plan.json, layout.inputs) is unlocked: the plans are the only list of
# what a user may edit. Home and README have no input cells. Each sheet's
# contents, drawing objects and scenarios are protected without a password;
# every cell stays selectable and formulas stay visible. The workbook's
# structure is protected without a password. Excel does not save the
# user-interface-only mode: Workbook_Open restores it for the macros
# (M_STATS_PROBDIST_PROTECTION). Writes protection-report.json.
$ErrorActionPreference = 'Stop'
$directory = (Resolve-Path $PackageDirectory).Path
$path = Join-Path $directory 'Probability-Distributions-Demo.xlsm'
$excel = $null
$book = $null

function Step([string]$Text) {
    if ($null -ne $excel) { $excel.DisplayAlerts = $false }
    Write-Output ('[' + (Get-Date -Format 'HH:mm:ss') + '] ' + $Text)
}

$inputs = [ordered]@{}
foreach ($file in Get-ChildItem -LiteralPath $directory -Filter '*-plan.json' | Sort-Object Name) {
    $plan = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json
    if ($plan.PSObject.Properties.Name -contains 'layout' -and $plan.layout.PSObject.Properties.Name -contains 'inputs') {
        $inputs[[string]$plan.sheet] = [string]$plan.layout.inputs
    }
}
if ($inputs.Count -ne 8) { throw "Expected the input ranges of eight sheet plans, found $($inputs.Count)" }

$report = [ordered]@{ status = 'FAIL'; policy = 'contents, drawing objects and scenarios; no password; every cell selectable; structure locked'; sheets = [ordered]@{} }
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $excel.ScreenUpdating = $false
    $book = $excel.Workbooks.Open($path, 0, $false)
    $missing = [Type]::Missing
    try { $book.Unprotect() } catch { }
    foreach ($sheet in $book.Worksheets) {
        Step ('protect ' + $sheet.Name)
        try { $sheet.Unprotect() } catch { }
        $sheet.Cells.Locked = $true
        $range = $null
        if ($inputs.Contains($sheet.Name)) {
            $range = $inputs[$sheet.Name]
            $sheet.Range($range).Locked = $false
        }
        # Protect(Password, DrawingObjects, Contents, Scenarios, UserInterfaceOnly)
        $sheet.Protect($missing, $true, $true, $true, $false)
        $sheet.EnableSelection = 0
        if (-not ($sheet.ProtectContents -and $sheet.ProtectDrawingObjects -and $sheet.ProtectScenarios)) {
            throw "$($sheet.Name) is not protected as the policy says"
        }
        $report.sheets[$sheet.Name] = [ordered]@{ code_name = $sheet.CodeName; unlocked = $range }
    }
    $unplanned = @($inputs.Keys | Where-Object { $null -eq $report.sheets[$_] })
    if ($unplanned.Count -gt 0) { throw ('A plan names a sheet the workbook does not have: ' + ($unplanned -join ', ')) }
    # Protect(Password, Structure, Windows)
    $book.Protect($missing, $true, $false)
    if (-not $book.ProtectStructure) { throw 'The workbook structure is not protected' }

    Step 'save'
    $book.Worksheets.Item('Home').Activate()
    $excel.ScreenUpdating = $true
    $excel.CommandBars.ExecuteMso('FileSave')
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    $book = $null
    $report.sha256 = (Get-FileHash $path -Algorithm SHA256).Hash
    $report.status = 'PASS'
    Write-Output ('Protected: ' + $report.sha256)
} catch {
    $report.error = $_.Exception.Message
    Write-Output $_.InvocationInfo.PositionMessage
    throw
} finally {
    if ($null -ne $book) { $book.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    if ($null -ne $excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    $report | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $directory 'protection-report.json')
}
