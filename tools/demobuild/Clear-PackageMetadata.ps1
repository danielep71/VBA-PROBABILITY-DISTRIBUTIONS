# Remove from the delivered demo workbook what Excel saves about the machine and the people (#262):
# the folder of the last save (x15ac:absPath), the author, the last editor and the last print date.
# The package is edited after the last Excel save of the build and before every check, so the
# checks hash the file that is delivered. Nothing else in the package changes.
param([Parameter(Mandatory=$true)][string]$PackageDirectory)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$path = Join-Path (Resolve-Path $PackageDirectory).Path 'Probability-Distributions-Demo.xlsm'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$absPath = '<mc:AlternateContent[^>]*>\s*<mc:Choice Requires="x15">\s*<x15ac:absPath [^>]*/>\s*</mc:Choice>\s*</mc:AlternateContent>'
$creator = '<dc:creator>[^<]*</dc:creator>'
$lastEditor = '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>'
$lastPrinted = '<cp:lastPrinted>[^<]*</cp:lastPrinted>'

function Read-Entry($Archive, [string]$Name) {
    $entry = $Archive.GetEntry($Name)
    if ($null -eq $entry) { throw "$Name is missing from the package" }
    $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8)
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Write-Entry($Archive, [string]$Name, [string]$Text) {
    $Archive.GetEntry($Name).Delete()
    $entry = $Archive.CreateEntry($Name, [System.IO.Compression.CompressionLevel]::Optimal)
    $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
    try { $writer.Write($Text) } finally { $writer.Dispose() }
}

$before = (Get-FileHash $path -Algorithm SHA256).Hash
$archive = [System.IO.Compression.ZipFile]::Open($path, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    $book = Read-Entry $archive 'xl/workbook.xml'
    $cleanBook = $book -replace $absPath, ''
    if ($cleanBook -cne $book) { Write-Entry $archive 'xl/workbook.xml' $cleanBook; Write-Output 'Removed the folder of the last save.' }
    $core = Read-Entry $archive 'docProps/core.xml'
    $cleanCore = $core -replace $creator, '<dc:creator></dc:creator>' -replace $lastEditor, '<cp:lastModifiedBy></cp:lastModifiedBy>' -replace $lastPrinted, ''
    if ($cleanCore -cne $core) { Write-Entry $archive 'docProps/core.xml' $cleanCore; Write-Output 'Removed the author, the last editor and the last print date.' }
} finally { $archive.Dispose() }

# Read the package back: no folder and no name may remain.
$archive = [System.IO.Compression.ZipFile]::OpenRead($path)
try {
    if ((Read-Entry $archive 'xl/workbook.xml') -match 'absPath') { throw 'The folder of the last save is still in xl/workbook.xml' }
    $core = Read-Entry $archive 'docProps/core.xml'
    if ($core -match '<dc:creator>[^<]+</dc:creator>' -or $core -match '<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>') { throw 'A name is still in docProps/core.xml' }
} finally { $archive.Dispose() }
Write-Output ("Package metadata cleared: {0} -> {1}" -f $before, (Get-FileHash $path -Algorithm SHA256).Hash)
