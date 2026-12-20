#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$base = Split-Path -Parent $PSScriptRoot
Add-Type -Path @((Join-Path $base 'src\Scanner.cs'), (Join-Path $base 'src\MainForm.cs'), (Join-Path $base 'src\WriterEvidence.cs'), (Join-Path $base 'src\ExcelReport.cs'), (Join-Path $PSScriptRoot 'ExcelReportHarness.cs')) `
    -ReferencedAssemblies @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll', 'System.Xml.dll', 'System.IO.Compression.dll')
function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
}
function Read-Part($zip, [string]$path) {
    $entry = $zip.GetEntry($path)
    Assert-True ($null -ne $entry) "Package part $path"
    $reader = [IO.StreamReader]::new($entry.Open())
    try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
}
function Cell($doc, [string]$ref) {
    $node = $doc.SelectSingleNode("//*[local-name()='c'][@r='$ref']")
    if ($null -eq $node) { throw "Missing cell $ref" }
    return $node.InnerText
}
function Verify-Workbook([string]$file, [int]$count, [int]$matches, [string]$range, [string]$statePattern) {
    $stream = [IO.File]::OpenRead($file)
    $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
    try {
        foreach ($entry in $zip.Entries) { $null = Read-Part $zip $entry.FullName }
        $workbook = Read-Part $zip 'xl/workbook.xml'
        $names = @($workbook.SelectNodes("//*[local-name()='sheet']") | ForEach-Object { $_.GetAttribute('name') })
        Assert-True (($names -join '|') -eq 'Summary|Files|By editor|By folder|By extension|Issues') 'Six worksheets in expected order'
        $summary = Read-Part $zip 'xl/worksheets/sheet1.xml'
        Assert-True ((Cell $summary 'C11') -eq "$count") 'Exported row count'
        Assert-True ((Cell $summary 'C12') -eq "$matches") 'Unfiltered row count'
        Assert-True ((Cell $summary 'C20') -eq '1') 'Scan-wide issue count'
        Assert-True ((Cell $summary 'C10') -like $statePattern) 'Scan state'
        if ($statePattern -like '*partial*') { Assert-True ((Cell $summary 'C28') -like 'Partial results only*') 'Coverage warning in partial reports' }
        $files = Read-Part $zip 'xl/worksheets/sheet2.xml'
        Assert-True ($files.SelectSingleNode("//*[local-name()='autoFilter']").GetAttribute('ref') -eq $range) 'Detail autofilter range'
        Assert-True ($files.SelectSingleNode("//*[local-name()='pane']").GetAttribute('ySplit') -eq '5') 'Freeze headings'
        Assert-True (@($files.SelectNodes("//*[local-name()='row'][number(@r) > 5]")).Count -eq $count) 'Detail row count'
        foreach ($sheet in 3..5) {
            $group = Read-Part $zip "xl/worksheets/sheet$sheet.xml"
            $col = if ($sheet -eq 3) { 'D' } else { 'C' }
            $sum = 0
            foreach ($c in $group.SelectNodes("//*[local-name()='row'][number(@r) > 5]/*[local-name()='c'][starts-with(@r,'$col')]")) { $sum += [int]$c.InnerText }
            Assert-True ($sum -eq $count) "Group totals reconcile (sheet $sheet)"
        }
        $issues = Read-Part $zip 'xl/worksheets/sheet6.xml'
        Assert-True ((Cell $issues 'E6') -eq 'Access denied') 'Issue detail retained regardless of filter'
        if ($count -eq 5) {
            Assert-True ((Cell $files 'B8') -eq '=1+1.dwg') 'Formula-like filename preserved as text'
            Assert-True ($files.SelectSingleNode("//*[local-name()='c'][@r='B8']").GetAttribute('t') -eq 'inlineStr') 'Untrusted filename cannot become formula'
            Assert-True ((Cell $files 'B10') -eq 'Notes_x005F_x0041_.pdf') 'Literal OOXML escape sequence preserved'
            Assert-True ((Cell $files 'E8') -eq 'Unknown') 'Conflicting writer remains unknown'
            Assert-True ((Cell $files 'F9') -eq 'Office metadata (unverified)') 'Office editor evidence explicit'
            Assert-True ((Cell $files 'I8') -eq '9007199254740993') 'Large integer preserved exactly'
            Assert-True ($files.SelectSingleNode("//*[local-name()='c'][@r='I8']").GetAttribute('t') -eq 'inlineStr') 'Beyond Excel precision stored as text'
            Assert-True ($files.SelectSingleNode("//*[local-name()='c'][@r='D6']").GetAttribute('s') -eq '4') 'Native date cell'
            Assert-True ($files.SelectSingleNode("//*[local-name()='c'][@r='I6']").GetAttribute('s') -eq '3') 'Native integer cell'
            Assert-True ($null -eq $files.SelectSingleNode("//*[local-name()='f']")) 'No formulas in file data'
        }
    } finally { $zip.Dispose(); $stream.Dispose() }
}
$dir = Join-Path ([IO.Path]::GetTempPath()) ('work-track-excel-' + [guid]::NewGuid().ToString('N'))
try {
    [void][IO.Directory]::CreateDirectory($dir)
    [WorkTrack.ExcelReportHarness]::MakeReports($dir)
    Verify-Workbook (Join-Path $dir 'WorkTrack-Example.xlsx') 5 5 'B5:X10' 'Completed*'
    Verify-Workbook (Join-Path $dir 'Filtered.xlsx') 2 5 'B5:X7' 'Completed*'
    Verify-Workbook (Join-Path $dir 'Empty.xlsx') 0 5 'B5:X5' 'Cancelled*partial*'
    Verify-Workbook (Join-Path $dir 'Preview.xlsx') 2 5 'B5:X7' 'Preview*partial*'
    Verify-Workbook (Join-Path $dir 'FinishedEarly.xlsx') 1 5 'B5:X6' 'Discovery stopped*partial*'
    if ($env:GITHUB_ACTIONS -eq 'true') {
        $artifactDir = Join-Path $base 'artifacts'
        [void][IO.Directory]::CreateDirectory($artifactDir)
        Copy-Item (Join-Path $dir 'WorkTrack-Example.xlsx') $artifactDir
    }
    Write-Host 'PASS: Excel workbook package, source attribution, numeric formatting, filtered and empty results, group totals, no overwrite'
} finally { Remove-Item $dir -Recurse -Force -ErrorAction SilentlyContinue }
