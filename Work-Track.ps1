#Requires -Version 5.1
<#
.SYNOPSIS
    Find files by last-modified date on a local or network drive.
.DESCRIPTION
    Without an output path, opens the Windows Forms review app. With CsvPath or ExcelPath,
    scans headlessly and writes a new CSV or Excel report. Optional document metadata and
    existing server Security audit logs are read-only. Owner data is separate.
.EXAMPLE
    .\Work-Track.ps1 -Path 'X:\Engineering'
.EXAMPLE
    .\Work-Track.ps1 -Path '\\server\share\Engineering' -Mode Range -From '2026-11-01' -To '2026-11-30' -CsvPath '.\November.csv'
.EXAMPLE
    .\Work-Track.ps1 -Path 'X:\Engineering' -Mode Before -From '2026-09-01' -NoOwner -CsvPath '.\Stale.csv'
#>
[CmdletBinding()]
param(
    [string]$Path = '',
    [ValidateSet('Range', 'Before', 'All')]
    [string]$Mode = 'Range',
    [datetime]$From = (Get-Date).Date.AddDays(-29),
    [datetime]$To = (Get-Date).Date,
    [switch]$NoOwner,
    [switch]$NoDocumentMetadata,
    [ValidateRange(1, 8)]
    [int]$MetadataWorkers = 4,
    [string]$AuditServer,
    [string]$AuditServerRoot,
    [string]$AuditEvtx,
    [ValidateRange(1, 900)]
    [int]$AuditToleranceSeconds = 120,
    [string]$CsvPath,
    [string]$ExcelPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Run this release in Windows PowerShell 5.1 (powershell.exe), not pwsh.'
}
if (-not ('WorkTrack.Scanner' -as [type])) {
    Add-Type -Path @((Join-Path $PSScriptRoot 'src\Scanner.cs'), (Join-Path $PSScriptRoot 'src\MainForm.cs'), (Join-Path $PSScriptRoot 'src\WriterEvidence.cs'), (Join-Path $PSScriptRoot 'src\ExcelReport.cs')) `
        -ReferencedAssemblies @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll', 'System.Xml.dll', 'System.IO.Compression.dll')
}

$scanMode = [WorkTrack.ScanMode]$Mode
$includeOwner = -not $NoOwner.IsPresent
$includeDocument = -not $NoDocumentMetadata.IsPresent
$audit = $null
if ($PSBoundParameters.ContainsKey('AuditServer') -or $PSBoundParameters.ContainsKey('AuditServerRoot') -or $PSBoundParameters.ContainsKey('AuditEvtx')) {
    if ([string]::IsNullOrWhiteSpace($Path)) { throw 'Audit options require the matching -Path.' }
    if (-not [string]::IsNullOrWhiteSpace($AuditEvtx)) {
        $AuditEvtx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($AuditEvtx)
    }
    $audit = [WorkTrack.AuditOptions]::new($AuditServer, $AuditServerRoot, $AuditEvtx, $AuditToleranceSeconds)
}

$csvRequested = $PSBoundParameters.ContainsKey('CsvPath')
$excelRequested = $PSBoundParameters.ContainsKey('ExcelPath')
if ($csvRequested -and $excelRequested) { throw 'Specify either -CsvPath or -ExcelPath, not both.' }
if (-not ($csvRequested -or $excelRequested)) {
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
        throw 'Launch with powershell.exe -STA -File Work-Track.ps1 for the graphical interface.'
    }
    if ($scanMode -ne [WorkTrack.ScanMode]::Range) {
        throw 'The desktop app uses From and To calendar dates only. Supply -CsvPath or -ExcelPath for legacy command-line modes.'
    }
    [WorkTrack.MainForm]::ShowApp($Path, $From, $To, $includeOwner, $includeDocument, $audit, $MetadataWorkers)
    return
}

$requestedPath = if ($excelRequested) { $ExcelPath } else { $CsvPath }
$expectedExtension = if ($excelRequested) { '.xlsx' } else { '.csv' }
if ([string]::IsNullOrWhiteSpace($requestedPath)) { throw 'Specify a report output path.' }
$options = [WorkTrack.ScanOptions]::new($Path, $scanMode, $From, $To, $includeOwner, $includeDocument, $audit, $MetadataWorkers)
$outputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($requestedPath)
if ([IO.Path]::GetExtension($outputPath) -ne $expectedExtension) { throw "Choose an output file with a $expectedExtension extension." }
$issuePath = [IO.Path]::Combine([IO.Path]::GetDirectoryName($outputPath), ([IO.Path]::GetFileNameWithoutExtension($outputPath) + '-issues.csv'))
if ([IO.File]::Exists($outputPath) -or (-not $excelRequested -and [IO.File]::Exists($issuePath))) {
    throw 'The report or its issue-report filename already exists. Choose a new output filename.'
}
if (-not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($outputPath))) { throw 'The output directory does not exist.' }

Write-Host "Scanning $($options.Root)..."
$progress = [WorkTrack.ScanProgress]::new()
$result = [WorkTrack.Scanner]::Run($options, $progress, [Threading.CancellationToken]::None)
if ($result.Issues.Count -gt 0 -and (-not $excelRequested -or $result.RootFailed)) {
    [WorkTrack.Reports]::WriteIssues($issuePath, $result.Issues)
    Write-Warning "Scan issues: $issuePath ($($result.Issues.Count) of $($progress.Issues) recorded)"
}
if ($result.RootFailed) { throw 'Could not enumerate the selected root; no file report was written.' }
if ($excelRequested) {
    [WorkTrack.ExcelReports]::Write($outputPath, $result.Files, $options, $result, 'All matching files')
} else {
    [WorkTrack.Reports]::WriteFiles($outputPath, $result.Files)
}
Write-Host ("Exported {0:N0} matches from {1:N0} files / {2:N0} folders to {3}" -f $progress.Matches, $progress.Files, $progress.Directories, $outputPath)
Write-Host ("Elapsed: {0:N2}s; enumeration: {1:N2}s ({2:N0} files/s); metadata: {3:N0}/{4:N0} files, peak {5} concurrent workers" -f $progress.ElapsedSeconds, $progress.EnumerationSeconds, $progress.FilesPerSecond, $progress.MetadataCompleted, $progress.MetadataTotal, $progress.PeakMetadataWorkers)
Write-Host ("Issues: {0:N0}; skipped reparse entries: {1:N0}; owner failures: {2:N0}" -f $progress.Issues, $progress.Skipped, $progress.OwnerFailures)
$correlated = @($result.Files | Where-Object AuditStatus -eq 'Correlated server write').Count
Write-Host ("Audited writers correlated: {0:N0} of {1:N0} matches" -f $correlated, $result.Files.Count)
if ($null -eq $audit) { Write-Warning 'Actual writers remain unknown without server audit evidence. Embedded document metadata is unverified.' }
if ($progress.Issues -gt 0 -or $progress.Skipped -gt 0) {
    Write-Warning 'The scan completed with warnings. Review issue details and skipped-entry count.'
    exit 2
}
exit 0
