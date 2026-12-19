#Requires -Version 5.1
<#
.SYNOPSIS
    Find files by last-modified date on a local or network drive.
.DESCRIPTION
    With no CsvPath, opens the Windows Forms review app. With CsvPath,
    scans headlessly and writes a new CSV report. No files are opened or changed
    by the scanner; owner data is security ownership, not last-editor identity.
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
    [string]$CsvPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Run this release in Windows PowerShell 5.1 (powershell.exe), not pwsh.'
}
if (-not ('WorkTrack.Scanner' -as [type])) {
    Add-Type -Path @((Join-Path $PSScriptRoot 'src\Scanner.cs'), (Join-Path $PSScriptRoot 'src\MainForm.cs')) `
        -ReferencedAssemblies @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll')
}

$scanMode = [WorkTrack.ScanMode]$Mode
$includeOwner = -not $NoOwner.IsPresent

if (-not $PSBoundParameters.ContainsKey('CsvPath')) {
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
        throw 'Launch with powershell.exe -STA -File Work-Track.ps1 for the graphical interface.'
    }
    [WorkTrack.MainForm]::ShowApp($Path, $scanMode, $From, $To, $includeOwner)
    return
}

if ([string]::IsNullOrWhiteSpace($CsvPath)) { throw 'Specify a CSV output path.' }
$options = [WorkTrack.ScanOptions]::new($Path, $scanMode, $From, $To, $includeOwner)
$outputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CsvPath)
if ([IO.Path]::GetExtension($outputPath) -ne '.csv') { throw 'Choose an output file with a .csv extension.' }
$issuePath = [IO.Path]::Combine([IO.Path]::GetDirectoryName($outputPath), ([IO.Path]::GetFileNameWithoutExtension($outputPath) + '-issues.csv'))
if ([IO.File]::Exists($outputPath) -or [IO.File]::Exists($issuePath)) {
    throw 'The report or its issue-report filename already exists. Choose a new output filename.'
}
if (-not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($outputPath))) { throw 'The output directory does not exist.' }

Write-Host "Scanning $($options.Root)..."
$progress = [WorkTrack.ScanProgress]::new()
$result = [WorkTrack.Scanner]::Run($options, $progress, [Threading.CancellationToken]::None)
if ($result.Issues.Count -gt 0) {
    [WorkTrack.Reports]::WriteIssues($issuePath, $result.Issues)
    Write-Warning "Scan issues: $issuePath ($($result.Issues.Count) of $($progress.Issues) recorded)"
}
if ($result.RootFailed) { throw 'Could not enumerate the selected root; no file report was written.' }
[WorkTrack.Reports]::WriteFiles($outputPath, $result.Files)
Write-Host ("Exported {0:N0} matches from {1:N0} files / {2:N0} folders to {3}" -f $progress.Matches, $progress.Files, $progress.Directories, $outputPath)
Write-Host ("Issues: {0:N0}; skipped reparse entries: {1:N0}; owner failures: {2:N0}" -f $progress.Issues, $progress.Skipped, $progress.OwnerFailures)
if ($progress.Issues -gt 0 -or $progress.Skipped -gt 0) {
    Write-Warning 'The scan completed with warnings. Review issue details and skipped-entry count.'
    exit 2
}
exit 0
