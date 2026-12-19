#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $PSScriptRoot
Add-Type -Path @((Join-Path $base 'src\Scanner.cs'), (Join-Path $base 'src\MainForm.cs'), (Join-Path $base 'src\WriterEvidence.cs'), (Join-Path $base 'src\ExcelReport.cs'), (Join-Path $PSScriptRoot 'PerformanceHarness.cs')) `
    -ReferencedAssemblies @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll', 'System.Xml.dll', 'System.IO.Compression.dll')

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
}
Assert-True ([WorkTrack.PerformanceHarness]::PreviewSnapshotsAreStable()) 'Published preview snapshots remain immutable; cursors and late discovery work'
Assert-True ([WorkTrack.PerformanceHarness]::CancelledMetadataIsMarked()) 'Unstarted metadata after cancellation is explicitly marked'

$root = Join-Path ([IO.Path]::GetTempPath()) ('work-track-performance-' + [guid]::NewGuid().ToString('N'))
try {
    [void][IO.Directory]::CreateDirectory($root)
    $day = [datetime]::Today.AddDays(-2)
    for ($i = 0; $i -lt 96; $i++) {
        $p = Join-Path $root ("match-{0:D3}.txt" -f $i)
        [IO.File]::WriteAllText($p, 'data')
        [IO.File]::SetLastWriteTime($p, $day.AddHours(12))
    }
    # Malformed Office packages test concurrent issue recording. One older package
    # must be excluded by the date filter and never opened.
    for ($i = 0; $i -lt 32; $i++) {
        $p = Join-Path $root ("invalid-{0:D3}.xlsx" -f $i)
        [IO.File]::WriteAllText($p, 'not a ZIP')
        [IO.File]::SetLastWriteTime($p, $day.AddHours(12))
    }
    $excluded = Join-Path $root 'old.xlsx'
    [IO.File]::WriteAllText($excluded, 'not a ZIP')
    [IO.File]::SetLastWriteTime($excluded, $day.AddDays(-1))

    $serialOptions = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::Range, $day, $day, $true, $true, $null, 1)
    $serial = [WorkTrack.Scanner]::Run($serialOptions, [WorkTrack.ScanProgress]::new(), [Threading.CancellationToken]::None)
    $options = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::Range, $day, $day, $true, $true, $null, 4)
    $progress = [WorkTrack.ScanProgress]::new($true)
    $parallel = [WorkTrack.Scanner]::Run($options, $progress, [Threading.CancellationToken]::None)

    Assert-True ($parallel.Files.Count -eq 128 -and $serial.Files.Count -eq 128 -and $progress.Files -eq 129) 'Parallel and serial scans return identical counts; old file excluded'
    Assert-True ($progress.MetadataTotal -eq 128 -and $progress.MetadataCompleted -eq 128) 'Metadata counted only for date matches'
    Assert-True ($serial.Progress.PeakMetadataWorkers -eq 1) 'Single-worker limit enforced'
    Assert-True ($progress.PeakMetadataWorkers -ge 1 -and $progress.PeakMetadataWorkers -le 4 -and $progress.ActiveMetadataWorkers -eq 0) 'Parallel worker bound enforced'
    Assert-True ($progress.Stage -eq [WorkTrack.ScanStage]::Completed -and $progress.FilesPerSecond -gt 0 -and $progress.ElapsedSeconds -ge $progress.EnumerationSeconds) 'Timing and stage metrics are valid'
    Assert-True ($progress.Issues -eq 32 -and $parallel.Issues.Count -eq 32) 'Thread-safe issue collection; excluded package never opened'
    Assert-True (@($parallel.Files | Where-Object OwnerStatus -in @('Resolved', 'SID only')).Count -eq 128) 'All matched owners resolved or retained by SID'
    Assert-True (@($parallel.Files | Where-Object DocumentStatus -eq 'Unreadable metadata').Count -eq 32) 'Malformed Office packages reported only among matches'
    $serialRows = @($serial.Files | Sort-Object FullPath | ForEach-Object { "$($_.FullPath)|$($_.Owner)|$($_.OwnerStatus)|$($_.DocumentStatus)" })
    $parallelRows = @($parallel.Files | Sort-Object FullPath | ForEach-Object { "$($_.FullPath)|$($_.Owner)|$($_.OwnerStatus)|$($_.DocumentStatus)" })
    Assert-True (($serialRows -join "`n") -ceq ($parallelRows -join "`n")) 'Serial and parallel metadata produce equivalent results'

    $discovery = 0; $update = 0
    $seen = [Collections.Generic.HashSet[int]]::new()
    $changed = [Collections.Generic.HashSet[int]]::new()
    do {
        $batch = $progress.ReadPreview($discovery, $update, 7)
        foreach ($row in $batch.Discovered) {
            Assert-True ($seen.Add($row.Index)) 'No duplicate discovery index'
            Assert-True ($row.File.FullPath -eq $parallel.Files[$row.Index].FullPath) 'Preview row maps to final path'
        }
        foreach ($row in $batch.Updated) { Assert-True ($changed.Add($row.Index)) 'Each matching row enriched once' }
        $discovery = $batch.NextDiscovery; $update = $batch.NextUpdate
    } while ($batch.Discovered.Length -gt 0 -or $batch.Updated.Length -gt 0)
    Assert-True ($seen.Count -eq 128 -and $changed.Count -eq 128) 'Bounded batches deliver all discoveries and completed metadata'
    $progress.ReleasePreview()
    Assert-True ($progress.ReadPreview(0, 0, 7).Discovered.Length -eq 0) 'Preview memory can be released'

    # No owner or document lookup: pure enumeration must not start metadata workers.
    $fast = [WorkTrack.Scanner]::Run([WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::Range, $day, $day, $false, $false, $null, 4),
        [WorkTrack.ScanProgress]::new(), [Threading.CancellationToken]::None)
    Assert-True ($fast.Files.Count -eq 128 -and $fast.Progress.MetadataTotal -eq 0 -and $fast.Progress.PeakMetadataWorkers -eq 0 -and $fast.Progress.Issues -eq 0) 'Enumeration-only mode performs no enrichment'
    $rejected = $false
    try { [void][WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::All, $day, $day, $true, $true, $null, 9) } catch { $rejected = $true }
    Assert-True $rejected 'Excessive worker count rejected'
    Write-Host ("Local fixture: serial {0:N3}s, four workers {1:N3}s (peak {2}), enumeration-only {3:N3}s; not an SMB benchmark." -f $serial.Progress.ElapsedSeconds, $parallel.Progress.ElapsedSeconds, $progress.PeakMetadataWorkers, $fast.Progress.ElapsedSeconds)
    Write-Host 'All performance and concurrency tests passed.'
}
finally {
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
