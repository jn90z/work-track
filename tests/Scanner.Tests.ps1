#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $PSScriptRoot
Add-Type -Path @((Join-Path $base 'src\Scanner.cs'), (Join-Path $base 'src\MainForm.cs'), (Join-Path $base 'src\WriterEvidence.cs'), (Join-Path $base 'src\ExcelReport.cs')) `
    -ReferencedAssemblies @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll', 'System.Xml.dll', 'System.IO.Compression.dll')

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
}
function New-TestFile([string]$Name, [datetime]$Time) {
    $path = Join-Path $root $Name
    [IO.File]::WriteAllText($path, 'test')
    [IO.File]::SetLastWriteTime($path, $Time)
}
function Run-Scan([WorkTrack.ScanMode]$Mode, [datetime]$From, [datetime]$To, [bool]$IncludeOwner = $false, [string]$ScanRoot = $root) {
    $options = [WorkTrack.ScanOptions]::new($ScanRoot, $Mode, $From, $To, $IncludeOwner)
    return [WorkTrack.Scanner]::Run($options, [WorkTrack.ScanProgress]::new(), [Threading.CancellationToken]::None)
}

$root = Join-Path ([IO.Path]::GetTempPath()) ('work-track-test-' + [guid]::NewGuid().ToString('N'))
$exportDir = $root + '-exports'
$junction = Join-Path $root 'cycle'
try {
    [void][IO.Directory]::CreateDirectory($root)
    [void][IO.Directory]::CreateDirectory($exportDir)
    [void][IO.Directory]::CreateDirectory((Join-Path $root 'nested'))
    $day = [datetime]::new(2026, 6, 15)
    New-TestFile 'old.txt' $day.AddSeconds(-1)
    New-TestFile 'first.TXT' $day
    New-TestFile 'nested\last.csv' $day.AddDays(1).AddSeconds(-1)
    New-TestFile 'next.pdf' $day.AddDays(1)
    New-TestFile '=formula' $day.AddHours(12)
    New-TestFile 'nested\comma,name.txt' $day.AddHours(1)
    $range = Run-Scan Range $day $day
    Assert-True ($range.Files.Count -eq 4) 'Inclusive start and end dates; nested files included'
    Assert-True ($range.Progress.Files -eq 6) 'Counts all scanned regular files'
    Assert-True ($range.Progress.Issues -eq 0) 'No issues on accessible directory'
    Assert-True (@($range.Files | Where-Object Extension -eq '.txt').Count -eq 2) 'Case-insensitive extensions'
    Assert-True (@($range.Files | Where-Object OwnerStatus -eq 'Not requested').Count -eq 4) 'NoOwner applies to all records'
    $before = Run-Scan Before $day $day
    Assert-True ($before.Files.Count -eq 1 -and $before.Files[0].Name -eq 'old.txt') 'Before date excludes cutoff day'
    $all = Run-Scan All $day $day $true
    Assert-True ($all.Files.Count -eq 6) 'All includes every file'
    Assert-True (@($all.Files | Where-Object { $_.OwnerStatus -in @('Resolved', 'SID only') }).Count -eq 6) 'NTFS ownership query returns an identity or SID'
    Assert-True ($all.Files[0].Bytes -eq 4) 'Size metadata'
    $resolved = @($all.Files | Where-Object OwnerStatus -eq 'Resolved')
    foreach ($file in $resolved) {
        Assert-True ($file.Owner -eq (Get-Acl -LiteralPath $file.FullPath).Owner) 'Owner agrees with Windows ACL lookup'
    }
    $previewOpts = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::Range, $day, $day, $true, $false, $null, 2, 2)
    $preview = [WorkTrack.Scanner]::Run($previewOpts, [WorkTrack.ScanProgress]::new($true), [Threading.CancellationToken]::None)
    Assert-True ($preview.Files.Count -eq 2 -and $preview.MatchLimitReached -and $preview.IsPartial -and -not $preview.Cancelled) 'Preview stops after two date matches, without cancellation'
    Assert-True ($preview.Progress.MetadataCompleted -eq 2 -and @($preview.Files | Where-Object OwnerStatus -in @('Resolved', 'SID only')).Count -eq 2) 'Preview completes owner lookups'
    Assert-True (@($preview.Files | Where-Object { $_.ModifiedLocal.Date -ne $day.Date }).Count -eq 0) 'Preview honors date filter'
    $smallOpts = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::Range, $day, $day, $true, $false, $null, 2, 100)
    $small = [WorkTrack.Scanner]::Run($smallOpts, [WorkTrack.ScanProgress]::new(), [Threading.CancellationToken]::None)
    Assert-True ($small.Files.Count -eq 4 -and -not $small.IsPartial) 'Preview below limit completes as a full scan'
    $stopProgress = [WorkTrack.ScanProgress]::new()
    $stopProgress.RequestFinishDiscovery()
    $early = [WorkTrack.Scanner]::Run($smallOpts, $stopProgress, [Threading.CancellationToken]::None)
    Assert-True ($early.DiscoveryStopped -and $early.IsPartial -and -not $early.Cancelled -and $early.Files.Count -eq 0) 'Finish-discovery request is separate from cancel'
    Assert-True ($range.Files[0].OwnerDisplay -eq 'Not requested') 'Owner cells distinguish not requested from unknown'

    $empty = Run-Scan All $day $day $false (Join-Path $root 'missing')
    Assert-True ($empty.RootFailed -and $empty.Progress.Issues -gt 0) 'Missing root reported as error'
    $emptyDir = Join-Path $root 'empty'
    [void][IO.Directory]::CreateDirectory($emptyDir)
    $empty = Run-Scan All $day $day $false $emptyDir
    Assert-True (-not $empty.RootFailed -and $empty.Files.Count -eq 0) 'Empty folder is a successful empty scan'
    $opts = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::All, $day, $day, $false)
    $cts = [Threading.CancellationTokenSource]::new()
    try {
        $cts.Cancel()
        $stopped = [WorkTrack.Scanner]::Run($opts, [WorkTrack.ScanProgress]::new(), $cts.Token)
        Assert-True ($stopped.Cancelled -and $stopped.Files.Count -eq 0) 'Pre-cancelled scan returns partial result'
    } finally { $cts.Dispose() }
    $invalid = $false
    try { [void][WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::Range, $day.AddDays(1), $day, $false) } catch { $invalid = $true }
    Assert-True $invalid 'Reverse date range rejected'

    $report = Join-Path $exportDir 'review.csv'
    [WorkTrack.Reports]::WriteFiles($report, $range.Files)
    $rows = @(Import-Csv -LiteralPath $report)
    Assert-True ($rows.Count -eq 4) 'CSV preserves row count'
    Assert-True (@($rows | Where-Object { $_.'File Name' -eq "'=formula" }).Count -eq 1) 'CSV neutralizes formula cells'
    Assert-True (@($rows | Where-Object { $_.'File Name' -eq 'comma,name.txt' }).Count -eq 1) 'CSV escapes comma'
    $refused = $false
    try { [WorkTrack.Reports]::WriteFiles($report, $range.Files) } catch { $refused = $true }
    Assert-True $refused 'CSV cannot overwrite an existing file'

    & cmd.exe /d /c mklink /J "`"$junction`"" "`"$root`""
    Assert-True ($LASTEXITCODE -eq 0) 'Junction fixture created'
    $loop = Run-Scan All $day $day
    Assert-True ($loop.Files.Count -eq 6 -and $loop.Progress.Skipped -eq 1) 'Junction skipped without recursion'

    # Compile and construct the GUI without opening an interactive window.
    $form = [WorkTrack.MainForm]::new($root, $day, $day, $true, $true, $null)
    try {
        Assert-True ($form.Text -eq 'Work Track') 'GUI construction'
        $fromCalendar = $form.Controls.Find('FromDate', $true)[0]
        $toCalendar = $form.Controls.Find('ToDate', $true)[0]
        Assert-True ($fromCalendar -is [Windows.Forms.DateTimePicker] -and $toCalendar -is [Windows.Forms.DateTimePicker]) 'From and To calendar controls'
        Assert-True (-not $fromCalendar.ShowUpDown -and -not $toCalendar.ShowUpDown) 'Date controls use calendar dropdown'
        Assert-True ($fromCalendar.Value.Date -eq $day.Date -and $toCalendar.Value.Date -eq $day.Date) 'Calendar initial dates'
        $view = $form.Controls.Find('FileResults', $true)[0]
        Assert-True ($view.VirtualMode) 'Virtual results list'
        Assert-True ($view.Columns.Count -eq 8 -and $view.Columns[3].Text -eq 'Last saved by' -and $view.Columns[4].Text -eq 'Writer evidence') 'Concise file metadata columns and evidence adjacent to candidate'
        Assert-True ($form.Controls.Find('FileTypeFilter', $true).Count -eq 1) 'File type filter'
        $previewButton = $form.Controls.Find('QuickPreviewButton', $true)[0]
        Assert-True ($previewButton.Text -eq 'Preview 100' -and $previewButton.Enabled) 'Quick preview action available when idle'
    } finally { $form.Dispose() }
    Write-Host 'All scanner tests passed.'
}
finally {
    if (Test-Path -LiteralPath $junction) {
        & cmd.exe /d /c rmdir "`"$junction`""
        if ($LASTEXITCODE -ne 0) { throw "Could not remove junction; test directory intentionally retained: $root" }
    }
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
    if ([IO.Directory]::Exists($exportDir)) { Remove-Item -LiteralPath $exportDir -Recurse -Force }
}
