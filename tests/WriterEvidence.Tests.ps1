#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$base = Split-Path -Parent $PSScriptRoot
if (-not ('WorkTrack.Scanner' -as [type])) {
    Add-Type -Path @((Join-Path $base 'src\Scanner.cs'), (Join-Path $base 'src\MainForm.cs'), (Join-Path $base 'src\WriterEvidence.cs'), (Join-Path $base 'src\ExcelReport.cs')) `
        -ReferencedAssemblies @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll', 'System.Xml.dll', 'System.IO.Compression.dll')
}
function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
}
function Event-Xml([string]$User, [string]$Sid, [string]$Path, [datetime]$Stamp,
    [string]$Mask = '0x2', [string]$Computer = 'FILE01.example.test', [long]$Record = 100) {
    $time = $Stamp.ToUniversalTime().ToString('o')
    $pathXml = [Security.SecurityElement]::Escape($Path)
    @"
<Event xmlns="http://schemas.microsoft.com/win/2004/08/events/event">
<System><Provider Name="Microsoft-Windows-Security-Auditing"/><EventID>4663</EventID><TimeCreated SystemTime="$time"/><EventRecordID>$Record</EventRecordID><Channel>Security</Channel><Computer>$Computer</Computer></System>
<EventData>
<Data Name="ObjectType">File</Data><Data Name="ObjectName">$pathXml</Data>
<Data Name="SubjectUserName">$User</Data><Data Name="SubjectDomainName">EXAMPLE</Data><Data Name="SubjectUserSid">$Sid</Data><Data Name="AccessMask">$Mask</Data>
</EventData></Event>
"@
}

$root = Join-Path ([IO.Path]::GetTempPath()) ('work-track-writer-' + [guid]::NewGuid().ToString('N'))
try {
    [void][IO.Directory]::CreateDirectory($root)
    $stamp = [datetime]::UtcNow.AddHours(-1)
    $doc = Join-Path $root 'quote.xlsx'
    $zipStream = [IO.File]::Open($doc, [IO.FileMode]::CreateNew)
    try {
        $zip = [IO.Compression.ZipArchive]::new($zipStream, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $entry = $zip.CreateEntry('docProps/core.xml')
            $writer = [IO.StreamWriter]::new($entry.Open())
            try {
                $writer.Write('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/"><cp:lastModifiedBy>Office Display Name</cp:lastModifiedBy><dcterms:modified>2026-12-01T15:20:00Z</dcterms:modified></cp:coreProperties>')
            } finally { $writer.Dispose() }
        } finally { $zip.Dispose() }
    } finally { $zipStream.Dispose() }
    $cad = Join-Path $root 'design.dip'
    [IO.File]::WriteAllText($cad, 'sample')
    [IO.File]::SetLastWriteTimeUtc($doc, $stamp)
    [IO.File]::SetLastWriteTimeUtc($cad, $stamp)

    $options = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::All, [datetime]::Today, [datetime]::Today, $false, $true, $null)
    $result = [WorkTrack.Scanner]::Run($options, [WorkTrack.ScanProgress]::new(), [Threading.CancellationToken]::None)
    $office = @($result.Files | Where-Object Name -eq 'quote.xlsx')[0]
    $engineering = @($result.Files | Where-Object Name -eq 'design.dip')[0]
    Assert-True ($office.DocumentLastSavedBy -eq 'Office Display Name') 'Office metadata read without launching Office'
    Assert-True ($office.DocumentStatus -eq 'Embedded metadata (unverified)') 'Office evidence explicitly unverified'
    Assert-True ($office.DocumentModifiedUtc.ToString('yyyy-MM-dd') -eq '2026-12-01') 'Embedded timestamp distinct from file timestamp'
    Assert-True ($engineering.DocumentStatus -eq 'Unsupported format') 'Unsupported file never invents document identity'
    Assert-True ($office.AuditStatus -eq 'Audit not configured' -and [string]::IsNullOrEmpty($office.AuditWriter)) 'Owner or metadata never used as audited writer'
    Assert-True ($office.SavedByCandidate -eq 'Office Display Name' -and $office.SavedByEvidence -eq 'Office metadata (unverified)') 'Candidate labeled as unverified Office metadata'
    Assert-True ($engineering.SavedByCandidate -eq 'Unknown') 'Unknown candidate for arbitrary file without audit evidence'

    $settings = [WorkTrack.AuditOptions]::new('FILE01', 'D:\Shares\Engineering', '', 120)
    $write = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'joe' 'S-1-5-21-1' 'D:\Shares\Engineering\design.dip' $stamp))
    $append = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'joe' 'S-1-5-21-1' 'D:\Shares\Engineering\design.dip' ($stamp.AddSeconds(5)) '0x4' 'FILE01' 101))
    $read = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'reader' 'S-1-5-21-2' 'D:\Shares\Engineering\design.dip' $stamp '0x1'))
    $metadata = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'attributes' 'S-1-5-21-4' 'D:\Shares\Engineering\design.dip' $stamp '0x100'))
    $wrongPath = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'other' 'S-1-5-21-3' 'D:\Shares\Other\design.dip' $stamp))
    $wrongServer = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'other' 'S-1-5-21-3' 'D:\Shares\Engineering\design.dip' $stamp '0x2' 'FILE02'))
    $stale = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'other' 'S-1-5-21-3' 'D:\Shares\Engineering\design.dip' ($stamp.AddHours(-1))))
    Assert-True ($null -eq $read -and $null -eq $metadata) 'Reads and attribute-only activity are excluded'
    Assert-True ($write.Account -eq 'EXAMPLE\joe') 'Account parsed from named event fields'
    [WorkTrack.AuditEvidence]::Correlate($result, $root, $settings, [WorkTrack.AuditWrite[]]@($write, $append, $wrongPath, $wrongServer, $stale), [Threading.CancellationToken]::None)
    Assert-True ($engineering.AuditWriter -eq 'EXAMPLE\joe' -and $engineering.AuditRecordId -eq '101') 'Exact-path matching, timestamp window, server and newest same-account record'
    Assert-True ($engineering.AuditStatus -eq 'Correlated server write') 'Correlated evidence'
    Assert-True ($engineering.SavedByCandidate -eq 'EXAMPLE\joe' -and $engineering.SavedByEvidence -eq 'Server write (correlated)') 'Candidate correctly prioritizes server evidence'
    Assert-True ($office.AuditStatus -eq 'No matching audited write' -and [string]::IsNullOrEmpty($office.AuditWriter)) 'Office display name not substituted'
    $conflict = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'jane' 'S-1-5-21-2' 'D:\Shares\Engineering\design.dip' ($stamp.AddSeconds(1))))
    [WorkTrack.AuditEvidence]::Correlate($result, $root, $settings, [WorkTrack.AuditWrite[]]@($write, $conflict), [Threading.CancellationToken]::None)
    Assert-True ($engineering.AuditStatus -eq 'Conflicting audited accounts' -and [string]::IsNullOrEmpty($engineering.AuditWriter)) 'Conflicting accounts are not guessed'
    Assert-True ($engineering.SavedByCandidate -eq 'Unknown' -and $engineering.SavedByEvidence -eq 'Audit conflict') 'Conflicting evidence remains unknown in the review column'
    $officeA = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'joe' 'S-1-5-21-1' 'D:\Shares\Engineering\quote.xlsx' $stamp))
    $officeB = [WorkTrack.AuditEvidence]::ParseWriteEvent((Event-Xml 'jane' 'S-1-5-21-2' 'D:\Shares\Engineering\quote.xlsx' $stamp))
    [WorkTrack.AuditEvidence]::Correlate($result, $root, $settings, [WorkTrack.AuditWrite[]]@($officeA, $officeB), [Threading.CancellationToken]::None)
    Assert-True ($office.SavedByCandidate -eq 'Unknown' -and $office.DocumentLastSavedBy -eq 'Office Display Name') 'Conflicting audit accounts cannot be resolved by unverified document metadata'
    $missingLog = [WorkTrack.AuditOptions]::new('FILE01', 'D:\Shares\Engineering', (Join-Path $root 'missing.evtx'), 120)
    $options = [WorkTrack.ScanOptions]::new($root, [WorkTrack.ScanMode]::All, [datetime]::Today, [datetime]::Today, $false, $false, $missingLog)
    $unavailable = [WorkTrack.Scanner]::Run($options, [WorkTrack.ScanProgress]::new(), [Threading.CancellationToken]::None)
    Assert-True ($unavailable.Progress.Issues -gt 0) 'Audit read failures reported'
    Assert-True (@($unavailable.Files | Where-Object AuditStatus -eq 'Audit unavailable or incomplete').Count -eq 2) 'No attribution on unavailable log'
    Assert-True (@($unavailable.Files | Where-Object DocumentStatus -eq 'Not requested').Count -eq 2) 'Metadata can be disabled'
    Write-Host 'All writer evidence tests passed.'
}
finally {
    if ([IO.Directory]::Exists($root)) { Remove-Item -LiteralPath $root -Recurse -Force }
}
