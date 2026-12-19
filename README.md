# Work Track

A lightweight, read-only Windows file-review utility for mapped network drives, UNC shares and local folders. Find files modified during a selected date range, or files that have not been modified since a cutoff.

**Version 0.1.0 — initial testing release.** Windows PowerShell 5.1 is the launcher; a C# Win32 scanning engine and Windows Forms review interface are compiled at startup. No third-party runtime, administrator rights, database or installer is required. Your organization may require script approval or signing.

## Quick start

1. Clone or download the repository ZIP and extract it. Keep the `src` folder next to the script.
2. Double-click `Start-Work-Track.cmd`, or run this in **Windows PowerShell 5.1**:
   ```powershell
   .\Work-Track.ps1
   ```
3. Enter a mapped folder (e.g. `X:\Engineering`) or UNC path (e.g. `\\server\share\Engineering`), or select Browse.
4. Select the date range or cutoff, leave **Read file owner** enabled if needed, then click **Scan**.
5. Click a file type to narrow the results, click a column to sort, or search the name/path/owner/type. Click **Export CSV** to export the currently displayed rows.

The initial date range is the last 30 calendar days, including today. All dates are interpreted in the user's Windows local time zone; a range includes both selected days in full. **Before date** means strictly before midnight at the start of the cutoff day. **All files** disables date filtering.

Double-click a file or press **Show folder** to select it in Explorer without opening its contents. Use **Copy path** to copy the full filename.

If PowerShell execution policy blocks a downloaded script, consult your IT administrator. This project does not modify execution policy or bypass organizational restrictions. You can check the policy with `Get-ExecutionPolicy -List` and inspect the source before asking for approval.

## Columns

| Column | Meaning |
| --- | --- |
| File name | Name including extension |
| Folder path | Parent directory on the local or network drive |
| File owner | Windows security account or raw owner SID, when available |
| Date modified | File system last-write timestamp displayed in local time |
| Type | Lowercase extension, including a separate no-extension group |
| Size | File's logical length, not allocated disk space |
| Owner status | Resolved, SID only, Unavailable or Not requested |

The left panel lists file types, counts and sizes among **all date-matching files**, even when a type or search filter is active. The review pane initially sorts by newest modification date. CSV export includes both local and UTC timestamps, exact byte size, owner status, and the full path. Reports use UTF-8 with BOM and quote/escape text; formula-like cells are prefixed with an apostrophe for safer Excel viewing. Reports do not overwrite existing files.

### Ownership is not the last modifier

The NTFS/security owner may be the creator, a service account, an administrator, a group or a subsequently assigned owner. It is **not evidence of who last edited the file**. Ordinary filesystem enumeration does not provide that identity. Actual last-modifier tracking would need a separately authorized source (for example, existing server-side file auditing configured to record writes), and may not be available retrospectively. Office document metadata is another distinct field, not a reliable filesystem audit trail.

## Command-line mode

Provide `-CsvPath` to run without the review window.

```powershell
# Files modified during November 2026 (inclusive)
.\Work-Track.ps1 -Path 'X:\Engineering' -Mode Range `
  -From '2026-11-01' -To '2026-11-30' -CsvPath '.\November.csv'

# Files not modified on or after September 1
.\Work-Track.ps1 -Path '\\server\share\Engineering' -Mode Before `
  -From '2026-09-01' -CsvPath '.\NeedsReview.csv'

# Fast scan without owner lookup
.\Work-Track.ps1 -Path 'X:\Engineering' -Mode All -NoOwner `
  -CsvPath '.\AllFiles.csv'
```

Choose a new CSV filename in an existing output folder (preferably outside the scanned tree). If issues occur, CLI mode writes a separate `<report>-issues.csv`. Exit codes: 0 = clean completion, 2 = completed with warnings/skipped reparse entries, 1 = terminating error (for example an inaccessible root when launched using `powershell.exe -File`). GUI mode has a separate issue viewer and export.

## Design

- **Native enumeration**: uses Unicode `FindFirstFileExW` / `FindNextFileW` with basic metadata and a larger fetch request; retries without the large-fetch flag if unsupported. Timestamps and file sizes come directly from enumerated directory entries rather than separate per-file queries.
- **Owner lookup**: optional, performed only on date matches using `GetNamedSecurityInfoW` with the owner-only flag. SID-to-account translations are cached. Owner reads remain potentially expensive over SMB. Use the no-owner option for a fast initial survey.
- **Network-safe behavior**: does not request write access, open file contents, modify ACLs, delete files, or change timestamps. Explicit CSV export writes only to a user-selected new file. Access-denied folders and owner failures are reported; if the root cannot be opened it is not presented as an empty successful scan.
- **Recursion**: an explicit directory stack prevents call-stack problems. Descendant reparse entries (including junctions, symbolic links, and some cloud/DFS entries) are skipped and counted to avoid cycles and unintended traversal outside the selected tree.
- **Interface**: a worker thread performs scanning while the Windows Forms UI shows live counts and a folder path. The results list is virtualized. Cancellation is cooperative; an outstanding SMB or security lookup may delay it. Cancelled scans retain their partial results and clearly display that status.
- The scanner recognizes long nested Windows paths using the extended-length Win32 path namespace. Owner retrieval and Explorer behavior may still vary by SMB implementation and Windows configuration.
- The scan is a point-in-time inventory, not a live watcher or a transactional snapshot. Files can change while a scan is running; timestamps reflect what the server returns. Matched records are held in memory (not a persistent index). The issue viewer retains the first 10,000 issue details and separately counts all issues. Very large scans and slow links still require real-world performance testing.

## Development and testing

```powershell
powershell.exe -NoProfile -STA -File .\tests\Scanner.Tests.ps1
```

The Windows GitHub Actions workflow tests native enumeration, nested directories, date boundaries, extension grouping, security owner, inaccessible/empty roots, cancellation, CSV escaping/non-overwrite, junction avoidance, and GUI construction. Actual SMB performance and the interactive GUI should also be tested on your Windows workstation.

```text
Work-Track.ps1
Start-Work-Track.cmd
src/
  Scanner.cs
  MainForm.cs
tests/
  Scanner.Tests.ps1
.github/workflows/
  windows-tests.yml
```

### References

- [FindFirstFileExW](https://learn.microsoft.com/windows/win32/api/fileapi/nf-fileapi-findfirstfileexw)
- [GetNamedSecurityInfoW](https://learn.microsoft.com/windows/win32/api/aclapi/nf-aclapi-getnamedsecurityinfow)
- [Windows event 4663 — audited object access](https://learn.microsoft.com/windows/security/threat-protection/auditing/event-4663)

Work Track is an original utility focused on modification-date review; it does not incorporate WinDirStat code or assets.
