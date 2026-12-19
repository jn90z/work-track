# Work Track

A lightweight, read-only Windows file-review utility for mapped network drives, UNC shares and local folders. Find files modified during a selected date range, or files that have not been modified since a cutoff.

**Version 0.2.0 — writer evidence and file review.** Windows PowerShell 5.1 is the launcher; a C# Win32 scanning engine and Windows Forms review interface are compiled at startup. No third-party runtime, database or installer is required. Directory scanning normally requires only existing read access; reading Security audit logs requires separately authorized access. Your organization may require script approval or signing.

## Quick start

1. Clone or download the repository ZIP and extract it. Keep the `src` folder next to the script.
2. Double-click `Start-Work-Track.cmd`, or run this in **Windows PowerShell 5.1**:
   ```powershell
   .\Work-Track.ps1
   ```
3. Enter a mapped folder (e.g. `X:\Engineering`) or UNC path (e.g. `\\server\share\Engineering`), or select Browse.
4. Select the date range or cutoff. Leave **Read file owner** and **Office last-saved-by metadata** enabled if needed. For authenticated write evidence, set up **Writer audit...** as described below, then click **Scan**.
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
| Audited writer | Account from a correlated server-side write event; blank when attribution is unavailable or ambiguous |
| Audit status | Whether a write was correlated, missing, conflicting, unavailable, cancelled, or not configured |
| Document last saved by | Unverified embedded Office editing name, when present |
| Document metadata status | Whether embedded metadata was found, unavailable, unsupported or not requested |
| Date modified | File system last-write timestamp displayed in local time |
| Type | Lowercase extension, including a separate no-extension group |
| Size | File's logical length, not allocated disk space |
| Owner status | Resolved, SID only, Unavailable or Not requested |

The left panel lists file types, counts and sizes among **all date-matching files**, even when a type or search filter is active. The review pane initially sorts by newest modification date. CSV export includes both local and UTC timestamps, exact byte size, owner status, full path, audit event UTC time/computer/record ID/SID/object path/source/tolerance, and embedded document last editor/time/status. Reports use UTF-8 with BOM and quote/escape text; formula-like cells are prefixed with an apostrophe for safer Excel viewing. Reports do not overwrite existing files.

## Who last saved a file?

Work Track distinguishes three sources: **audited writer** (server Security log), **document last saved by** (embedded metadata), and **file owner** (security descriptor). They are never used as substitutes for one another.

### Windows server audit — applies to CAD, PDF, Office and every other file type

Windows Server can record authenticated accounts that use file-write access when successful File System auditing and a matching audit entry (SACL) are already configured. This is the primary way to attribute writes to arbitrary files across the SMB share. A file timestamp alone does not contain the account that modified it.

**Ask your IT team:**

- Which actual Windows server hosts the share (not just a DFS alias)?
- What server-local directory exactly corresponds to the mapped folder you intend to scan? For example, client `X:\Engineering` might correspond to `D:\Shares\Engineering` on FILE01.
- Is successful File System auditing enabled, and are the in-scope folders configured to audit successful file data writes/appends with inheritance?
- Can IT provide scoped, authorized read access to the Security log or export the relevant Security log events to an EVTX file? How far back do retained events go?

Work Track does not enable auditing, modify folder SACLs, request elevated credentials or install services. Have IT configure and approve any changes to server audit policy; audit volume, retention and employee privacy must be considered.

In the GUI, select your scan folder, click **Writer audit...**, enter the actual file server computer name and matching server-local folder, and optionally browse to an IT-provided Security EVTX export. Leave EVTX blank to read the remote Security log with your current Windows credentials. Verify the path mapping, then scan. Changing the scan folder requires confirmation of a new mapping.

The tool reads existing Security event 4663 records from the time range represented by matched files. It filters for file-data write/append access, matches the server and exact path, and correlates the event timestamp to the last-write timestamp within a configurable ±120-second default window (1–900 seconds). If one account qualifies, the latest qualifying event from that account is displayed, with its record ID, time, server, SID and path in CSV. Multiple qualifying accounts are flagged as **Conflicting audited accounts** and no writer is assigned.

**Interpretation:** "Correlated server write" is evidence of a recorded file-data write, not a guarantee that it is the user who completed the last save. Network/application behavior, timestamp preservation, service accounts, temporary-file replacement/renames, clock differences and log retention can prevent reliable attribution. Events referencing other paths, stale events, read-only events, attribute-only writes and events from other servers are excluded. No matching event means unknown, not that nobody edited the file. Auditing cannot reconstruct missing past events. Direct remote reading requires authorized access and appropriate event-log RPC connectivity. EVTX export should be made by trusted IT staff and kept private.

### Embedded Office metadata — supplementary

For modern Office ZIP-based formats (Word, Excel, PowerPoint, Visio, including supported macro-enabled formats), Work Track reads only the conventional `docProps/core.xml` package entry and extracts `lastModifiedBy` and the embedded modification time without launching Office or executing macros. This is an application-supplied name, can be stale or changed, and is not a verified Windows account. Old binary Office formats, PDF and arbitrary CAD formats are not assumed to contain a reliable last editor. Disable this option for a faster audit-only scan; encrypted or malformed Office packages may show unavailable metadata.

The NTFS/security owner may be a creator, service account, administrator, group or subsequently assigned owner. Ownership is **not evidence of who last saved the file**.

## Command-line mode

Provide `-CsvPath` to run without the review window.

```powershell
# Files modified during November 2026 (inclusive)
.\Work-Track.ps1 -Path 'X:\Engineering' -Mode Range `
  -From '2026-11-01' -To '2026-11-30' -CsvPath '.\November.csv'

# Files not modified on or after September 1
.\Work-Track.ps1 -Path '\\server\share\Engineering' -Mode Before `
  -From '2026-09-01' -CsvPath '.\NeedsReview.csv'

# Fast scan without owner or document lookup
.\Work-Track.ps1 -Path 'X:\Engineering' -Mode All -NoOwner -NoDocumentMetadata `
  -CsvPath '.\AllFiles.csv'
```

For an authorized Windows audit query:

```powershell
.\Work-Track.ps1 -Path 'X:\Engineering' -Mode Range `
  -From '2026-11-01' -To '2026-11-30' `
  -AuditServer 'FILE01' -AuditServerRoot 'D:\Shares\Engineering' `
  -CsvPath '.\November-writers.csv'

# Or use an existing Security log export from that same server
.\Work-Track.ps1 -Path 'X:\Engineering' -Mode All `
  -AuditServer 'FILE01' -AuditServerRoot 'D:\Shares\Engineering' `
  -AuditEvtx '.\FILE01-Security.evtx' -AuditToleranceSeconds 120 `
  -CsvPath '.\AuditReview.csv'
```

The paths and server name above are examples; IT must confirm the real mapping. Ensure the supplied server name matches the computer recorded in events (short hostname or FQDN).

Choose a new CSV filename in an existing output folder (preferably outside the scanned tree). If issues occur, CLI mode writes a separate `<report>-issues.csv`. Exit codes: 0 = clean completion, 2 = completed with warnings/skipped reparse entries, 1 = terminating error (for example an inaccessible root when launched using `powershell.exe -File`). GUI mode has a separate issue viewer and export.

## Design

- **Native enumeration**: uses Unicode `FindFirstFileExW` / `FindNextFileW` with basic metadata and a larger fetch request; retries without the large-fetch flag if unsupported. Timestamps and file sizes come directly from enumerated directory entries rather than separate per-file queries.
- **Owner lookup**: optional, performed only on date matches using `GetNamedSecurityInfoW` with the owner-only flag. SID-to-account translations are cached. Owner reads remain potentially expensive over SMB. Use the no-owner option for a fast initial survey.
- **Network-safe behavior**: does not request write access, modify ACLs, delete files, or change last-write timestamps. Optional Office metadata reads open matching supported files in read-only mode with read/write/delete sharing; audit mode reads existing Security events. Normal read activity may affect last-access metadata according to Windows policy. Explicit CSV export writes only to a user-selected new file. Access-denied folders and owner failures are reported; if the root cannot be opened it is not presented as an empty successful scan.
- **Recursion**: an explicit directory stack prevents call-stack problems. Descendant reparse entries (including junctions, symbolic links, and some cloud/DFS entries) are skipped and counted to avoid cycles and unintended traversal outside the selected tree.
- **Interface**: a worker thread performs scanning while the Windows Forms UI shows live counts and a folder path. The results list is virtualized. Cancellation is cooperative; an outstanding SMB or security lookup may delay it. Cancelled scans retain their partial results and clearly display that status.
- The scanner recognizes long nested Windows paths using the extended-length Win32 path namespace. Owner retrieval and Explorer behavior may still vary by SMB implementation and Windows configuration.
- The scan is a point-in-time inventory, not a live watcher or a transactional snapshot. Files can change while a scan is running; timestamps reflect what the server returns. Matched records are held in memory (not a persistent index). The issue viewer retains the first 10,000 issue details and separately counts all issues. Very large scans and slow links still require real-world performance testing.

## Development and testing

```powershell
powershell.exe -NoProfile -STA -File .\tests\Scanner.Tests.ps1
```

The Windows GitHub Actions workflow also tests embedded Office metadata, event parsing, correlation, conflicting accounts, and a missing log. It tests native enumeration, nested directories, date boundaries, extension grouping, security owner, inaccessible/empty roots, cancellation, CSV escaping/non-overwrite, junction avoidance, and GUI construction. Actual SMB performance and the interactive GUI should also be tested on your Windows workstation.

```text
Work-Track.ps1
Start-Work-Track.cmd
src/
  Scanner.cs
  MainForm.cs
  WriterEvidence.cs
tests/
  Scanner.Tests.ps1
  WriterEvidence.Tests.ps1
.github/workflows/
  windows-tests.yml
```

### References

- [FindFirstFileExW](https://learn.microsoft.com/windows/win32/api/fileapi/nf-fileapi-findfirstfileexw)
- [GetNamedSecurityInfoW](https://learn.microsoft.com/windows/win32/api/aclapi/nf-aclapi-getnamedsecurityinfow)
- [Windows event 4663 — audited object access](https://learn.microsoft.com/windows/security/threat-protection/auditing/event-4663)

## License

[MIT License](LICENSE) — the existing license and original copyright notice are retained.

Work Track is an original utility focused on modification-date review; it does not incorporate WinDirStat code or assets.
