# Work Track

**Version 0.3.0** — a straightforward, read-only Windows file activity browser for engineering folders, mapped network drives and local drives.

## How to use

1. Download or clone the repository and keep the `src` directory alongside the launcher.
2. Double-click **Start-Work-Track.cmd** (Windows PowerShell 5.1).
3. Enter or browse to the network folder, for example `X:\Engineering` or `\\server\share\Engineering`.
4. Select the **From** and **To** dates using the calendar dropdowns, then click **Scan**.
5. Review the matching files. Click any column to sort, optionally filter by file type or search, and export the displayed records to CSV.

Both selected dates are inclusive, using the local Windows calendar and time zone. The default is the most recent 30 calendar days including today. All accessible subfolders are included; junctions and other reparse entries are skipped to avoid loops and unexpected traversal.

## Results

| Column | Information |
| --- | --- |
| File name | File name including extension |
| Folder path | Full parent directory |
| Date modified | Last-write timestamp in local time |
| Last saved by | Candidate from an available writer evidence source, or Unknown |
| Writer evidence | Correlated server write, unverified Office metadata, conflict, unavailable or no audit match |
| File owner | Windows security owner, separate from the editor |
| Type | File extension |
| Size | File length |

The file type dropdown shows counts for all date-matching records. Search filters by file name, folder, writer, evidence, owner or extension. Double-click a row to locate the file in Explorer without opening it; right-click for the full path or detailed evidence. Changing the folder, dates or settings requires a new scan before exporting.

### Last saved by

Work Track prefers a correlated authenticated server write when available. Otherwise it uses the embedded editing name from supported modern Office documents, clearly labeled **Office metadata (unverified)**. Conflicting audited accounts remain **Unknown**; file ownership is never substituted for the editor.

For other files, Windows doesn't expose the last editor through ordinary directory metadata. Actual attribution requires existing server-side evidence. Configure it under **Settings...** when IT has provided the necessary access or an EVTX export. See [Windows Server writer auditing](docs/Writer-Audit.md) for setup and limitations.

A correlated write is evidence of a file-write operation, not proof of a completed save. Save-by-rename behavior and audit retention can make attribution impossible. Missing evidence is not a reason to guess.

## Export

**Export CSV** writes the currently displayed rows to a new file, with exact byte sizes, local and UTC timestamps, full paths, and detailed owner, audit and Office evidence. Export uses UTF-8 with BOM and neutralizes formula-like text fields for safer Excel review. Existing files are never overwritten.

### Command line (optional)

```powershell
.\Work-Track.ps1 -Path 'X:\Engineering' -From '2026-11-01' -To '2026-11-30' -CsvPath '.\November.csv'
```

Omit `-CsvPath` to open the GUI with the supplied folder and dates. Use `-NoOwner` or `-NoDocumentMetadata` for a quicker scan. Existing headless `-Mode Before` and `-Mode All` remain supported for automation; the desktop app is date-range only. See `Get-Help .\Work-Track.ps1` for parameters.

## Design and privacy

- Windows PowerShell 5.1 launches an original Windows Forms app and compiles the C# native scanning engine on startup; no third-party packages or admin privileges are normally required for file listing.
- Native Unicode Windows enumeration obtains timestamps and file sizes in batches. Owner queries and optional embedded document metadata reads happen only on date-matching files.
- Scans run in the background with progress and cooperative cancellation. A pending network request can delay cancellation. The virtual results list avoids creating an interface row for every file up front.
- The scanner requests only read access and does not change file contents, permissions or last-write timestamps. Optional read activity can affect access timestamps under Windows policy.
- No elevation, file-server policy changes, passwords, database, cloud upload or persistent monitoring are required. Server Security log access must be separately authorized. Audit settings are kept only in the running app.
- Access failures and skipped entries are counted, with exportable issue details. A cancelled scan can display/export partial results; an inaccessible root is not reported as an empty successful scan.
- Date-matching records are held in memory. A scan is not a transactional snapshot; files may change during it.

## Windows tests

```powershell
powershell.exe -NoProfile -STA -File .\tests\Scanner.Tests.ps1
powershell.exe -NoProfile -STA -File .\tests\WriterEvidence.Tests.ps1
```

GitHub Actions runs native scanning, date boundary, ownership, CSV, junction, cancellation, GUI construction, and writer evidence tests. Live network performance, full interactive layout, and live audit access still require workstation testing.

## License

[MIT License](LICENSE).
