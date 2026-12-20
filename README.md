# Work Track

**Version 0.5.1** — a straightforward, read-only Windows file activity browser for engineering folders, mapped network drives and local drives.

## How to use

1. Download or clone the repository and keep the `src` directory alongside the launcher.
2. Double-click **Start-Work-Track.cmd** (Windows PowerShell 5.1).
3. Enter or browse to the network folder, for example `X:\Engineering` or `\\server\share\Engineering`.
4. Select the **From** and **To** dates using the calendar dropdowns, then click **Scan**.
5. Matching files appear while enumeration is running. Ownership and document metadata are filled in afterward; pending fields are marked. When scanning finishes, click a column to sort, optionally filter by type or search, and export the displayed records to an Excel workbook or CSV.

For a quick ownership/metadata check, click **Preview 100** instead of Scan. It stops after the first 100 matching files in filesystem discovery order (not necessarily the newest 100), then finishes the enabled metadata lookups for those files. While any scan is finding files, **Finish found** stops enumeration and completes metadata for the discovered matches; **Cancel** stops all remaining work. Preview can still take time if matching files are sparse or SMB requests are slow. Partial results are clearly marked and may be exported as Excel workbooks with a coverage warning (CSV is available for non-partial GUI results).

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

Click **Export report...** and select Excel workbook (.xlsx, default) or CSV (.csv). No installation of Excel or third-party reporting package is required to create either format. Exports use the current sorted/filtered, completed scan results without additional reads from the scanned share.

The formatted Excel report includes six worksheets:

| Worksheet | Contents |
| --- | --- |
| Summary | Date range, scanned folder, filters, counts, attribution coverage, scan status and warnings |
| Files | Every exported file and all owner, timestamp and writer evidence fields |
| By editor | File count and share by last-saved-by candidate **and evidence source**, including Unknown |
| By folder | File counts and total bytes by exact parent folder |
| By extension | File counts and total bytes by file type |
| Issues | Retained issue details from the entire scan, even when results are filtered |

Details and breakdowns have frozen headers and filterable columns. Dates and ordinary file sizes are numeric Excel cells; integers beyond Excel's 15-digit precision are exact text. Summary counts are a fixed snapshot, not formulas that recalculate when you edit or filter a workbook. Excel export supports up to 1,048,571 file rows; use CSV for larger exports. Unknown writers are never attributed to a file owner.

**CSV** writes the currently displayed rows to a new file, with exact byte sizes, local and UTC timestamps, full paths, and detailed owner, audit and Office evidence. Export uses UTF-8 with BOM and neutralizes formula-like text fields for safer Excel review. Existing files are never overwritten.

### Command line (optional)

```powershell
.\Work-Track.ps1 -Path 'X:\Engineering' -From '2026-11-01' -To '2026-11-30' -CsvPath '.\November.csv'
```

For a daily Excel report:

```powershell
.\Work-Track.ps1 -Path 'X:\Engineering' -From '2026-12-18' -To '2026-12-18' -ExcelPath '.\Daily.xlsx'
```

Omit both output parameters to open the GUI with the supplied folder and dates. Use `-NoOwner` or `-NoDocumentMetadata` for a quicker scan. `-MetadataWorkers 4` sets the bounded lookup concurrency (1–8; also available in Settings). Existing headless `-Mode Before` and `-Mode All` remain supported for automation; the desktop app is date-range only. See `Get-Help .\Work-Track.ps1` for parameters.

## Design and privacy

- Windows PowerShell 5.1 launches an original Windows Forms app and compiles the C# native scanning engine on startup; no third-party packages or admin privileges are normally required for file listing.
- **Stage 1 — enumerate:** native Unicode Windows enumeration obtains folder names, timestamps, and file sizes in batches and publishes date matches without waiting for file-owner or Office metadata queries.
- **Stage 2 — enrich:** only matching files needing additional metadata are processed with a bounded worker pool (default 4, adjustable 1–8). Unsupported document formats are skipped, and owner SID translations are shared and cached. Existing authorized audit correlation runs after enrichment. Enumeration-only scans skip metadata workers.
- The interface reads bounded batches of discovered rows and immutable metadata snapshots, using a virtual results list. It does not request one network read per interface row. Sorting, filtering and export use the completed in-memory result, without rescanning the drive. During scanning, rows are shown in discovery order; sorting, filtering and export become available when the scan concludes.
- Progress reports elapsed time, enumeration files per second, metadata completion and worker activity. A cancelled scan retains discovered rows, explicitly displays Cancelled instead of Unknown for unfinished owners, labels unfinished metadata, and omits incomplete audit attribution. A pending SMB operation can delay cooperative cancellation. A higher worker count is not necessarily faster; use 1–2 workers on heavily loaded shares.
- The scanner requests only read access and does not change file contents, permissions or last-write timestamps. Optional read activity can affect access timestamps under Windows policy.
- No elevation, file-server policy changes, passwords, database, cloud upload or persistent monitoring are required. Server Security log access must be separately authorized. Audit settings are kept only in the running app.
- Access failures and skipped entries are counted, with exportable issue details. A cancelled scan can display/export partial results; an inaccessible root is not reported as an empty successful scan.
- Date-matching records are held in memory. A scan is not a transactional snapshot; files may change during it.

## Windows tests

```powershell
powershell.exe -NoProfile -STA -File .\tests\Scanner.Tests.ps1
powershell.exe -NoProfile -STA -File .\tests\WriterEvidence.Tests.ps1
powershell.exe -NoProfile -STA -File .\tests\Performance.Tests.ps1
powershell.exe -NoProfile -STA -File .\tests\ExcelReport.Tests.ps1
```

GitHub Actions runs native scanning, date boundary, ownership, CSV, junction, cancellation, GUI construction, writer evidence, staged preview, metadata cancellation, worker bounds, concurrent issue collection, and serial/parallel equivalence tests, and Excel package, details, totals, data types, attribution and empty-report tests. The Excel test generates a fictional sample workbook for review in the CI artifacts. The local test fixture prints timing for 1 and 4 workers and enumeration-only mode; it is not an SMB benchmark. Live network performance, full interactive layout, and live audit access still require workstation testing.

## License

[MIT License](LICENSE).
