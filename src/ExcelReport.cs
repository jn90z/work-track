using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace WorkTrack
{
    // A dependency-free, read-only snapshot in the standard XLSX package format.
    // Strings are inline text (never formulas), dates and ordinary sizes are numeric.
    public static class ExcelReports
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string Pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const int MaxDataRows = 1048571;
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static readonly string[] Tabs = { "Summary", "Files", "By editor", "By folder", "By extension", "Issues" };
        private static readonly Regex EscapeToken = new Regex("_x[0-9a-fA-F]{4}_", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        public static void Write(string path, IList<FileRecord> rows, ScanOptions options, ScanResult result, string filters)
        {
            if (rows == null || options == null || result == null || result.Progress == null) throw new ArgumentNullException("report");
            if (result.RootFailed) throw new InvalidOperationException("Cannot export an inaccessible root.");
            if (rows.Count > MaxDataRows || result.Issues.Count > MaxDataRows)
                throw new InvalidOperationException("Too many rows for one Excel worksheet. Use CSV or narrow the results.");
            // Build statistics from precisely the same rows as the detail sheet.
            var editors = rows.GroupBy(f => Tuple.Create(f.SavedByCandidate, f.SavedByEvidence)).OrderByDescending(g => g.Count())
                .ThenBy(g => g.Key.Item1, StringComparer.OrdinalIgnoreCase).ThenBy(g => g.Key.Item2, StringComparer.Ordinal).ToList();
            var folders = rows.GroupBy(f => f.Folder ?? "", StringComparer.OrdinalIgnoreCase).OrderByDescending(g => g.Count())
                .ThenBy(g => g.Key, StringComparer.OrdinalIgnoreCase).ToList();
            var types = rows.GroupBy(f => f.Extension ?? "", StringComparer.OrdinalIgnoreCase).OrderByDescending(g => g.Count())
                .ThenBy(g => g.Key, StringComparer.OrdinalIgnoreCase).ToList();
            var progress = result.Progress;
            int server = rows.Count(f => f.SavedByEvidence == "Server write (correlated)");
            int office = rows.Count(f => f.SavedByEvidence == "Office metadata (unverified)");
            string state = result.Cancelled ? "Cancelled - partial results" :
                result.MatchLimitReached ? "Preview limit reached - partial results" :
                result.DiscoveryStopped ? "Discovery stopped early - partial results" : progress.Issues > 0 || progress.Skipped > 0 || (options.Audit != null && rows.Any(f => f.AuditStatus != "Correlated server write")) ? "Completed with warnings or attribution gaps" : "Completed";
            FileStream stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
            try
            {
                using (stream)
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Create))
                {
                    Package(zip);
                    using (var s = new Sheet(zip, 1, "Work Track - activity report", "Summary", new double[] { 40, 100 }, false, false))
                    {
                        s.Header("Report details", "Value");
                        s.Row("Scanned folder", options.Root);
                        s.Row("Date selection", options.Mode == ScanMode.All ? "All dates" : options.Mode == ScanMode.Before ?
                            "Before " + options.From.ToString("yyyy-MM-dd", Inv) : options.From.ToString("yyyy-MM-dd", Inv) + " through " + options.To.ToString("yyyy-MM-dd", Inv) + " (inclusive, local)");
                        s.Row("Report generated (local)", DateTime.Now);
                        s.Row("Export scope", String.IsNullOrWhiteSpace(filters) ? "All matching files" : filters);
                        s.Row("Scan status", state);
                        s.Row("Files exported", rows.Count);
                        s.Row("Matches in scan (before filters)", result.Files.Count);
                        s.Row("Files examined (scan-wide)", progress.Files);
                        s.Row("Folders represented", folders.Count);
                        s.Row("File types represented", types.Count);
                        s.Row("Total size (bytes)", rows.Sum(f => (decimal)f.Bytes));
                        s.Row("Correlated server write candidates", server);
                        s.Row("Office metadata candidates (unverified)", office);
                        s.Row("Unknown / pending / other evidence", rows.Count - server - office);
                        s.Row("Scan issues (scan-wide)", progress.Issues);
                        s.Row("Issue details retained (scan-wide)", result.Issues.Count);
                        s.Row("Skipped reparse entries (scan-wide)", progress.Skipped);
                        s.Row("Owner lookup failures (scan-wide)", progress.OwnerFailures);
                        s.Row("Scan duration (seconds)", Math.Round(progress.ElapsedSeconds, 2));
                        s.Row("Attribution", "A correlated server write is not proof of a completed save.");
                        s.Row("Office metadata", "Embedded editor names are unverified; ownership is not editor identity.");
                        s.Row("Report scope", "Counts are a fixed snapshot of the exported rows. Issues describe the scan performed.");
                        if (result.IsPartial) s.Row("Coverage", "Partial results only; additional matching files may exist. Not a full daily report.");
                    }
                    using (var s = new Sheet(zip, 2, "Matching files", "Files", new double[] { 40, 64, 23, 32, 34, 30, 14, 19, 75, 23, 29, 32, 36, 23, 28, 20, 34, 75, 42, 18, 35, 23, 36 }, true, true))
                    {
                        s.Header("File name", "Folder path", "Modified (local)", "Last saved by (candidate)", "Writer evidence", "File owner", "Extension", "Size (bytes)", "Full path", "Modified (UTC)", "Owner status", "Audited writer", "Audit status", "Audit write (UTC)", "Audit computer", "Audit record ID", "Audit account SID", "Audit object path", "Audit source", "Audit window (s)", "Document last saved by", "Document modified (UTC)", "Document metadata status");
                        foreach (var f in rows)
                            s.Row(f.Name, f.Folder, f.ModifiedLocal, f.SavedByCandidate, f.SavedByEvidence, f.Owner, f.Extension, f.Bytes, f.FullPath,
                                f.ModifiedUtc, f.OwnerStatus, f.AuditWriter, f.AuditStatus, f.AuditWriteUtc, f.AuditComputer, f.AuditRecordId,
                                f.AuditSid, f.AuditObjectPath, f.AuditSource, f.AuditWindowSeconds, f.DocumentLastSavedBy, f.DocumentModifiedUtc, f.DocumentStatus);
                    }
                    using (var s = new Sheet(zip, 3, "Files by editor candidate", "By editor", new double[] { 36, 46, 18, 18 }, true, false))
                    {
                        s.Header("Last saved by (candidate)", "Writer evidence", "Files", "Share of export");
                        foreach (var g in editors) s.Row(g.Key.Item1, g.Key.Item2, g.Count(), new Share(g.Count(), rows.Count));
                    }
                    using (var s = new Sheet(zip, 4, "Files by parent folder", "By folder", new double[] { 100, 18, 22, 18 }, true, false))
                    {
                        s.Header("Folder path", "Files", "Size (bytes)", "Share of export");
                        foreach (var g in folders) s.Row(g.Key, g.Count(), g.Sum(f => (decimal)f.Bytes), new Share(g.Count(), rows.Count));
                    }
                    using (var s = new Sheet(zip, 5, "Files by extension", "By extension", new double[] { 26, 18, 22, 18 }, true, false))
                    {
                        s.Header("Extension", "Files", "Size (bytes)", "Share of export");
                        foreach (var g in types) s.Row(g.Key.Length == 0 ? "(no extension)" : g.Key, g.Count(), g.Sum(f => (decimal)f.Bytes), new Share(g.Count(), rows.Count));
                    }
                    using (var s = new Sheet(zip, 6, "Scan issues (whole scan)", "Issues", new double[] { 75, 30, 16, 90 }, true, false))
                    {
                        s.Header("Path", "Operation", "Win32 code", "Message");
                        foreach (var i in result.Issues) s.Row(i.Path, i.Operation, i.Code, i.Message);
                    }
                }
            }
            catch
            {
                // Only delete a partial workbook that this call successfully created.
                try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { }
                throw;
            }
        }

        private struct Share
        {
            internal readonly double Value;
            internal Share(int count, int total) { Value = total == 0 ? 0 : (double)count / total; }
        }
        private static void Part(ZipArchive zip, string path, string xml)
        {
            using (var w = new StreamWriter(zip.CreateEntry(path).Open(), new UTF8Encoding(false))) w.Write(xml);
        }
        private static void Package(ZipArchive zip)
        {
            var types = new StringBuilder("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            var book = new StringBuilder("<workbook xmlns=\"" + Ns + "\" xmlns:r=\"" + Rel + "\"><bookViews><workbookView activeTab=\"0\"/></bookViews><sheets>");
            var rels = new StringBuilder("<Relationships xmlns=\"" + Pkg + "\">");
            for (int i = 1; i <= Tabs.Length; i++)
            {
                types.AppendFormat(Inv, "<Override PartName=\"/xl/worksheets/sheet{0}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>", i);
                book.AppendFormat(Inv, "<sheet name=\"{0}\" sheetId=\"{1}\" r:id=\"rId{1}\"/>", Tabs[i - 1], i);
                rels.AppendFormat(Inv, "<Relationship Id=\"rId{0}\" Type=\"{1}/worksheet\" Target=\"worksheets/sheet{0}.xml\"/>", i, Rel);
            }
            Part(zip, "[Content_Types].xml", types.Append("</Types>").ToString());
            Part(zip, "_rels/.rels", "<Relationships xmlns=\"" + Pkg + "\"><Relationship Id=\"rId1\" Type=\"" + Rel + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Part(zip, "xl/workbook.xml", book.Append("</sheets></workbook>").ToString());
            Part(zip, "xl/_rels/workbook.xml.rels", rels.Append("<Relationship Id=\"rIdStyles\" Type=\"" + Rel + "/styles\" Target=\"styles.xml\"/></Relationships>").ToString());
            Part(zip, "xl/styles.xml", Styles());
        }

        // Styles: 0 normal, 1 title, 2 header, 3 integer, 4 date, 5 share, 6 decimal.
        private static string Styles()
        {
            return "<styleSheet xmlns=\"" + Ns + "\"><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd hh:mm:ss\"/></numFmts>" +
                "<fonts count=\"3\"><font><sz val=\"10\"/><color rgb=\"FF243746\"/><name val=\"Calibri\"/></font>" +
                "<font><b/><sz val=\"14\"/><color rgb=\"FF233B50\"/><name val=\"Calibri\"/></font>" +
                "<font><b/><sz val=\"10\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font></fonts>" +
                "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF233B50\"/><bgColor indexed=\"64\"/></patternFill></fill></fills>" +
                "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"7\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
                "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\"/>" +
                "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                "<xf numFmtId=\"10\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>";
        }

        private sealed class Sheet : IDisposable
        {
            private readonly XmlWriter x;
            private readonly bool filter;
            private readonly int columns;
            private int row;
            internal Sheet(ZipArchive zip, int id, string title, string subtitle, double[] widths, bool autoFilter, bool freezeName)
            {
                filter = autoFilter; columns = widths.Length;
                x = XmlWriter.Create(zip.CreateEntry("xl/worksheets/sheet" + id + ".xml").Open(),
                    new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = true });
                Start("worksheet"); Start("sheetViews"); Start("sheetView"); Attr("workbookViewId", "0"); Attr("showGridLines", "0");
                if (filter)
                {
                    Start("pane"); if (freezeName) Attr("xSplit", "2"); Attr("ySplit", "5");
                    Attr("topLeftCell", freezeName ? "C6" : "A6"); Attr("activePane", freezeName ? "bottomRight" : "bottomLeft"); Attr("state", "frozen"); End();
                }
                End(); End();
                Start("sheetFormatPr"); Attr("defaultRowHeight", "15"); End();
                Start("cols"); Column(1, 2); for (int i = 0; i < widths.Length; i++) Column(i + 2, widths[i]); End();
                Start("sheetData"); row = 1; WriteRow(1, new object[] { title }); WriteRow(0, new object[] { subtitle }); row = 4;
            }
            private void Start(string name) { x.WriteStartElement(name, Ns); }
            private void End() { x.WriteEndElement(); }
            private void Attr(string name, string value) { x.WriteAttributeString(name, value); }
            private void Column(int n, double width)
            {
                Start("col"); Attr("min", n.ToString(Inv)); Attr("max", n.ToString(Inv)); Attr("width", width.ToString(Inv)); Attr("customWidth", "1"); End();
            }
            internal void Header(params string[] cells) { WriteRow(2, cells); }
            internal void Row(params object[] cells) { WriteRow(0, cells); }
            private void WriteRow(int style, object[] cells)
            {
                row++; Start("row"); Attr("r", row.ToString(Inv));
                if (style == 1 || style == 2) { Attr("ht", style == 1 ? "23" : "20"); Attr("customHeight", "1"); }
                for (int i = 0; i < cells.Length; i++) Cell(i + 2, cells[i], style);
                End();
            }
            private void Cell(int column, object value, int style)
            {
                if (value == null) return;
                string content; bool number = false;
                if (value is DateTime)
                {
                    DateTime date = (DateTime)value;
                    if (date.Year >= 1900)
                    {
                        // Excel's historical fictitious leap day precedes March 1900.
                        double serial = date.ToOADate() - (date < new DateTime(1900, 3, 1) ? 1 : 0);
                        content = serial.ToString("R", Inv); style = 4; number = true;
                    }
                    else content = date.ToString("yyyy-MM-dd HH:mm:ss", Inv);
                }
                else if (value is Share) { content = ((Share)value).Value.ToString("R", Inv); style = 5; number = true; }
                else if (value is double) { content = ((double)value).ToString("R", Inv); style = 6; number = true; }
                else if (value is int || value is long || value is decimal)
                {
                    decimal n = Convert.ToDecimal(value, Inv);
                    content = n.ToString(Inv);
                    // Excel preserves only 15 significant digits; retain larger integers as exact text.
                    if (Math.Abs(n) <= 999999999999999m) { style = 3; number = true; }
                }
                else content = Convert.ToString(value, Inv);
                Start("c"); Attr("r", ColName(column) + row.ToString(Inv)); Attr("s", style.ToString(Inv));
                if (number) { Start("v"); x.WriteString(content); End(); }
                else
                {
                    Attr("t", "inlineStr"); Start("is"); Start("t");
                    x.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    x.WriteString(SafeText(content)); End(); End();
                }
                End();
            }
            public void Dispose()
            {
                using (x)
                {
                    End(); if (filter) { Start("autoFilter"); Attr("ref", "B5:" + ColName(columns + 1) + row.ToString(Inv)); End(); }
                    End();
                }
            }
        }
        private static string ColName(int column)
        {
            string s = ""; while (column > 0) { column--; s = (char)('A' + column % 26) + s; column /= 26; } return s;
        }
        // OOXML treats literal _xNNNN_ sequences as encoded characters; escape their underscore.
        // Preserve valid Unicode and encode illegal XML code units rather than failing an entire report.
        private static string SafeText(string value)
        {
            value = value ?? "";
            if (value.Length > 32767) value = value.Substring(0, Char.IsHighSurrogate(value[32766]) ? 32766 : 32767);
            value = EscapeToken.Replace(value, m => "_x005F_" + m.Value.Substring(1));
            var b = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (Char.IsHighSurrogate(c) && i + 1 < value.Length && Char.IsLowSurrogate(value[i + 1])) { b.Append(c); b.Append(value[++i]); }
                else if (c == '\r' || !XmlConvert.IsXmlChar(c)) b.Append("_x").Append(((int)c).ToString("X4", Inv)).Append('_');
                else b.Append(c);
            }
            return b.ToString();
        }
    }
}
