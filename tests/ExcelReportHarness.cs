using System;
using System.IO;
using System.Collections.Generic;

namespace WorkTrack
{
    public static class ExcelReportHarness
    {
        public static void MakeReports(string folder)
        {
            var day = new DateTime(2026, 12, 18);
            var options = new ScanOptions(@"X:\Engineering", ScanMode.Range, day, day, true);
            var progress = new ScanProgress();
            progress.files = 12; progress.matches = 5; progress.issues = 1; progress.skipped = 2;
            var result = new ScanResult { Progress = progress };
            for (int i = 0; i < 5; i++)
            {
                var f = new FileRecord {
                    Folder = i < 3 ? @"X:\Engineering\CAD" : @"X:\Engineering\Documentation",
                    Name = new[] { "Board.dwg", "Fixture.step", "=1+1.dwg", "Review.xlsx", "Notes_x0041_.pdf" }[i],
                    Extension = new[] { ".dwg", ".step", ".dwg", ".xlsx", ".pdf" }[i],
                    ModifiedUtc = day.AddHours(i + 12).ToUniversalTime(),
                    Bytes = i == 2 ? 9007199254740993L : (i + 1) * 1000L,
                    Owner = @"EXAMPLE\owner", OwnerStatus = "Resolved",
                    AuditStatus = i < 2 ? "Correlated server write" : i == 2 ? "Conflicting audited accounts" : "No matching write",
                    AuditWriter = i < 2 ? @"EXAMPLE\j.smith" : null,
                    AuditRecordId = i < 2 ? "1234567890123456789" : null,
                    AuditWriteUtc = i < 2 ? (DateTime?)day.AddHours(i + 12).ToUniversalTime() : null,
                    DocumentLastSavedBy = i == 3 ? "=Unverified name" : null,
                    DocumentStatus = i == 3 ? "Read" : "Not supported"
                };
                result.Files.Add(f);
            }
            result.Issues.Add(new ScanIssue { Path = @"X:\Engineering\Restricted", Operation = "Enumerate", Code = 5, Message = "Access denied" });
            ExcelReports.Write(Path.Combine(folder, "WorkTrack-Example.xlsx"), result.Files, options, result, "All matching files");
            ExcelReports.Write(Path.Combine(folder, "Filtered.xlsx"), new List<FileRecord> { result.Files[0], result.Files[2] }, options, result, "Type: .dwg");
            result.MatchLimitReached = true;
            ExcelReports.Write(Path.Combine(folder, "Preview.xlsx"), new List<FileRecord> { result.Files[0], result.Files[2] }, options, result, "Preview");
            result.MatchLimitReached = false;
            result.DiscoveryStopped = true;
            ExcelReports.Write(Path.Combine(folder, "FinishedEarly.xlsx"), new List<FileRecord> { result.Files[0] }, options, result, "Finish found");
            result.DiscoveryStopped = false;
            result.Cancelled = true;
            ExcelReports.Write(Path.Combine(folder, "Empty.xlsx"), new List<FileRecord>(), options, result, "No matching files");
            bool protectedExisting = false;
            try { ExcelReports.Write(Path.Combine(folder, "WorkTrack-Example.xlsx"), result.Files, options, result, "All matching files"); }
            catch (IOException) { protectedExisting = true; }
            if (!protectedExisting) throw new Exception("Existing report was overwritten.");
        }
    }
}
