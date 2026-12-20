using System;
using System.Threading;

namespace WorkTrack
{
    // Compiled only by the performance test with the real scanner sources.
    public static class PerformanceHarness
    {
        public static bool PreviewSnapshotsAreStable()
        {
            var progress = new ScanProgress(true);
            var baseRecord = new FileRecord { Name = "one.txt", OwnerStatus = "Pending", DocumentStatus = "Not requested", AuditStatus = "Audit not configured" };
            progress.PublishDiscovered(baseRecord);
            var first = progress.ReadPreview(0, 0, 1);
            var enriched = baseRecord.Copy();
            enriched.Owner = "EXAMPLE\\editor"; enriched.OwnerStatus = "Resolved";
            progress.PublishEnriched(0, enriched);
            var second = progress.ReadPreview(first.NextDiscovery, first.NextUpdate, 1);
            var late = progress.ReadPreview(0, 0, 1);
            bool valid = first.Discovered.Length == 1 && first.Discovered[0].File.OwnerStatus == "Pending" &&
                second.Discovered.Length == 0 && second.Updated.Length == 1 &&
                second.Updated[0].Index == 0 && second.Updated[0].File.OwnerStatus == "Resolved" &&
                late.Discovered[0].File.OwnerStatus == "Resolved";
            progress.ReleasePreview();
            return valid && progress.ReadPreview(0, 0, 1).Discovered.Length == 0;
        }

        // Exercise cancellation before a metadata worker starts without timing-sensitive sleeps.
        public static bool CancelledMetadataIsMarked()
        {
            var result = new ScanResult { Progress = new ScanProgress(true) };
            var file = new FileRecord { Folder = @"C:\test", Name = "one.docx", Extension = ".docx",
                Owner = "", OwnerStatus = "Pending", DocumentLastSavedBy = "", DocumentStatus = "Pending",
                AuditWriter = "", AuditStatus = "Audit not configured" };
            result.Files.Add(file); result.Progress.PublishDiscovered(file);
            Interlocked.Increment(ref result.Progress.metadataTotal);
            var options = new ScanOptions(@"C:\test", ScanMode.All, DateTime.Today, DateTime.Today, true, true, null, 2);
            using (var cancel = new CancellationTokenSource())
            {
                cancel.Cancel();
                Scanner.Enrich(options, result, cancel.Token);
            }
            var snapshot = result.Progress.ReadPreview(0, 0, 1);
            return result.Progress.MetadataCompleted == 0 && result.Progress.PeakMetadataWorkers == 0 &&
                result.Files[0].OwnerStatus == "Cancelled; not read" && result.Files[0].OwnerDisplay == "Cancelled" && result.Files[0].DocumentStatus == "Cancelled; not read" &&
                result.Files[0].SavedByCandidate == "Unknown" && snapshot.Updated[0].File.OwnerStatus == "Cancelled; not read" &&
                file.OwnerStatus == "Pending";
        }
    }
}
