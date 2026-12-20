using System;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace WorkTrack
{
    public enum ScanMode { Range, Before, All }
    public enum ScanStage { Ready, Enumerating, Enriching, Auditing, Completed }

    public sealed class ScanOptions
    {
        public string Root { get; private set; }
        public ScanMode Mode { get; private set; }
        public DateTime From { get; private set; }
        public DateTime To { get; private set; }
        public bool IncludeOwner { get; private set; }
        public bool IncludeDocumentMetadata { get; private set; }
        public AuditOptions Audit { get; private set; }
        public const int DefaultMetadataWorkers = 4, MaxMetadataWorkers = 8;
        public int MetadataWorkers { get; private set; }
        public int MatchLimit { get; private set; }
        private readonly DateTime startUtc, endUtc;

        public ScanOptions(string root, ScanMode mode, DateTime from, DateTime to, bool includeOwner)
            : this(root, mode, from, to, includeOwner, true, null) { }

        public ScanOptions(string root, ScanMode mode, DateTime from, DateTime to, bool includeOwner,
            bool includeDocumentMetadata, AuditOptions audit)
            : this(root, mode, from, to, includeOwner, includeDocumentMetadata, audit, DefaultMetadataWorkers) { }

        public ScanOptions(string root, ScanMode mode, DateTime from, DateTime to, bool includeOwner,
            bool includeDocumentMetadata, AuditOptions audit, int metadataWorkers)
            : this(root, mode, from, to, includeOwner, includeDocumentMetadata, audit, metadataWorkers, 0) { }

        public ScanOptions(string root, ScanMode mode, DateTime from, DateTime to, bool includeOwner,
            bool includeDocumentMetadata, AuditOptions audit, int metadataWorkers, int matchLimit)
        {
            if (String.IsNullOrWhiteSpace(root)) throw new ArgumentException("Choose a folder first.");
            if (!Enum.IsDefined(typeof(ScanMode), mode)) throw new ArgumentOutOfRangeException("mode");
            Root = Normalize(root);
            Mode = mode;
            From = DateTime.SpecifyKind(from.Date, DateTimeKind.Local);
            To = DateTime.SpecifyKind(to.Date, DateTimeKind.Local);
            IncludeOwner = includeOwner;
            IncludeDocumentMetadata = includeDocumentMetadata; Audit = audit;
            if (metadataWorkers < 1 || metadataWorkers > MaxMetadataWorkers)
                throw new ArgumentOutOfRangeException("metadataWorkers", "Choose 1–8 metadata workers.");
            MetadataWorkers = metadataWorkers;
            if (matchLimit < 0) throw new ArgumentOutOfRangeException("matchLimit");
            MatchLimit = matchLimit; // 0 means all matches.
            if (mode == ScanMode.Range && To < From) throw new ArgumentException("End date must be on or after start date.");
            startUtc = mode == ScanMode.All ? DateTime.MinValue : From.ToUniversalTime();
            endUtc = mode == ScanMode.Range ? To.AddDays(1).ToUniversalTime() : DateTime.MaxValue;
        }

        internal static string Normalize(string root)
        {
            string path = root.Trim().Replace('/', '\\');
            if (path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) path = @"\\" + path.Substring(8);
            else if (path.StartsWith(@"\\?\")) path = path.Substring(4);
            if (path.StartsWith(@"\\.\")) throw new ArgumentException("Device paths are not supported.");
            if (!(path.StartsWith(@"\\") || (path.Length >= 3 && Char.IsLetter(path[0]) && path[1] == ':' && path[2] == '\\')))
                throw new ArgumentException("Use a full drive path (e.g. X:\\Engineering) or a UNC share.");
            // Preserve long absolute paths without .NET Framework's legacy MAX_PATH check.
            // Resolve dot segments explicitly, including the share/drive root.
            string prefix;
            string remainder;
            if (path.StartsWith(@"\\"))
            {
                string[] parts = path.Substring(2).Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length < 2 || parts[0] == "." || parts[0] == ".." || parts[1] == "." || parts[1] == "..")
                    throw new ArgumentException("UNC paths must include a server and share.");
                prefix = @"\\" + parts[0] + "\\" + parts[1] + "\\";
                remainder = String.Join("\\", parts, 2, parts.Length - 2);
            }
            else { prefix = path.Substring(0, 3); remainder = path.Substring(3); }
            var segments = new List<string>();
            foreach (string part in remainder.Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (part == ".") continue;
                if (part == "..")
                {
                    if (segments.Count == 0) throw new ArgumentException("Path traverses above its root.");
                    segments.RemoveAt(segments.Count - 1);
                }
                else segments.Add(part);
            }
            if (path.IndexOfAny(new[] { '*', '?', '"', '<', '>', '|', '\0' }) >= 0 ||
                prefix.Substring(path.StartsWith(@"\\") ? 0 : 2).Contains(":") ||
                segments.Exists(delegate(string s) { return s.Contains(":"); }))
                throw new ArgumentException("Use a folder path, not wildcards or an alternate data stream.");
            return prefix + String.Join("\\", segments.ToArray());
        }

        public bool Matches(DateTime modifiedUtc)
        {
            if (Mode == ScanMode.All) return true;
            if (Mode == ScanMode.Before) return modifiedUtc < startUtc;
            return modifiedUtc >= startUtc && modifiedUtc < endUtc;
        }
    }

    public sealed class FileRecord
    {
        public string Folder { get; internal set; }
        public string Name { get; internal set; }
        public string Extension { get; internal set; }
        public string Owner { get; internal set; }
        public string OwnerStatus { get; internal set; }
        public string OwnerDisplay
        {
            get { return !String.IsNullOrEmpty(Owner) ? Owner : OwnerStatus == "Cancelled; not read" ? "Cancelled" :
                String.IsNullOrEmpty(OwnerStatus) ? "Unknown" : OwnerStatus; }
        }
        public string DocumentLastSavedBy { get; internal set; }
        public DateTime? DocumentModifiedUtc { get; internal set; }
        public string DocumentStatus { get; internal set; }
        public string AuditWriter { get; internal set; }
        public DateTime? AuditWriteUtc { get; internal set; }
        public string AuditRecordId { get; internal set; }
        public string AuditComputer { get; internal set; }
        public string AuditStatus { get; internal set; }
        public string AuditSid { get; internal set; }
        public string AuditObjectPath { get; internal set; }
        public string AuditSource { get; internal set; }
        public int? AuditWindowSeconds { get; internal set; }
        public DateTime ModifiedUtc { get; internal set; }
        public long Bytes { get; internal set; }
        public string FullPath { get { return Scanner.Join(Folder, Name); } }
        public DateTime ModifiedLocal { get { return ModifiedUtc.ToLocalTime(); } }
        internal FileRecord Copy() { return (FileRecord)MemberwiseClone(); }
        internal bool NeedsMetadata { get { return OwnerStatus == "Pending" || DocumentStatus == "Pending"; } }

        // A single convenient review field, always accompanied by its evidence.
        // Conflicting server evidence is never resolved using application metadata.
        public string SavedByCandidate
        {
            get
            {
                if (AuditStatus == "Correlated server write" && !String.IsNullOrWhiteSpace(AuditWriter)) return AuditWriter;
                if (AuditStatus == "Conflicting audited accounts") return "Unknown";
                if (!String.IsNullOrWhiteSpace(DocumentLastSavedBy)) return DocumentLastSavedBy;
                return AuditStatus == "Audit pending" || DocumentStatus == "Pending" ? "Pending" : "Unknown";
            }
        }
        public string SavedByEvidence
        {
            get
            {
                if (AuditStatus == "Correlated server write" && !String.IsNullOrWhiteSpace(AuditWriter)) return "Server write (correlated)";
                if (AuditStatus == "Conflicting audited accounts") return "Audit conflict";
                if (!String.IsNullOrWhiteSpace(DocumentLastSavedBy)) return "Office metadata (unverified)";
                if (DocumentStatus == "Pending" && AuditStatus != "Audit pending") return "Document metadata pending";
                if (DocumentStatus == "Cancelled; not read" && AuditStatus == "Audit not configured") return "Document metadata cancelled";
                return String.IsNullOrWhiteSpace(AuditStatus) ? "Unknown" : AuditStatus;
            }
        }
    }

    public sealed class ScanIssue
    {
        public string Path { get; internal set; }
        public string Operation { get; internal set; }
        public int Code { get; internal set; }
        public string Message { get; internal set; }
    }

    public sealed class PreviewRow
    {
        public int Index { get; internal set; }
        public FileRecord File { get; internal set; }
    }

    public sealed class PreviewBatch
    {
        public PreviewRow[] Discovered { get; internal set; }
        public PreviewRow[] Updated { get; internal set; }
        public int NextDiscovery { get; internal set; }
        public int NextUpdate { get; internal set; }
    }

    public sealed class ScanProgress
    {
        internal long files, directories, matches, issues, skipped, ownerFailures, metadataTotal, metadataCompleted;
        private int activeMetadata, peakMetadata, workerLimit, stage, finishDiscoveryRequested;
        // Independent of cancellation: stop discovering new paths, but still enrich found files.
        public void RequestFinishDiscovery() { Interlocked.Exchange(ref finishDiscoveryRequested, 1); }
        public bool FinishDiscoveryRequested { get { return Volatile.Read(ref finishDiscoveryRequested) != 0; } }
        private long startTicks, enumerationEndTicks, finishTicks;
        public long Files { get { return Interlocked.Read(ref files); } }
        public long Directories { get { return Interlocked.Read(ref directories); } }
        public long Matches { get { return Interlocked.Read(ref matches); } }
        public long Issues { get { return Interlocked.Read(ref issues); } }
        public long Skipped { get { return Interlocked.Read(ref skipped); } }
        public long OwnerFailures { get { return Interlocked.Read(ref ownerFailures); } }
        public long MetadataTotal { get { return Interlocked.Read(ref metadataTotal); } }
        public long MetadataCompleted { get { return Interlocked.Read(ref metadataCompleted); } }
        public int MetadataWorkers { get { return Volatile.Read(ref workerLimit); } }
        public int ActiveMetadataWorkers { get { return Volatile.Read(ref activeMetadata); } }
        public int PeakMetadataWorkers { get { return Volatile.Read(ref peakMetadata); } }
        public ScanStage Stage { get { return (ScanStage)Volatile.Read(ref stage); } }
        public double ElapsedSeconds { get { return Seconds(Interlocked.Read(ref finishTicks)); } }
        public double EnumerationSeconds { get { return Seconds(Interlocked.Read(ref enumerationEndTicks)); } }
        public double FilesPerSecond { get { double time = EnumerationSeconds; return time > 0 ? Files / time : 0; } }
        private volatile string currentFolder = "";
        public string CurrentFolder { get { return currentFolder; } internal set { currentFolder = value; } }

        // Preview storage is opt-in and holds only row references plus one changed index per
        // enriched row. Published records are never subsequently mutated by a worker.
        private readonly object previewLock = new object();
        private List<FileRecord> previewRows;
        private List<int> previewChanges;
        public ScanProgress() : this(false) { }
        public ScanProgress(bool enablePreview)
        {
            if (enablePreview) { previewRows = new List<FileRecord>(); previewChanges = new List<int>(); }
        }
        private double Seconds(long end)
        {
            long start = Interlocked.Read(ref startTicks);
            if (start == 0) return 0;
            if (end == 0) end = Stopwatch.GetTimestamp();
            return Math.Max(0, (double)(end - start) / Stopwatch.Frequency);
        }
        internal void Begin(int workers)
        {
            if (Interlocked.CompareExchange(ref startTicks, Stopwatch.GetTimestamp(), 0) != 0)
                throw new InvalidOperationException("Use a new ScanProgress for each scan.");
            Volatile.Write(ref workerLimit, workers); SetStage(ScanStage.Enumerating);
        }
        internal void SetStage(ScanStage value) { Volatile.Write(ref stage, (int)value); }
        internal void EndEnumeration() { Interlocked.CompareExchange(ref enumerationEndTicks, Stopwatch.GetTimestamp(), 0); }
        internal void Finish()
        {
            EndEnumeration(); Interlocked.Exchange(ref finishTicks, Stopwatch.GetTimestamp()); SetStage(ScanStage.Completed);
        }
        internal void BeginMetadata()
        {
            int active = Interlocked.Increment(ref activeMetadata);
            int previous;
            do { previous = Volatile.Read(ref peakMetadata); if (previous >= active) break; }
            while (Interlocked.CompareExchange(ref peakMetadata, active, previous) != previous);
        }
        internal void EndMetadata(bool attempted)
        {
            if (attempted) Interlocked.Increment(ref metadataCompleted);
            Interlocked.Decrement(ref activeMetadata);
        }
        internal void PublishDiscovered(FileRecord file)
        {
            lock (previewLock) { if (previewRows != null) previewRows.Add(file); }
        }
        internal void PublishEnriched(int index, FileRecord file)
        {
            lock (previewLock)
            {
                if (previewRows == null) return;
                previewRows[index] = file; previewChanges.Add(index);
            }
        }

        // Consumer cursors avoid copying the whole results list on each UI tick.
        // Changed indices can precede discovery; a later discovery returns the latest snapshot.
        public PreviewBatch ReadPreview(int discoveryCursor, int updateCursor, int limit)
        {
            if (discoveryCursor < 0 || updateCursor < 0 || limit < 1 || limit > 8192)
                throw new ArgumentOutOfRangeException("limit", "Use non-negative cursors and a batch size of 1–8192.");
            lock (previewLock)
            {
                if (previewRows == null) return new PreviewBatch { Discovered = new PreviewRow[0], Updated = new PreviewRow[0],
                    NextDiscovery = discoveryCursor, NextUpdate = updateCursor };
                if (discoveryCursor > previewRows.Count || updateCursor > previewChanges.Count)
                    throw new ArgumentException("Preview cursor exceeds published results.");
                int count = Math.Min(limit, previewRows.Count - discoveryCursor);
                var discovered = new PreviewRow[count];
                for (int i = 0; i < count; i++) discovered[i] = new PreviewRow { Index = discoveryCursor + i, File = previewRows[discoveryCursor + i] };
                int changes = Math.Min(limit, previewChanges.Count - updateCursor);
                var updated = new PreviewRow[changes];
                for (int i = 0; i < changes; i++)
                {
                    int index = previewChanges[updateCursor + i];
                    updated[i] = new PreviewRow { Index = index, File = previewRows[index] };
                }
                return new PreviewBatch { Discovered = discovered, Updated = updated, NextDiscovery = discoveryCursor + count, NextUpdate = updateCursor + changes };
            }
        }
        public void ReleasePreview()
        {
            lock (previewLock) { previewRows = null; previewChanges = null; }
        }
    }

    public sealed class ScanResult
    {
        public readonly List<FileRecord> Files = new List<FileRecord>();
        public readonly List<ScanIssue> Issues = new List<ScanIssue>();
        public ScanProgress Progress { get; internal set; }
        public bool Cancelled { get; internal set; }
        public bool RootFailed { get; internal set; }
        public bool MatchLimitReached { get; internal set; }
        public bool DiscoveryStopped { get; internal set; }
        public bool IsPartial { get { return Cancelled || MatchLimitReached || DiscoveryStopped; } }
    }

    public static class Scanner
    {
        private const uint DirectoryAttribute = 0x10, ReparseAttribute = 0x400;
        private const int FileNotFound = 2, NoMoreFiles = 18, NotSupported = 50, InvalidParameter = 87;
        private const int IssueLimit = 10000;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct FindData
        {
            public uint Attributes;
            public uint CreationLow, CreationHigh, AccessLow, AccessHigh, WriteLow, WriteHigh;
            public uint SizeHigh, SizeLow, Reserved0, Reserved1;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string AlternateName;
        }

        private sealed class FindHandle : Microsoft.Win32.SafeHandles.SafeHandleZeroOrMinusOneIsInvalid
        {
            public FindHandle() : base(true) { }
            protected override bool ReleaseHandle() { return FindClose(handle); }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, ExactSpelling = true)]
        private static extern FindHandle FindFirstFileExW(string path, int infoLevel, out FindData data, int searchOp, IntPtr filter, int flags);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FindNextFileW(FindHandle handle, out FindData data);
        [DllImport("kernel32.dll", SetLastError = true, ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FindClose(IntPtr handle);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, ExactSpelling = true)]
        private static extern uint GetFileAttributesW(string path);
        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern uint GetNamedSecurityInfoW(string name, uint objectType, uint info,
            out IntPtr owner, IntPtr group, IntPtr dacl, IntPtr sacl, out IntPtr descriptor);
        [DllImport("kernel32.dll", ExactSpelling = true)]
        private static extern IntPtr LocalFree(IntPtr ptr);

        internal static string Join(string folder, string name)
        {
            return folder.EndsWith("\\", StringComparison.Ordinal) ? folder + name : folder + "\\" + name;
        }

        internal static string Native(string path)
        {
            return path.StartsWith(@"\\") ? @"\\?\UNC\" + path.Substring(2) : @"\\?\" + path;
        }

        internal static void Issue(ScanResult result, string path, string operation, int code, string message)
        {
            Interlocked.Increment(ref result.Progress.issues);
            lock (result.Issues)
            {
                if (result.Issues.Count < IssueLimit)
                    result.Issues.Add(new ScanIssue { Path = path, Operation = operation, Code = code, Message = message ?? new Win32Exception(code).Message });
            }
        }

        private static void Owner(FileRecord file, ScanResult result, ConcurrentDictionary<string, Lazy<string>> cache)
        {
            IntPtr sid, descriptor;
            uint code = GetNamedSecurityInfoW(file.FullPath.Length < 260 ? file.FullPath : Native(file.FullPath),
                1, 1, out sid, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, out descriptor);
            try
            {
                if (code != 0 || sid == IntPtr.Zero)
                {
                    file.OwnerStatus = code == 5 ? "Access denied" : "Unavailable";
                    Interlocked.Increment(ref result.Progress.ownerFailures);
                    Issue(result, file.FullPath, "Read owner", (int)code, code == 0 ? "No owner SID returned." : null);
                    return;
                }
                var securityId = new SecurityIdentifier(sid);
                string key = securityId.Value;
                Lazy<string> resolved;
                if (!cache.TryGetValue(key, out resolved))
                    resolved = cache.GetOrAdd(key, delegate(string ignored) {
                        return new Lazy<string>(delegate {
                            try { return securityId.Translate(typeof(NTAccount)).Value; }
                            catch (IdentityNotMappedException) { return key; }
                            catch (SystemException) { return key; }
                        }, LazyThreadSafetyMode.ExecutionAndPublication);
                    });
                string account = resolved.Value;
                file.Owner = account;
                file.OwnerStatus = account == key ? "SID only" : "Resolved";
            }
            finally { if (descriptor != IntPtr.Zero) LocalFree(descriptor); }
        }

        public static ScanResult Run(ScanOptions options, ScanProgress progress, CancellationToken token)
        {
            if (options == null) throw new ArgumentNullException("options");
            var result = new ScanResult { Progress = progress ?? new ScanProgress() };
            result.Progress.Begin(options.MetadataWorkers);
            try
            {
                if (!token.IsCancellationRequested) Enumerate(options, result, token);
                result.Progress.EndEnumeration();
                if (!result.RootFailed) Enrich(options, result, token);
                if (!result.RootFailed && options.Audit != null && result.Files.Count != 0)
                {
                    // Keep previously published snapshots immutable while audit evidence is correlated.
                    for (int i = 0; i < result.Files.Count; i++) result.Files[i] = result.Files[i].Copy();
                    result.Progress.SetStage(ScanStage.Auditing);
                    AuditEvidence.Read(result, options, token);
                }
                return result;
            }
            finally { result.Cancelled = token.IsCancellationRequested; result.Progress.Finish(); }
        }

        private static void Enumerate(ScanOptions options, ScanResult result, CancellationToken token)
        {
            var pending = new Stack<string>();
            // Validate selected root. A share root may reject GetFileAttributes on some SMB servers;
            // directory enumeration below is authoritative for such roots.
            if (!options.Root.StartsWith(@"\\") || !options.Root.EndsWith("\\", StringComparison.Ordinal))
            {
                uint attributes = GetFileAttributesW(Native(options.Root));
                if (attributes == UInt32.MaxValue)
                {
                    int error = Marshal.GetLastWin32Error();
                    Issue(result, options.Root, "Open root", error, null);
                    result.RootFailed = true; return;
                }
                if ((attributes & DirectoryAttribute) == 0)
                {
                    Issue(result, options.Root, "Open root", 0, "The selected path is not a directory.");
                    result.RootFailed = true; return;
                }
            }
            pending.Push(options.Root);
            while (pending.Count > 0 && !token.IsCancellationRequested)
            {
                if (result.Progress.FinishDiscoveryRequested) { result.DiscoveryStopped = true; return; }
                string folder = pending.Pop();
                result.Progress.CurrentFolder = folder;
                Interlocked.Increment(ref result.Progress.directories);
                FindData data;
                string pattern = Join(Native(folder), "*");
                // Request basic metadata and larger batches; retry without the flag if unsupported.
                FindHandle handle = FindFirstFileExW(pattern, 1, out data, 0, IntPtr.Zero, 2);
                int firstError = Marshal.GetLastWin32Error();
                if (handle.IsInvalid && (firstError == InvalidParameter || firstError == NotSupported))
                {
                    handle.Dispose();
                    handle = FindFirstFileExW(pattern, 1, out data, 0, IntPtr.Zero, 0);
                    firstError = Marshal.GetLastWin32Error();
                }
                using (handle)
                {
                    if (handle.IsInvalid)
                    {
                        if (firstError != FileNotFound && firstError != NoMoreFiles)
                        {
                            Issue(result, folder, "Enumerate folder", firstError, null);
                            if (folder == options.Root) result.RootFailed = true;
                        }
                        continue;
                    }

                    do
                    {
                        if (token.IsCancellationRequested) break;
                        if (result.Progress.FinishDiscoveryRequested) { result.DiscoveryStopped = true; return; }
                        if (data.Name == "." || data.Name == "..") continue;
                        if ((data.Attributes & ReparseAttribute) != 0)
                        {
                            // Never follow junctions, symlinks or other reparse entries into new trees.
                            Interlocked.Increment(ref result.Progress.skipped);
                            continue;
                        }
                        if ((data.Attributes & DirectoryAttribute) != 0)
                        {
                            pending.Push(Join(folder, data.Name));
                            continue;
                        }
                        Interlocked.Increment(ref result.Progress.files);
                        DateTime utc;
                        try { utc = DateTime.FromFileTimeUtc(((long)data.WriteHigh << 32) | data.WriteLow); }
                        catch (ArgumentOutOfRangeException)
                        {
                            Issue(result, Join(folder, data.Name), "Read timestamp", 0, "Invalid last-write timestamp.");
                            continue;
                        }
                        if (!options.Matches(utc)) continue;
                        int dot = data.Name.LastIndexOf('.');
                        string extension = dot >= 0 && dot < data.Name.Length - 1 ? data.Name.Substring(dot) : "";
                        var file = new FileRecord
                        {
                            Folder = folder, Name = data.Name,
                            Extension = String.IsNullOrEmpty(extension) ? "" : extension.ToLowerInvariant(),
                            ModifiedUtc = utc, Bytes = ((long)data.SizeHigh << 32) | data.SizeLow,
                            Owner = "", OwnerStatus = options.IncludeOwner ? "Pending" : "Not requested",
                            DocumentLastSavedBy = "", DocumentStatus = !options.IncludeDocumentMetadata ? "Not requested" :
                                DocumentEvidence.Supports(extension) ? "Pending" : "Unsupported format",
                            AuditWriter = "", AuditRecordId = "", AuditComputer = "", AuditSid = "", AuditObjectPath = "",
                            AuditSource = options.Audit == null ? "" : (options.Audit.EventLogPath.Length == 0 ? "Live Security log" : "EVTX export"),
                            AuditWindowSeconds = options.Audit == null ? (int?)null : options.Audit.ToleranceSeconds,
                            AuditStatus = options.Audit == null ? "Audit not configured" : "Audit pending"
                        };
                        result.Files.Add(file);
                        if (file.NeedsMetadata) Interlocked.Increment(ref result.Progress.metadataTotal);
                        Interlocked.Increment(ref result.Progress.matches);
                        result.Progress.PublishDiscovered(file);
                        if (options.MatchLimit > 0 && result.Files.Count >= options.MatchLimit)
                        {
                            // Conservatively mark partial even if this happens to be the final match.
                            result.MatchLimitReached = true; return;
                        }
                    }
                    while (FindNextFileW(handle, out data));
                    // Capture last error immediately after the native call, before any further native work.
                    int nextError = Marshal.GetLastWin32Error();
                    if (!token.IsCancellationRequested && nextError != NoMoreFiles)
                        Issue(result, folder, "Continue enumeration", nextError, null);
                }
            }
        }

        internal static void Enrich(ScanOptions options, ScanResult result, CancellationToken token)
        {
            if (result.Progress.MetadataTotal == 0) return;
            result.Progress.SetStage(ScanStage.Enriching);
            result.Progress.CurrentFolder = "Reading matching file metadata";
            var ownerCache = new ConcurrentDictionary<string, Lazy<string>>(StringComparer.Ordinal);
            // Parallel.For uses a bounded number of workers, not a task per file. Keep
            // the source list read-only while workers create and publish snapshots.
            var enriched = new FileRecord[result.Files.Count];
            try
            {
                if (!token.IsCancellationRequested)
                    Parallel.For(0, result.Files.Count, new ParallelOptions { MaxDegreeOfParallelism = options.MetadataWorkers, CancellationToken = token },
                        delegate(int index)
                        {
                            var source = result.Files[index];
                            if (!source.NeedsMetadata) return;
                            token.ThrowIfCancellationRequested();
                            var file = source.Copy();
                            result.Progress.BeginMetadata();
                            bool attempted = false;
                            try
                            {
                                if (file.OwnerStatus == "Pending" && !token.IsCancellationRequested)
                                {
                                    try { Owner(file, result, ownerCache); }
                                    catch (Exception ex)
                                    {
                                        file.OwnerStatus = "Unavailable";
                                        Interlocked.Increment(ref result.Progress.ownerFailures);
                                        Issue(result, file.FullPath, "Read owner", 0, ex.Message);
                                    }
                                }
                                if (file.DocumentStatus == "Pending" && !token.IsCancellationRequested)
                                    DocumentEvidence.Read(file, result);
                                attempted = !file.NeedsMetadata;
                                CancelPending(file);
                                enriched[index] = file;
                                result.Progress.PublishEnriched(index, file);
                            }
                            finally { result.Progress.EndMetadata(attempted); }
                        });
            }
            catch (OperationCanceledException) { if (!token.IsCancellationRequested) throw; }
            // Only the scan coordinator writes to the List. Unfinished metadata is
            // explicitly labelled, including rows cancelled before work began.
            for (int i = 0; i < result.Files.Count; i++)
            {
                if (enriched[i] != null) result.Files[i] = enriched[i];
                else if (result.Files[i].NeedsMetadata)
                {
                    var file = result.Files[i].Copy();
                    CancelPending(file);
                    result.Files[i] = file;
                    result.Progress.PublishEnriched(i, file);
                }
            }
        }

        private static void CancelPending(FileRecord file)
        {
            if (file.OwnerStatus == "Pending") file.OwnerStatus = "Cancelled; not read";
            if (file.DocumentStatus == "Pending") file.DocumentStatus = "Cancelled; not read";
        }
    }

    public static class Reports
    {
        // Excel-safe text fields, with RFC 4180 quote escaping and a UTF-8 BOM for Windows Excel.
        private static string Q(string value)
        {
            value = value ?? "";
            string trimmed = value.TrimStart();
            if ((trimmed.Length != 0 && "=+-@".IndexOf(trimmed[0]) >= 0) ||
                (value.Length != 0 && (value[0] == '\t' || value[0] == '\r' || value[0] == '\n')))
                value = "'" + value;
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }
        private static StreamWriter Writer(string path)
        {
            return new StreamWriter(new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None), new UTF8Encoding(true));
        }
        public static void WriteFiles(string path, IEnumerable<FileRecord> files)
        {
            using (var writer = Writer(path))
            {
                writer.WriteLine("Folder Path,File Name,Extension,Owner,Owner Status,Date Modified (Local),Date Modified (UTC),Size (Bytes),Full Path,Last Saved By (Candidate),Writer Evidence,Audited Writer,Audit Status,Audit Write UTC,Audit Computer,Audit Record ID,Audit Account SID,Audit Object Path,Audit Source,Audit Window Seconds,Document Last Saved By,Document Modified UTC,Document Metadata Status");
                foreach (var f in files)
                    writer.WriteLine(String.Join(",", new[] { Q(f.Folder), Q(f.Name), Q(f.Extension), Q(f.Owner),
                        Q(f.OwnerStatus), Q(f.ModifiedLocal.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)),
                        Q(f.ModifiedUtc.ToString("o", CultureInfo.InvariantCulture)), f.Bytes.ToString(CultureInfo.InvariantCulture), Q(f.FullPath),
                        Q(f.SavedByCandidate), Q(f.SavedByEvidence), Q(f.AuditWriter), Q(f.AuditStatus), Q(f.AuditWriteUtc.HasValue ? f.AuditWriteUtc.Value.ToString("o", CultureInfo.InvariantCulture) : ""),
                        Q(f.AuditComputer), Q(f.AuditRecordId), Q(f.AuditSid), Q(f.AuditObjectPath), Q(f.AuditSource),
                        f.AuditWindowSeconds.HasValue ? f.AuditWindowSeconds.Value.ToString(CultureInfo.InvariantCulture) : "", Q(f.DocumentLastSavedBy),
                        Q(f.DocumentModifiedUtc.HasValue ? f.DocumentModifiedUtc.Value.ToString("o", CultureInfo.InvariantCulture) : ""), Q(f.DocumentStatus) }));
            }
        }
        public static void WriteIssues(string path, IEnumerable<ScanIssue> issues)
        {
            using (var writer = Writer(path))
            {
                writer.WriteLine("Path,Operation,Win32 Code,Message");
                foreach (var i in issues) writer.WriteLine(String.Join(",", new[] { Q(i.Path), Q(i.Operation), i.Code.ToString(CultureInfo.InvariantCulture), Q(i.Message) }));
            }
        }
    }
}
