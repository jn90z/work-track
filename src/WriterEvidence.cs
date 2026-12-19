using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics.Eventing.Reader;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml;
using Microsoft.Win32.SafeHandles;

namespace WorkTrack
{
    // Embedded document authorship is not an authenticated file-system account.
    internal static class DocumentEvidence
    {
        private const string CoreNamespace = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        private const string TermsNamespace = "http://purl.org/dc/terms/";
        private static readonly HashSet<string> Extensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".docx", ".docm", ".dotx", ".dotm", ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm",
            ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".vsdx", ".vsdm"
        };

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, ExactSpelling = true)]
        private static extern SafeFileHandle CreateFileW(string path, uint access, uint share, IntPtr security,
            uint creation, uint flags, IntPtr template);

        public static bool Supports(string extension) { return Extensions.Contains(extension); }

        public static void Read(FileRecord file, ScanResult result)
        {
            if (!Supports(file.Extension)) { file.DocumentStatus = "Unsupported format"; return; }
            file.DocumentStatus = "Metadata unavailable";
            try
            {
                // GENERIC_READ, share read/write/delete, OPEN_EXISTING. Do not launch Office or execute macros.
                using (var handle = CreateFileW(Scanner.Native(file.FullPath), 0x80000000, 7, IntPtr.Zero, 3, 0x80, IntPtr.Zero))
                {
                    if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());
                    using (var stream = new FileStream(handle, FileAccess.Read))
                    using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, false))
                    {
                        var entry = zip.GetEntry("docProps/core.xml");
                        if (entry == null) { file.DocumentStatus = "No core properties"; return; }
                        // Limit XML size to avoid unexpectedly expensive metadata reads on network drives.
                        if (entry.Length > 262144) throw new InvalidDataException("Core metadata exceeds the 256 KiB limit.");
                        using (var entryStream = entry.Open())
                        using (var reader = XmlReader.Create(entryStream, new XmlReaderSettings
                        {
                            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 262144
                        }))
                        {
                            var doc = new XmlDocument { XmlResolver = null };
                            doc.Load(reader);
                            var ns = new XmlNamespaceManager(doc.NameTable);
                            ns.AddNamespace("cp", CoreNamespace); ns.AddNamespace("dcterms", TermsNamespace);
                            var name = doc.SelectSingleNode("/cp:coreProperties/cp:lastModifiedBy", ns);
                            var modified = doc.SelectSingleNode("/cp:coreProperties/dcterms:modified", ns);
                            if (name != null) file.DocumentLastSavedBy = name.InnerText.Trim();
                            DateTimeOffset stamp;
                            if (modified != null && DateTimeOffset.TryParse(modified.InnerText, CultureInfo.InvariantCulture,
                                DateTimeStyles.AssumeUniversal, out stamp)) file.DocumentModifiedUtc = stamp.UtcDateTime;
                            file.DocumentStatus = String.IsNullOrWhiteSpace(file.DocumentLastSavedBy)
                                ? "No embedded last editor" : "Embedded metadata (unverified)";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                file.DocumentStatus = "Unreadable metadata";
                // An unsupported or encrypted Office container is not evidence of a last editor.
                file.DocumentLastSavedBy = ""; file.DocumentModifiedUtc = null;
                Scanner.Issue(result, file.FullPath, "Read document metadata", 0, ex.Message);
            }
        }
    }

    public sealed class AuditOptions
    {
        public string Server { get; private set; }
        public string ServerRoot { get; private set; }
        public string EventLogPath { get; private set; }
        public int ToleranceSeconds { get; private set; }
        public AuditOptions(string server, string serverRoot, string eventLogPath, int toleranceSeconds)
        {
            if (String.IsNullOrWhiteSpace(server)) throw new ArgumentException("Specify the actual Windows file server name.");
            if (String.IsNullOrWhiteSpace(serverRoot)) throw new ArgumentException("Specify the matching server-local folder (e.g. D:\\Shares\\Engineering).");
            Server = server.Trim();
            if (Server.IndexOfAny(new[] { '\\', '/', '*', '?', ' ', '\0' }) >= 0)
                throw new ArgumentException("Use a server computer name, not a share path.");
            ServerRoot = ScanOptions.Normalize(serverRoot);
            if (ServerRoot.StartsWith(@"\\", StringComparison.Ordinal))
                throw new ArgumentException("The server folder must be a server-local drive path, not a UNC share.");
            EventLogPath = String.IsNullOrWhiteSpace(eventLogPath) ? "" : Path.GetFullPath(eventLogPath);
            if (EventLogPath.Length != 0 && !String.Equals(Path.GetExtension(EventLogPath), ".evtx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Select an exported .evtx Security event log.");
            if (toleranceSeconds < 1 || toleranceSeconds > 900) throw new ArgumentOutOfRangeException("toleranceSeconds", "Tolerance must be 1–900 seconds.");
            ToleranceSeconds = toleranceSeconds;
        }
    }

    public sealed class AuditWrite
    {
        public string Computer { get; internal set; }
        public string ObjectName { get; internal set; }
        public string Account { get; internal set; }
        public string Identity { get; internal set; }
        public string Sid { get; internal set; }
        public DateTime TimeUtc { get; internal set; }
        public string RecordId { get; internal set; }
    }

    public static class AuditEvidence
    {
        private const string EventNamespace = "http://schemas.microsoft.com/win/2004/08/events/event";

        // Named XML fields are independent of the server display language and property ordering.
        public static AuditWrite ParseWriteEvent(string xml)
        {
            var doc = new XmlDocument { XmlResolver = null };
            using (var str = new StringReader(xml))
            using (var reader = XmlReader.Create(str, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 262144 }))
                doc.Load(reader);
            var ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("e", EventNamespace);
            var provider = doc.SelectSingleNode("/e:Event/e:System/e:Provider/@Name", ns);
            var eventId = doc.SelectSingleNode("/e:Event/e:System/e:EventID", ns);
            var channel = doc.SelectSingleNode("/e:Event/e:System/e:Channel", ns);
            if (provider == null || provider.Value != "Microsoft-Windows-Security-Auditing" ||
                eventId == null || eventId.InnerText != "4663" || channel == null || channel.InnerText != "Security") return null;
            var fields = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XmlElement data in doc.SelectNodes("/e:Event/e:EventData/e:Data", ns))
                fields[data.GetAttribute("Name")] = data.InnerText;
            string type, mask, path, user, domain, sid;
            if (!fields.TryGetValue("ObjectType", out type) || type != "File" ||
                !fields.TryGetValue("AccessMask", out mask) || !fields.TryGetValue("ObjectName", out path) ||
                !fields.TryGetValue("SubjectUserName", out user) || String.IsNullOrWhiteSpace(user) || user == "-") return null;
            uint access;
            if (mask.StartsWith("0x", StringComparison.OrdinalIgnoreCase)) mask = mask.Substring(2);
            if (!UInt32.TryParse(mask, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out access) || (access & 6) == 0) return null;
            fields.TryGetValue("SubjectDomainName", out domain);
            fields.TryGetValue("SubjectUserSid", out sid);
            string account = String.IsNullOrWhiteSpace(domain) || domain == "-" ? user : domain + "\\" + user;
            var stamp = doc.SelectSingleNode("/e:Event/e:System/e:TimeCreated/@SystemTime", ns);
            var computer = doc.SelectSingleNode("/e:Event/e:System/e:Computer", ns);
            var recordId = doc.SelectSingleNode("/e:Event/e:System/e:EventRecordID", ns);
            DateTimeOffset time;
            if (stamp == null || computer == null || recordId == null || String.IsNullOrWhiteSpace(path) ||
                !DateTimeOffset.TryParse(stamp.Value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out time)) return null;
            if (path.StartsWith(@"\??\", StringComparison.Ordinal)) path = path.Substring(4);
            else if (path.StartsWith(@"\\?\", StringComparison.Ordinal)) path = path.Substring(4);
            return new AuditWrite
            {
                Computer = computer.InnerText, ObjectName = path, Account = account,
                Identity = String.IsNullOrWhiteSpace(sid) || sid == "-" ? account : sid,
                Sid = String.IsNullOrWhiteSpace(sid) || sid == "-" ? "" : sid,
                TimeUtc = time.UtcDateTime, RecordId = recordId.InnerText
            };
        }

        private sealed class Candidate
        {
            public AuditWrite Latest;
            public bool Ambiguous;
        }

        private static bool SameComputer(string expected, string actual)
        {
            if (String.Equals(expected, actual, StringComparison.OrdinalIgnoreCase)) return true;
            int dotA = expected.IndexOf('.'), dotB = actual.IndexOf('.');
            if (dotA >= 0 && dotB >= 0) return false;
            string a = dotA < 0 ? expected : expected.Substring(0, dotA);
            string b = dotB < 0 ? actual : actual.Substring(0, dotB);
            return String.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        }

        private static void Consider(Candidate candidate, AuditWrite write)
        {
            if (candidate.Latest != null && !String.Equals(candidate.Latest.Identity, write.Identity, StringComparison.OrdinalIgnoreCase))
                candidate.Ambiguous = true;
            if (candidate.Latest == null || write.TimeUtc > candidate.Latest.TimeUtc) candidate.Latest = write;
        }

        private static DateTime Bound(DateTime value, int seconds)
        {
            long delta = TimeSpan.FromSeconds(seconds).Ticks;
            long ticks = Math.Max(DateTime.MinValue.Ticks, Math.Min(DateTime.MaxValue.Ticks, value.Ticks + delta));
            return new DateTime(ticks, DateTimeKind.Utc);
        }

        // Public deterministic correlation for tests and exported evidence providers.
        public static void Correlate(ScanResult result, string clientRoot, AuditOptions options, IEnumerable<AuditWrite> writes, CancellationToken token)
        {
            var files = new Dictionary<string, FileRecord>(StringComparer.OrdinalIgnoreCase);
            var candidates = new Dictionary<FileRecord, Candidate>();
            string prefix = clientRoot.EndsWith("\\", StringComparison.Ordinal) ? clientRoot : clientRoot + "\\";
            foreach (var file in result.Files)
            {
                if (!file.FullPath.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("File is outside the selected client root.");
                string path = Scanner.Join(options.ServerRoot, file.FullPath.Substring(prefix.Length));
                files.Add(path, file);
            }
            foreach (var write in writes)
            {
                if (token.IsCancellationRequested) break;
                FileRecord file;
                if (write == null || !SameComputer(options.Server, write.Computer) ||
                    !files.TryGetValue(write.ObjectName, out file) ||
                    Math.Abs((write.TimeUtc - file.ModifiedUtc).TotalSeconds) > options.ToleranceSeconds) continue;
                Candidate candidate;
                if (!candidates.TryGetValue(file, out candidate)) { candidate = new Candidate(); candidates.Add(file, candidate); }
                Consider(candidate, write);
            }
            foreach (var f in result.Files)
            {
                f.AuditWriter = ""; f.AuditWriteUtc = null; f.AuditRecordId = ""; f.AuditComputer = ""; f.AuditSid = ""; f.AuditObjectPath = "";
                f.AuditSource = options.EventLogPath.Length == 0 ? "Live Security log" : "EVTX export";
                f.AuditWindowSeconds = options.ToleranceSeconds;
                if (token.IsCancellationRequested) { f.AuditStatus = "Audit cancelled; no attribution"; continue; }
                Candidate candidate;
                if (!candidates.TryGetValue(f, out candidate)) { f.AuditStatus = "No matching audited write"; continue; }
                if (candidate.Ambiguous) { f.AuditStatus = "Conflicting audited accounts"; continue; }
                f.AuditWriter = candidate.Latest.Account;
                f.AuditWriteUtc = candidate.Latest.TimeUtc;
                f.AuditRecordId = candidate.Latest.RecordId;
                f.AuditComputer = candidate.Latest.Computer;
                f.AuditSid = candidate.Latest.Sid; f.AuditObjectPath = candidate.Latest.ObjectName;
                f.AuditStatus = "Correlated server write";
            }
            if (token.IsCancellationRequested)
            {
                foreach (var f in result.Files)
                {
                    f.AuditWriter = ""; f.AuditWriteUtc = null; f.AuditRecordId = ""; f.AuditComputer = ""; f.AuditSid = ""; f.AuditObjectPath = "";
                    f.AuditStatus = "Audit cancelled; no attribution";
                }
            }
        }

        private static IEnumerable<AuditWrite> ReadEvents(AuditOptions options, DateTime min, DateTime max, CancellationToken token)
        {
            string query = "*[System[Provider[@Name='Microsoft-Windows-Security-Auditing'] and EventID=4663 and TimeCreated[@SystemTime >= '" +
                min.ToString("yyyy-MM-ddTHH:mm:ss.fffffffZ", CultureInfo.InvariantCulture) + "' and @SystemTime <= '" +
                max.ToString("yyyy-MM-ddTHH:mm:ss.fffffffZ", CultureInfo.InvariantCulture) + "']]]";
            bool offline = options.EventLogPath.Length != 0;
            var eventQuery = new EventLogQuery(offline ? options.EventLogPath : "Security", offline ? PathType.FilePath : PathType.LogName, query);
            // Use the current Windows identity; no passwords are requested or stored.
            using (var session = offline ? null : new EventLogSession(options.Server))
            {
                if (session != null) eventQuery.Session = session;
                using (var reader = new EventLogReader(eventQuery))
                {
                    while (!token.IsCancellationRequested)
                    {
                        using (var record = reader.ReadEvent())
                        {
                            if (record == null) yield break;
                            AuditWrite write = ParseWriteEvent(record.ToXml());
                            if (write != null) yield return write;
                        }
                    }
                }
            }
        }

        internal static void Read(ScanResult result, ScanOptions options, CancellationToken token)
        {
            var audit = options.Audit;
            if (audit == null || result.Files.Count == 0) return;
            if (token.IsCancellationRequested)
            {
                foreach (var f in result.Files) f.AuditStatus = "Audit cancelled; no attribution";
                return;
            }
            result.Progress.CurrentFolder = "Reading Windows Security write events: " + audit.Server;
            DateTime min = DateTime.MaxValue, max = DateTime.MinValue;
            foreach (var f in result.Files)
            {
                if (f.ModifiedUtc < min) min = f.ModifiedUtc;
                if (f.ModifiedUtc > max) max = f.ModifiedUtc;
            }
            try
            {
                Correlate(result, options.Root, audit, ReadEvents(audit, Bound(min, -audit.ToleranceSeconds), Bound(max, audit.ToleranceSeconds), token), token);
            }
            catch (Exception ex)
            {
                // A denied, damaged or incomplete event log must not appear to confirm any user.
                foreach (var f in result.Files)
                {
                    f.AuditWriter = ""; f.AuditWriteUtc = null; f.AuditRecordId = ""; f.AuditComputer = ""; f.AuditSid = ""; f.AuditObjectPath = "";
                    f.AuditStatus = "Audit unavailable or incomplete";
                }
                Scanner.Issue(result, audit.Server, "Read Security audit log", 0, ex.Message);
            }
        }
    }
}
