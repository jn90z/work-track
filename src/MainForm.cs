using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WorkTrack
{
    // Daily workflow: select folder, select inclusive calendar dates, scan.
    // Additional identity sources are configured only in Settings.
    public sealed class MainForm : Form
    {
        private readonly TextBox root = new TextBox(), search = new TextBox();
        private readonly DateTimePicker from = new DateTimePicker(), to = new DateTimePicker();
        private readonly ComboBox fileType = new ComboBox();
        private readonly Button browse = new Button(), scan = new Button(), cancel = new Button(),
            settings = new Button(), export = new Button(), issues = new Button(), quickPreview = new Button();
        private const int PreviewLimit = 100;
        private readonly ListView files = new ListView();
        private readonly Label status = new Label(), scope = new Label(), progressText = new Label();
        private readonly System.Windows.Forms.Timer pollTimer = new System.Windows.Forms.Timer(),
            filterTimer = new System.Windows.Forms.Timer();
        private readonly List<FileRecord> visible = new List<FileRecord>();
        private readonly ContextMenuStrip contextMenu = new ContextMenuStrip();
        private Task<ScanResult> job;
        private CancellationTokenSource cancellation;
        private ScanProgress progress;
        private ScanResult result;
        private ScanOptions lastOptions;
        private AuditOptions audit;
        private string auditClientRoot;
        private bool includeOwner, includeDocument, populating, stale;
        private int sortColumn = 2, metadataWorkers, discoveryCursor, updateCursor;
        private bool ascending;
        private readonly string[] columnNames = { "File name", "Folder path", "Date modified", "Last saved by", "Writer evidence", "File owner", "Type", "Size" };

        public MainForm(string initialPath, DateTime initialFrom, DateTime initialTo,
            bool readOwner, bool readDocument, AuditOptions initialAudit)
            : this(initialPath, initialFrom, initialTo, readOwner, readDocument, initialAudit, ScanOptions.DefaultMetadataWorkers) { }

        public MainForm(string initialPath, DateTime initialFrom, DateTime initialTo,
            bool readOwner, bool readDocument, AuditOptions initialAudit, int workerCount)
        {
            if (workerCount < 1 || workerCount > ScanOptions.MaxMetadataWorkers) throw new ArgumentOutOfRangeException("workerCount");
            metadataWorkers = workerCount;
            includeOwner = readOwner; includeDocument = readDocument; audit = initialAudit;
            if (audit != null) auditClientRoot = ScanOptions.Normalize(initialPath);
            Text = "Work Track";
            Name = "WorkTrackMainForm";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(890, 510);
            Size = new Size(1450, 800);
            Font = new Font("Segoe UI", 10F);
            AutoScaleMode = AutoScaleMode.Dpi;
            BackColor = Color.FromArgb(245, 247, 250);

            var body = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(14),
                ColumnCount = 1, RowCount = 6 };
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 27));
            Controls.Add(body);

            var pathBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
            pathBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 108));
            pathBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            pathBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100));
            pathBar.Controls.Add(LabelFor("Network folder"), 0, 0);
            root.Name = "NetworkFolder"; root.AccessibleName = "Network folder";
            root.Dock = DockStyle.Fill; root.Text = initialPath ?? "";
            pathBar.Controls.Add(root, 1, 0);
            Setup(browse, "Browse...", 94); pathBar.Controls.Add(browse, 2, 0);
            body.Controls.Add(pathBar, 0, 0);

            var dates = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 9, RowCount = 1 };
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 53));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 138));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 35));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 138));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 102));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 94));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            dates.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 111));
            dates.Controls.Add(LabelFor("From"), 0, 0);
            SetupDate(from, "FromDate", initialFrom); dates.Controls.Add(from, 1, 0);
            dates.Controls.Add(LabelFor("To"), 2, 0);
            SetupDate(to, "ToDate", initialTo); dates.Controls.Add(to, 3, 0);
            Setup(scan, "Scan", 96); scan.Name = "ScanButton"; scan.FlatStyle = FlatStyle.Flat;
            scan.BackColor = Color.FromArgb(27, 93, 159); scan.ForeColor = Color.White;
            dates.Controls.Add(scan, 4, 0);
            Setup(cancel, "Cancel", 87); dates.Controls.Add(cancel, 5, 0);
            Setup(quickPreview, "Preview 100", 124); quickPreview.Name = "QuickPreviewButton"; dates.Controls.Add(quickPreview, 6, 0);
            Setup(settings, "Settings...", 102); settings.Name = "SettingsButton"; dates.Controls.Add(settings, 8, 0);
            body.Controls.Add(dates, 0, 1);

            var toolbar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 6, RowCount = 1 };
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 68));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 64));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 117));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
            toolbar.Controls.Add(LabelFor("File type"), 0, 0);
            fileType.Name = "FileTypeFilter"; fileType.DropDownStyle = ComboBoxStyle.DropDownList;
            fileType.Dock = DockStyle.Fill; fileType.Items.Add(new TypeChoice(null, 0)); fileType.SelectedIndex = 0;
            toolbar.Controls.Add(fileType, 1, 0);
            search.Name = "SearchResults"; search.AccessibleName = "Search results by file, folder, writer, owner or file type";
            toolbar.Controls.Add(LabelFor("Search"), 2, 0);
            search.Dock = DockStyle.Fill; toolbar.Controls.Add(search, 3, 0);
            Setup(export, "Export report...", 110); toolbar.Controls.Add(export, 4, 0);
            Setup(issues, "View issues...", 108); toolbar.Controls.Add(issues, 5, 0);
            body.Controls.Add(toolbar, 0, 2);

            files.Name = "FileResults"; files.AccessibleName = "Files modified during the selected date range";
            files.Dock = DockStyle.Fill; files.View = View.Details; files.FullRowSelect = true; files.HideSelection = false;
            files.MultiSelect = false; files.VirtualMode = true; files.HeaderStyle = ColumnHeaderStyle.Clickable;
            int[] widths = { 220, 300, 150, 165, 210, 155, 65, 90 };
            for (int i = 0; i < columnNames.Length; i++)
                files.Columns.Add(columnNames[i], widths[i], i == 7 ? HorizontalAlignment.Right : HorizontalAlignment.Left);
            body.Controls.Add(files, 0, 3);

            scope.Dock = DockStyle.Fill; scope.AutoEllipsis = true; scope.ForeColor = Color.FromArgb(57, 67, 82);
            scope.Text = "Choose a folder and date range. Both calendar dates are included.";
            body.Controls.Add(scope, 0, 4);
            var footer = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 320)); footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            status.Dock = DockStyle.Fill; status.AutoEllipsis = true; status.Font = new Font(Font, FontStyle.Bold); status.Text = "Ready";
            progressText.Dock = DockStyle.Fill; progressText.AutoEllipsis = true;
            footer.Controls.Add(status, 0, 0); footer.Controls.Add(progressText, 1, 0);
            body.Controls.Add(footer, 0, 5);

            browse.Click += delegate { BrowseFolder(); };
            scan.Click += delegate { StartScan(0); };
            quickPreview.Click += delegate
            {
                if (job == null) StartScan(PreviewLimit);
                else if (progress.Stage == ScanStage.Enumerating && !progress.FinishDiscoveryRequested)
                {
                    progress.RequestFinishDiscovery(); quickPreview.Enabled = false;
                    status.Text = "Finishing found files...";
                }
            };
            cancel.Click += delegate { if (cancellation != null) { cancellation.Cancel(); cancel.Enabled = false; status.Text = "Cancelling..."; } };
            settings.Click += delegate { ShowSettings(); };
            export.Click += delegate { ExportFiles(); };
            issues.Click += delegate { ShowIssues(); };
            root.TextChanged += delegate { MarkStale(); };
            from.ValueChanged += delegate { MarkStale(); };
            to.ValueChanged += delegate { MarkStale(); };
            search.TextChanged += delegate { if (!populating) { filterTimer.Stop(); filterTimer.Start(); } };
            fileType.SelectedIndexChanged += delegate { if (!populating) FilterResults(); };
            files.RetrieveVirtualItem += RetrieveFile;
            files.ColumnClick += delegate(object sender, ColumnClickEventArgs e)
            {
                if (job != null) return; // Keep stable row indices while live snapshots arrive.
                if (sortColumn == e.Column) ascending = !ascending;
                else { sortColumn = e.Column; ascending = e.Column != 2 && e.Column != 7; }
                FilterResults();
            };
            files.DoubleClick += delegate { OpenFolder(); };
            contextMenu.Items.Add("Open containing folder", null, delegate { OpenFolder(); });
            contextMenu.Items.Add("Copy full path", null, delegate { CopyPath(); });
            contextMenu.Items.Add("File details", null, delegate { ShowFileDetails(); });
            contextMenu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs e) { e.Cancel = SelectedFile() == null; };
            files.ContextMenuStrip = contextMenu;

            pollTimer.Interval = 200; pollTimer.Tick += delegate { Poll(); };
            filterTimer.Interval = 250; filterTimer.Tick += delegate { filterTimer.Stop(); FilterResults(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (job != null && !job.IsCompleted)
                {
                    if (MessageBox.Show(this, "Cancel the current scan and close?", "Work Track", MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question) != DialogResult.Yes) { e.Cancel = true; return; }
                    cancellation.Cancel();
                }
                pollTimer.Stop(); filterTimer.Stop();
            };
            SetControls();
        }

        public static void ShowApp(string path, DateTime from, DateTime to, bool owner, bool document, AuditOptions audit)
        {
            ShowApp(path, from, to, owner, document, audit, ScanOptions.DefaultMetadataWorkers);
        }
        public static void ShowApp(string path, DateTime from, DateTime to, bool owner, bool document, AuditOptions audit, int workers)
        {
            Application.EnableVisualStyles();
            using (var window = new MainForm(path, from, to, owner, document, audit, workers)) Application.Run(window);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { pollTimer.Dispose(); filterTimer.Dispose(); contextMenu.Dispose(); }
            base.Dispose(disposing);
        }

        private static Label LabelFor(string text)
        {
            return new Label { Text = text, AutoSize = true, Margin = new Padding(3, 7, 3, 0) };
        }
        private static void Setup(Button b, string text, int width)
        {
            b.Text = text; b.Width = width; b.Height = 29; b.UseVisualStyleBackColor = true;
        }
        private static void SetupDate(DateTimePicker picker, string name, DateTime value)
        {
            picker.Name = name; picker.AccessibleName = name == "FromDate" ? "From date" : "To date";
            picker.Format = DateTimePickerFormat.Custom; picker.CustomFormat = "yyyy-MM-dd";
            picker.ShowUpDown = false; picker.Dock = DockStyle.Fill; picker.Value = value.Date;
        }
        private void SetControls()
        {
            bool busy = job != null;
            root.Enabled = browse.Enabled = from.Enabled = to.Enabled = settings.Enabled = scan.Enabled = !busy;
            cancel.Enabled = busy && cancellation != null && !cancellation.IsCancellationRequested;
            UpdatePreviewControl();
            search.Enabled = fileType.Enabled = !busy && result != null && !result.RootFailed;
            files.Enabled = busy || (result != null && !result.RootFailed);
            export.Enabled = !busy && result != null && !result.RootFailed && !stale;
            issues.Enabled = !busy && result != null && result.Progress.Issues > 0;
        }
        private void UpdatePreviewControl()
        {
            if (job == null) { quickPreview.Text = "Preview 100"; quickPreview.Enabled = true; }
            else
            {
                quickPreview.Text = "Finish found";
                quickPreview.Enabled = progress.Stage == ScanStage.Enumerating && progress.Matches > 0 &&
                    !progress.FinishDiscoveryRequested && !cancellation.IsCancellationRequested;
            }
        }
        private void MarkStale()
        {
            if (result == null || job != null) return;
            stale = true;
            status.Text = "Click Scan to refresh";
            SetControls();
        }
        private void BrowseFolder()
        {
            using (var picker = new FolderBrowserDialog { Description = "Choose a folder to scan", ShowNewFolderButton = false })
            {
                if (picker.ShowDialog(this) == DialogResult.OK) root.Text = picker.SelectedPath;
            }
        }
        private bool MappingMatches(string selectedRoot)
        {
            return audit != null && String.Equals(auditClientRoot, selectedRoot, StringComparison.OrdinalIgnoreCase);
        }
        private void StartScan(int matchLimit)
        {
            if (job != null) return;
            ScanOptions options;
            try
            {
                var preliminary = new ScanOptions(root.Text, ScanMode.Range, from.Value, to.Value, includeOwner, includeDocument, null, metadataWorkers);
                AuditOptions applied = MappingMatches(preliminary.Root) ? audit : null;
                if (audit != null && applied == null)
                {
                    if (MessageBox.Show(this, "The selected folder is different from the saved audit mapping. Scan without server audit?\nYou can update the mapping in Settings.",
                        "Writer audit mapping", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
                }
                options = new ScanOptions(preliminary.Root, ScanMode.Range, from.Value, to.Value, includeOwner, includeDocument, applied, metadataWorkers, matchLimit);
            }
            catch (Exception ex) { Error(ex.Message); return; }

            filterTimer.Stop(); result = null; stale = false; lastOptions = options;
            populating = true;
            try
            {
                files.VirtualListSize = 0; visible.Clear();
                for (int i = 0; i < columnNames.Length; i++) files.Columns[i].Text = columnNames[i];
                search.Clear(); fileType.Items.Clear(); fileType.Items.Add(new TypeChoice(null, 0)); fileType.SelectedIndex = 0;
            }
            finally { populating = false; }
            discoveryCursor = updateCursor = 0;
            progress = new ScanProgress(true); cancellation = new CancellationTokenSource();
            var token = cancellation.Token; var current = progress;
            job = Task.Factory.StartNew(delegate { return Scanner.Run(options, current, token); },
                CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
            scope.Text = Describe(options);
            status.Text = "Scanning..."; progressText.Text = "";
            SetControls(); pollTimer.Start();
        }
        private static string Describe(ScanOptions o)
        {
            return o.Root + "  |  " + o.From.ToString("yyyy-MM-dd") + " through " + o.To.ToString("yyyy-MM-dd") +
                (o.MatchLimit > 0 ? "  |  Preview: first " + o.MatchLimit + " found" : "") +
                (o.Audit == null ? "  |  Server audit not configured for this scan" : "  |  Server audit: " + o.Audit.Server);
        }
        private void RefreshPreview()
        {
            // At most one bounded batch of new and enriched snapshots per timer tick.
            // Keep live rows in discovery order so metadata updates can address stable indices.
            PreviewBatch batch = progress.ReadPreview(discoveryCursor, updateCursor, 4096);
            discoveryCursor = batch.NextDiscovery; updateCursor = batch.NextUpdate;
            if (batch.Discovered.Length == 0 && batch.Updated.Length == 0) return;
            files.BeginUpdate();
            try
            {
                foreach (var row in batch.Discovered) visible.Add(row.File);
                foreach (var row in batch.Updated)
                    if (row.Index < visible.Count) visible[row.Index] = row.File;
                if (files.VirtualListSize != visible.Count) files.VirtualListSize = visible.Count;
                files.Invalidate();
            }
            finally { files.EndUpdate(); }
        }
        private void Poll()
        {
            if (job == null) return;
            if (!job.IsCompleted)
            {
                RefreshPreview();
                UpdatePreviewControl();
                if (!cancellation.IsCancellationRequested)
                {
                    switch (progress.Stage)
                    {
                        case ScanStage.Enriching:
                            status.Text = String.Format("Metadata: {0:N0}/{1:N0}  |  {2:N0} matches", progress.MetadataCompleted, progress.MetadataTotal, progress.Matches); break;
                        case ScanStage.Auditing:
                            status.Text = String.Format("Correlating audit | {0:N0} matches", progress.Matches); break;
                        default:
                            status.Text = progress.FinishDiscoveryRequested ? "Finishing found files..." :
                                String.Format("{0:N0} matches / {1:N0} files scanned", progress.Matches, progress.Files); break;
                    }
                }
                string workerText = progress.Stage == ScanStage.Enriching ? String.Format("  |  {0}/{1} metadata workers", progress.ActiveMetadataWorkers, progress.MetadataWorkers) : "";
                progressText.Text = String.Format("{0:N1}s  |  {1:N0} files/s{2}  |  {3}", progress.ElapsedSeconds, progress.FilesPerSecond, workerText, progress.CurrentFolder);
                return;
            }
            pollTimer.Stop();
            try
            {
                result = job.GetAwaiter().GetResult();
                PopulateTypes();
                FilterResults();
                progressText.Text = String.Format("{0:N1}s total  |  {1:N0} files/s enumeration  |  {2:N0} folders  |  {3:N0} issues  |  {4:N0} skipped",
                    result.Progress.ElapsedSeconds, result.Progress.FilesPerSecond, result.Progress.Directories, result.Progress.Issues, result.Progress.Skipped);
            }
            catch (Exception ex)
            {
                result = null; files.VirtualListSize = 0; visible.Clear(); status.Text = "Scan failed"; Error(ex.Message);
            }
            finally { progress.ReleasePreview(); job = null; cancellation.Dispose(); cancellation = null; SetControls(); }
        }

        private sealed class TypeChoice
        {
            internal readonly string Extension;
            private readonly int count;
            internal TypeChoice(string extension, int number) { Extension = extension; count = number; }
            public override string ToString() { return (Extension == null ? "All file types" : Extension.Length == 0 ? "(no extension)" : Extension) + " (" + count.ToString("N0") + ")"; }
        }
        private void PopulateTypes()
        {
            var counts = new SortedDictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var f in result.Files)
            {
                int n; counts.TryGetValue(f.Extension, out n); counts[f.Extension] = n + 1;
            }
            populating = true;
            try
            {
                fileType.Items.Clear(); fileType.Items.Add(new TypeChoice(null, result.Files.Count));
                foreach (var entry in counts) fileType.Items.Add(new TypeChoice(entry.Key, entry.Value));
                fileType.SelectedIndex = 0;
            }
            finally { populating = false; }
        }
        private static bool Contains(string value, string term)
        {
            return value != null && value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;
        }
        private void FilterResults()
        {
            if (result == null) return;
            string term = search.Text.Trim();
            var type = fileType.SelectedItem as TypeChoice;
            files.BeginUpdate();
            try
            {
                files.SelectedIndices.Clear(); files.VirtualListSize = 0; visible.Clear();
                foreach (var f in result.Files)
                {
                    if (type != null && type.Extension != null && !String.Equals(type.Extension, f.Extension, StringComparison.OrdinalIgnoreCase)) continue;
                    if (term.Length != 0 && !(Contains(f.Name, term) || Contains(f.Folder, term) || Contains(f.SavedByCandidate, term) ||
                        Contains(f.SavedByEvidence, term) || Contains(f.Owner, term) || Contains(f.Extension, term))) continue;
                    visible.Add(f);
                }
                visible.Sort(CompareFiles);
                for (int i = 0; i < columnNames.Length; i++)
                    files.Columns[i].Text = columnNames[i] + (i == sortColumn ? (ascending ? " ▲" : " ▼") : "");
                files.VirtualListSize = visible.Count;
            }
            finally { files.EndUpdate(); }
            string state = result.RootFailed ? "Folder inaccessible" : result.Cancelled ? "Cancelled; partial" :
                result.MatchLimitReached ? "Preview; partial" : result.DiscoveryStopped ? "Finished early; partial" :
                result.Progress.Issues > 0 || result.Progress.Skipped > 0 ? "Warnings" : "Complete";
            status.Text = stale ? "Click Scan to refresh" : String.Format("{0:N0} of {1:N0} files | {2}", visible.Count, result.Files.Count, state);
        }
        private int CompareFiles(FileRecord a, FileRecord b)
        {
            var comparer = StringComparer.OrdinalIgnoreCase;
            int n;
            switch (sortColumn)
            {
                case 0: n = comparer.Compare(a.Name, b.Name); break;
                case 1: n = comparer.Compare(a.Folder, b.Folder); break;
                case 3: n = comparer.Compare(a.SavedByCandidate, b.SavedByCandidate); break;
                case 4: n = comparer.Compare(a.SavedByEvidence, b.SavedByEvidence); break;
                case 5: n = comparer.Compare(a.Owner, b.Owner); break;
                case 6: n = comparer.Compare(a.Extension, b.Extension); break;
                case 7: n = a.Bytes.CompareTo(b.Bytes); break;
                default: n = a.ModifiedUtc.CompareTo(b.ModifiedUtc); break;
            }
            return n == 0 ? comparer.Compare(a.FullPath, b.FullPath) : ascending ? n : -n;
        }
        private static string SizeText(long bytes)
        {
            double value = bytes; string[] units = { "B", "KiB", "MiB", "GiB", "TiB", "PiB" };
            int unit = 0;
            while (value >= 1024 && unit < units.Length - 1) { value /= 1024; unit++; }
            return value.ToString(unit == 0 ? "N0" : "N1") + " " + units[unit];
        }
        private void RetrieveFile(object sender, RetrieveVirtualItemEventArgs e)
        {
            if (e.ItemIndex < 0 || e.ItemIndex >= visible.Count) { e.Item = new ListViewItem(""); return; }
            FileRecord f = visible[e.ItemIndex];
            e.Item = new ListViewItem(new[] { f.Name, f.Folder, f.ModifiedLocal.ToString("yyyy-MM-dd HH:mm:ss"),
                f.SavedByCandidate, f.SavedByEvidence, f.OwnerDisplay,
                f.Extension.Length == 0 ? "(none)" : f.Extension, SizeText(f.Bytes) });
        }
        private FileRecord SelectedFile()
        {
            if (files.SelectedIndices.Count != 1) return null;
            int index = files.SelectedIndices[0]; return index >= 0 && index < visible.Count ? visible[index] : null;
        }
        private void OpenFolder()
        {
            var f = SelectedFile(); if (f == null) return;
            try { Process.Start("explorer.exe", "/select,\"" + f.FullPath + "\""); } catch (Exception ex) { Error(ex.Message); }
        }
        private void CopyPath()
        {
            var f = SelectedFile(); if (f == null) return;
            try { Clipboard.SetText(f.FullPath); } catch (Exception ex) { Error(ex.Message); }
        }
        private void ShowFileDetails()
        {
            var f = SelectedFile(); if (f == null) return;
            using (var detail = new Form { Text = "File details", Size = new Size(740, 560), StartPosition = FormStartPosition.CenterParent })
            {
                var text = new TextBox { Dock = DockStyle.Fill, ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Both, WordWrap = true,
                    Text = String.Join(Environment.NewLine, new[] {
                        f.FullPath, "", "Modified (local): " + f.ModifiedLocal.ToString("yyyy-MM-dd HH:mm:ss"),
                        "Modified (UTC): " + f.ModifiedUtc.ToString("o"), "Size: " + f.Bytes.ToString("N0") + " bytes",
                        "File owner: " + f.Owner + " (" + f.OwnerStatus + ")", "", "Last saved by candidate: " + f.SavedByCandidate,
                        "Writer evidence: " + f.SavedByEvidence, "", "Audit status: " + f.AuditStatus,
                        "Audited account: " + f.AuditWriter, "Server: " + f.AuditComputer, "Event record: " + f.AuditRecordId,
                        "Account SID: " + f.AuditSid, "Audited object path: " + f.AuditObjectPath,
                        "Audit UTC time: " + (f.AuditWriteUtc.HasValue ? f.AuditWriteUtc.Value.ToString("o") : ""),
                        "Audit source: " + f.AuditSource, "", "Embedded last editor: " + f.DocumentLastSavedBy,
                        "Embedded metadata: " + f.DocumentStatus, "Embedded modified UTC: " + (f.DocumentModifiedUtc.HasValue ? f.DocumentModifiedUtc.Value.ToString("o") : ""),
                        "", "A correlated server write is not proof of a completed save. Office metadata is unverified. Ownership never identifies who last saved a file." }) };
                detail.Controls.Add(text); detail.ShowDialog(this);
            }
        }
        private void ExportFiles()
        {
            if (result == null || stale || job != null) return;
            if (filterTimer.Enabled) { filterTimer.Stop(); FilterResults(); }
            // A partial report must carry its scope inside the workbook, not only in a filename.
            bool partial = result.IsPartial;
            using (var dialog = new SaveFileDialog { Filter = partial ? "Excel workbook - partial (*.xlsx)|*.xlsx" :
                "Excel workbook (*.xlsx)|*.xlsx|CSV report (*.csv)|*.csv", DefaultExt = "xlsx", AddExtension = true, FileName = (partial ? "WorkTrack-partial-" : "WorkTrack-") + lastOptions.From.ToString("yyyyMMdd") +
                "-" + lastOptions.To.ToString("yyyyMMdd") + "-" + DateTime.Now.ToString("HHmmss"), OverwritePrompt = true })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    string ext = Path.GetExtension(dialog.FileName);
                    if (String.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase))
                    {
                        var type = fileType.SelectedItem as TypeChoice;
                        string scope = "File type: " + (type == null || type.Extension == null ? "All" : type.Extension.Length == 0 ? "(no extension)" : type.Extension);
                        if (search.Text.Trim().Length != 0) scope += "; search: " + search.Text.Trim();
                        ExcelReports.Write(dialog.FileName, visible, lastOptions, result, scope);
                    }
                    else if (!partial && String.Equals(ext, ".csv", StringComparison.OrdinalIgnoreCase)) Reports.WriteFiles(dialog.FileName, visible);
                    else if (partial) throw new ArgumentException("Partial results require an Excel workbook so the report records its scope.");
                    else throw new ArgumentException("Choose an .xlsx or .csv report filename.");
                    status.Text = "Exported " + visible.Count.ToString("N0") + (partial ? " files (partial)" : " files");
                }
                catch (Exception ex) { Error(ex.Message + "\nChoose a new report filename; existing files are never overwritten."); }
            }
        }
        private void ShowIssues()
        {
            if (result == null) return;
            using (var dialog = new Form { Text = "Scan issues", Size = new Size(1000, 540), StartPosition = FormStartPosition.CenterParent })
            {
                var list = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true };
                list.Columns.Add("Operation", 135); list.Columns.Add("Path", 400); list.Columns.Add("Code", 60); list.Columns.Add("Message", 360);
                list.BeginUpdate();
                foreach (var issue in result.Issues) list.Items.Add(new ListViewItem(new[] { issue.Operation, issue.Path, issue.Code.ToString(), issue.Message }));
                list.EndUpdate(); dialog.Controls.Add(list);
                var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42 };
                var save = new Button(); Setup(save, "Export issues...", 120); bar.Controls.Add(save);
                bar.Controls.Add(LabelFor(String.Format("{0:N0} of {1:N0} issues recorded", result.Issues.Count, result.Progress.Issues))); dialog.Controls.Add(bar);
                save.Click += delegate
                {
                    using (var picker = new SaveFileDialog { Filter = "CSV report (*.csv)|*.csv", FileName = "WorkTrack-issues-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".csv" })
                        if (picker.ShowDialog(dialog) == DialogResult.OK)
                            try { Reports.WriteIssues(picker.FileName, result.Issues); } catch (Exception ex) { Error(ex.Message); }
                };
                dialog.ShowDialog(this);
            }
        }
        private void ShowSettings()
        {
            using (var dialog = new Form { Text = "Work Track settings", Size = new Size(700, 510),
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false })
            {
                var grid = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(14), ColumnCount = 3, RowCount = 10 };
                grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 155)); grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92));
                foreach (int height in new[] { 32, 32, 35, 42, 35, 35, 35, 35, 75 })
                    grid.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
                grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); dialog.Controls.Add(grid);
                var owner = new CheckBox { Text = "Read Windows file owner", AutoSize = true, Checked = includeOwner };
                var document = new CheckBox { Text = "Read supported Office last-saved-by metadata", AutoSize = true, Checked = includeDocument };
                var enableAudit = new CheckBox { Text = "Use authorized Windows Server file-write audit records", AutoSize = true, Checked = audit != null };
                grid.Controls.Add(owner, 0, 0); grid.SetColumnSpan(owner, 3);
                grid.Controls.Add(document, 0, 1); grid.SetColumnSpan(document, 3);
                var workers = new NumericUpDown { Minimum = 1, Maximum = ScanOptions.MaxMetadataWorkers, Value = metadataWorkers, Width = 90 };
                grid.Controls.Add(LabelFor("Metadata workers"), 0, 2); grid.Controls.Add(workers, 1, 2);
                grid.Controls.Add(enableAudit, 0, 3); grid.SetColumnSpan(enableAudit, 3);
                var server = new TextBox { Dock = DockStyle.Fill, Text = audit == null ? "" : audit.Server };
                var serverFolder = new TextBox { Dock = DockStyle.Fill, Text = audit == null ? "" : audit.ServerRoot };
                var evtx = new TextBox { Dock = DockStyle.Fill, Text = audit == null ? "" : audit.EventLogPath };
                var tolerance = new NumericUpDown { Minimum = 1, Maximum = 900, Value = audit == null ? 120 : audit.ToleranceSeconds, Width = 100 };
                grid.Controls.Add(LabelFor("File server name"), 0, 4); grid.Controls.Add(server, 1, 4); grid.SetColumnSpan(server, 2);
                grid.Controls.Add(LabelFor("Server-local folder"), 0, 5); grid.Controls.Add(serverFolder, 1, 5); grid.SetColumnSpan(serverFolder, 2);
                grid.Controls.Add(LabelFor("EVTX (optional)"), 0, 6); grid.Controls.Add(evtx, 1, 6);
                var select = new Button(); Setup(select, "Browse...", 85); grid.Controls.Add(select, 2, 6);
                grid.Controls.Add(LabelFor("Window (seconds)"), 0, 7); grid.Controls.Add(tolerance, 1, 7);
                var note = new Label { Dock = DockStyle.Fill, Text = "Requires already-configured file-write auditing and authorized log access (or an IT-provided EVTX). The server-local folder must map to the exact selected network folder. Office metadata is unverified; file ownership is not last-editor identity." };
                grid.Controls.Add(note, 0, 8); grid.SetColumnSpan(note, 3);
                Action toggle = delegate { server.Enabled = serverFolder.Enabled = evtx.Enabled = tolerance.Enabled = select.Enabled = enableAudit.Checked; };
                enableAudit.CheckedChanged += delegate { toggle(); }; toggle();
                select.Click += delegate
                {
                    using (var picker = new OpenFileDialog { Filter = "Windows event logs (*.evtx)|*.evtx", CheckFileExists = true })
                        if (picker.ShowDialog(dialog) == DialogResult.OK) evtx.Text = picker.FileName;
                };
                var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
                grid.Controls.Add(buttons, 0, 9); grid.SetColumnSpan(buttons, 3);
                var dismiss = new Button { DialogResult = DialogResult.Cancel }; Setup(dismiss, "Cancel", 90); buttons.Controls.Add(dismiss);
                var save = new Button(); Setup(save, "Save", 90); buttons.Controls.Add(save); dialog.CancelButton = dismiss;
                save.Click += delegate
                {
                    try
                    {
                        AuditOptions chosen = null; string client = null;
                        if (enableAudit.Checked)
                        {
                            if (String.IsNullOrWhiteSpace(root.Text)) throw new ArgumentException("Choose the network folder on the main screen first.");
                            client = ScanOptions.Normalize(root.Text);
                            chosen = new AuditOptions(server.Text, serverFolder.Text, evtx.Text, (int)tolerance.Value);
                            if (MessageBox.Show(dialog, "Confirm exact folder mapping:\n" + client + "\n" + chosen.Server + ": " + chosen.ServerRoot,
                                "Confirm audit mapping", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                        }
                        audit = chosen; auditClientRoot = client; includeOwner = owner.Checked; includeDocument = document.Checked; metadataWorkers = (int)workers.Value;
                        MarkStale(); dialog.DialogResult = DialogResult.OK;
                    }
                    catch (Exception ex) { MessageBox.Show(dialog, ex.Message, "Settings", MessageBoxButtons.OK, MessageBoxIcon.Error); }
                };
                dialog.ShowDialog(this);
            }
        }
        private void Error(string message) { MessageBox.Show(this, message, "Work Track", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }
}
