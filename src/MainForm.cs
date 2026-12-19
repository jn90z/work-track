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
    public sealed class MainForm : Form
    {
        private readonly TextBox root = new TextBox(), search = new TextBox();
        private readonly ComboBox mode = new ComboBox();
        private readonly DateTimePicker from = new DateTimePicker(), to = new DateTimePicker();
        private readonly CheckBox owner = new CheckBox(), document = new CheckBox();
        private readonly Button auditSettings = new Button();
        private readonly Label auditStatus = new Label();
        private AuditOptions audit;
        private string auditClientRoot;
        private readonly Button scan = new Button(), cancel = new Button(), browse = new Button(),
            export = new Button(), issues = new Button(), copy = new Button(), locate = new Button(), apply = new Button();
        private readonly ListView types = new ListView(), files = new ListView();
        private readonly Label status = new Label(), summary = new Label(), folderStatus = new Label();
        private readonly Label fromLabel = new Label(), toLabel = new Label();
        private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
        private Task<ScanResult> job;
        private CancellationTokenSource cancellation;
        private ScanProgress progress;
        private ScanResult result;
        private readonly List<FileRecord> visible = new List<FileRecord>();
        private int sortColumn = 2;
        private bool ascending = false, populating;
        private string selectedType = null;

        public MainForm(string initialPath, ScanMode initialMode, DateTime initialFrom, DateTime initialTo, bool includeOwner)
            : this(initialPath, initialMode, initialFrom, initialTo, includeOwner, true, null) { }

        public MainForm(string initialPath, ScanMode initialMode, DateTime initialFrom, DateTime initialTo,
            bool includeOwner, bool includeDocument, AuditOptions initialAudit)
        {
            audit = initialAudit;
            if (audit != null) auditClientRoot = ScanOptions.Normalize(initialPath);
            Text = "Work Track  |  File review";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(1340, 820);
            MinimumSize = new Size(900, 580);
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.FromArgb(245, 247, 250);
            AutoScaleMode = AutoScaleMode.Dpi;

            var body = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 7 };
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
            Controls.Add(body);

            var pathBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
            pathBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
            pathBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            pathBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 94));
            pathBar.Controls.Add(LabelFor("Scan folder"), 0, 0);
            root.Dock = DockStyle.Fill; root.Text = initialPath ?? ""; root.AccessibleName = "Network folder path";
            pathBar.Controls.Add(root, 1, 0);
            Setup(browse, "Browse...", 84);
            pathBar.Controls.Add(browse, 2, 0);
            body.Controls.Add(pathBar, 0, 0);

            var criteria = Bar();
            mode.DropDownStyle = ComboBoxStyle.DropDownList;
            mode.Items.AddRange(new object[] { "Date range", "Before date", "All files" });
            mode.SelectedIndex = (int)initialMode; mode.Width = 117; mode.AccessibleName = "Date filter";
            criteria.Controls.Add(mode);
            fromLabel.Text = "From"; fromLabel.AutoSize = true; fromLabel.Margin = new Padding(10, 9, 3, 0);
            toLabel.Text = "Through"; toLabel.AutoSize = true; toLabel.Margin = new Padding(10, 9, 3, 0);
            SetupDate(from, initialFrom); SetupDate(to, initialTo);
            from.AccessibleName = "Start or cutoff date"; to.AccessibleName = "Inclusive end date";
            criteria.Controls.Add(fromLabel); criteria.Controls.Add(from);
            criteria.Controls.Add(toLabel); criteria.Controls.Add(to);
            owner.Text = "Read file owner"; owner.AutoSize = true; owner.Checked = includeOwner; owner.Margin = new Padding(12, 8, 8, 0);
            criteria.Controls.Add(owner);
            Setup(scan, "Scan", 80); scan.BackColor = Color.FromArgb(30, 93, 155); scan.ForeColor = Color.White; scan.FlatStyle = FlatStyle.Flat;
            Setup(cancel, "Cancel", 80); cancel.Enabled = false;
            criteria.Controls.Add(scan); criteria.Controls.Add(cancel);
            body.Controls.Add(criteria, 0, 1);

            var evidence = Bar();
            document.Text = "Office last-saved-by metadata"; document.AutoSize = true; document.Checked = includeDocument;
            document.Margin = new Padding(3, 7, 8, 0); evidence.Controls.Add(document);
            Setup(auditSettings, "Writer audit...", 117); evidence.Controls.Add(auditSettings);
            auditStatus.AutoSize = true; auditStatus.Margin = new Padding(8, 7, 3, 0);
            evidence.Controls.Add(auditStatus);
            body.Controls.Add(evidence, 0, 2); UpdateAuditLabel();

            var review = Bar();
            review.Controls.Add(LabelFor("Search results"));
            search.Width = 215; search.AccessibleName = "Filter by name, path, type, owner, audited writer or document editor"; review.Controls.Add(search);
            Setup(apply, "Filter", 65); review.Controls.Add(apply);
            Setup(export, "Export CSV...", 103); review.Controls.Add(export);
            Setup(issues, "Scan issues...", 103); review.Controls.Add(issues);
            Setup(copy, "Copy path", 90); review.Controls.Add(copy);
            Setup(locate, "Show folder", 95); review.Controls.Add(locate);
            body.Controls.Add(review, 0, 3);

            var split = new SplitContainer { Dock = DockStyle.Fill, Size = new Size(1300, 500), FixedPanel = FixedPanel.Panel1, SplitterDistance = 250, SplitterWidth = 6, Panel1MinSize = 170, Panel2MinSize = 350 };
            body.Controls.Add(split, 0, 4);
            SetupList(types, false);
            types.Columns.Add("File type", 112); types.Columns.Add("Files", 60, HorizontalAlignment.Right); types.Columns.Add("Size", 76, HorizontalAlignment.Right);
            split.Panel1.Controls.Add(types);
            SetupList(files, true);
            files.Columns.Add("File name", 245);
            files.Columns.Add("Folder path", 350);
            files.Columns.Add("Date modified", 150);
            files.Columns.Add("Audited writer", 170);
            files.Columns.Add("Document last saved by", 180);
            files.Columns.Add("Audit status", 200);
            files.Columns.Add("File owner", 165);
            files.Columns.Add("Type", 76);
            files.Columns.Add("Size", 95, HorizontalAlignment.Right);
            files.Columns.Add("Audit write time", 150);
            files.Columns.Add("Document metadata status", 210);
            files.Columns.Add("Owner status", 120);
            files.Columns.Add("Audit computer", 160);
            files.Columns.Add("Audit record ID", 100);
            split.Panel2.Controls.Add(files);

            summary.Dock = DockStyle.Fill; summary.TextAlign = ContentAlignment.MiddleLeft; summary.Font = new Font(Font, FontStyle.Bold);
            summary.Text = "Choose a folder and date filter to begin.";
            body.Controls.Add(summary, 0, 5);
            var statusBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            status.AutoSize = true; status.Text = "Ready"; status.ForeColor = Color.FromArgb(62, 76, 92);
            folderStatus.Dock = DockStyle.Fill; folderStatus.AutoEllipsis = true; folderStatus.ForeColor = status.ForeColor;
            statusBar.Controls.Add(status, 0, 0); statusBar.Controls.Add(folderStatus, 1, 0);
            body.Controls.Add(statusBar, 0, 6);

            browse.Click += delegate { ChooseFolder(); };
            auditSettings.Click += delegate { ChooseAudit(); };
            root.TextChanged += delegate { UpdateAuditLabel(); };
            mode.SelectedIndexChanged += delegate { UpdateDates(); };
            scan.Click += delegate { StartScan(); };
            cancel.Click += delegate { if (cancellation != null) { cancellation.Cancel(); cancel.Enabled = false; status.Text = "Cancelling after current network call..."; } };
            apply.Click += delegate { Filter(); };
            search.KeyDown += delegate(object sender, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { Filter(); e.SuppressKeyPress = true; } };
            export.Click += delegate { ExportFiles(); };
            issues.Click += delegate { ShowIssues(); };
            copy.Click += delegate { UseSelection(false); };
            locate.Click += delegate { UseSelection(true); };
            files.DoubleClick += delegate { UseSelection(true); };
            files.RetrieveVirtualItem += RetrieveFile;
            files.ColumnClick += delegate(object sender, ColumnClickEventArgs e)
            {
                if (sortColumn == e.Column) ascending = !ascending;
                else { sortColumn = e.Column; ascending = e.Column != 2 && e.Column != 8 && e.Column != 9; }
                Filter();
            };
            files.SelectedIndexChanged += delegate { UpdateSelection(); };
            types.SelectedIndexChanged += delegate
            {
                if (populating) return;
                selectedType = types.SelectedItems.Count == 0 ? null : types.SelectedItems[0].Tag as string;
                Filter();
            };
            timer.Interval = 250; timer.Tick += delegate { Poll(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (job != null && !job.IsCompleted)
                {
                    if (MessageBox.Show(this, "A scan is running. Cancel it and close?", "Work Track", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        e.Cancel = true;
                    else cancellation.Cancel();
                }
                if (!e.Cancel) timer.Stop();
            };
            FormClosed += delegate { timer.Dispose(); };
            UpdateDates(); SetBusy(false);
        }

        public static void ShowApp(string path, ScanMode mode, DateTime from, DateTime to, bool owner, bool document, AuditOptions audit)
        {
            Application.EnableVisualStyles();
            using (var window = new MainForm(path, mode, from, to, owner, document, audit)) Application.Run(window);
        }

        private static FlowLayoutPanel Bar()
        {
            return new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, AutoScroll = true, FlowDirection = FlowDirection.LeftToRight };
        }
        private static Label LabelFor(string text)
        {
            return new Label { Text = text, AutoSize = true, Margin = new Padding(3, 7, 5, 0) };
        }
        private static void Setup(Button button, string text, int width)
        {
            button.Text = text; button.Width = width; button.Height = 28; button.UseVisualStyleBackColor = true;
        }
        private static void SetupDate(DateTimePicker picker, DateTime value)
        {
            picker.Width = 120; picker.Format = DateTimePickerFormat.Custom; picker.CustomFormat = "yyyy-MM-dd"; picker.Value = value;
        }
        private static void SetupList(ListView list, bool virtualMode)
        {
            list.Dock = DockStyle.Fill; list.View = View.Details; list.FullRowSelect = true;
            list.HideSelection = false; list.MultiSelect = false; list.GridLines = false;
            list.VirtualMode = virtualMode; list.HeaderStyle = ColumnHeaderStyle.Clickable;
        }
        private void UpdateDates()
        {
            bool busy = job != null;
            fromLabel.Text = mode.SelectedIndex == 1 ? "Before" : "From";
            from.Enabled = !busy && mode.SelectedIndex != 2;
            to.Enabled = !busy && mode.SelectedIndex == 0;
            toLabel.Enabled = to.Enabled;
            fromLabel.Enabled = from.Enabled;
        }
        private void UpdateSelection()
        {
            copy.Enabled = locate.Enabled = job == null && files.SelectedIndices.Count == 1;
        }
        private void SetBusy(bool busy)
        {
            root.Enabled = browse.Enabled = mode.Enabled = owner.Enabled = scan.Enabled = document.Enabled = auditSettings.Enabled = !busy;
            cancel.Enabled = busy; search.Enabled = apply.Enabled = !busy && result != null;
            export.Enabled = !busy && result != null && !result.RootFailed;
            issues.Enabled = !busy && result != null && result.Progress.Issues > 0;
            types.Enabled = files.Enabled = !busy;
            UpdateDates(); UpdateSelection();
        }
        private void ChooseFolder()
        {
            using (var dialog = new FolderBrowserDialog { Description = "Select a local or network folder", ShowNewFolderButton = false })
            {
                if (dialog.ShowDialog(this) == DialogResult.OK) root.Text = dialog.SelectedPath;
            }
        }
        private bool AuditRootMatches()
        {
            try { return String.Equals(auditClientRoot, ScanOptions.Normalize(root.Text), StringComparison.OrdinalIgnoreCase); }
            catch (ArgumentException) { return false; }
        }
        private void UpdateAuditLabel()
        {
            auditStatus.Text = audit == null ? "Audit not configured — actual writer unknown" :
                !AuditRootMatches() ? "Scan folder changed — update audit mapping" :
                audit.Server + " | " + audit.ServerRoot + (audit.EventLogPath.Length != 0 ? " (EVTX)" : " (Security log)");
        }
        private void ChooseAudit()
        {
            using (var dialog = new Form { Text = "Windows file-write audit", Size = new Size(680, 385),
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false })
            {
                var entries = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 3, RowCount = 6 };
                entries.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
                entries.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                entries.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 85));
                entries.RowStyles.Add(new RowStyle(SizeType.Absolute, 84));
                entries.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
                entries.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
                entries.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
                entries.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
                entries.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
                dialog.Controls.Add(entries);
                var explanation = new Label { Dock = DockStyle.Fill, Text = "Requires existing successful file-write auditing and permission to read the server Security event log, or an IT-provided EVTX export. Map the current scan folder to its exact server-local folder. A matching write is evidence, not proof of a completed save." };
                entries.Controls.Add(explanation, 0, 0); entries.SetColumnSpan(explanation, 3);
                var server = new TextBox { Dock = DockStyle.Fill, Text = audit == null ? "" : audit.Server };
                var serverFolder = new TextBox { Dock = DockStyle.Fill, Text = audit == null ? "" : audit.ServerRoot };
                var evtx = new TextBox { Dock = DockStyle.Fill, Text = audit == null ? "" : audit.EventLogPath };
                var tolerance = new NumericUpDown { Minimum = 1, Maximum = 900, Value = audit == null ? 120 : audit.ToleranceSeconds, Width = 100 };
                entries.Controls.Add(LabelFor("File server name"), 0, 1); entries.Controls.Add(server, 1, 1); entries.SetColumnSpan(server, 2);
                entries.Controls.Add(LabelFor("Server-local folder"), 0, 2); entries.Controls.Add(serverFolder, 1, 2); entries.SetColumnSpan(serverFolder, 2);
                entries.Controls.Add(LabelFor("EVTX (optional)"), 0, 3); entries.Controls.Add(evtx, 1, 3);
                var select = new Button(); Setup(select, "Browse...", 78); entries.Controls.Add(select, 2, 3);
                select.Click += delegate
                {
                    using (var picker = new OpenFileDialog { Filter = "Windows event logs (*.evtx)|*.evtx", CheckFileExists = true })
                        if (picker.ShowDialog(dialog) == DialogResult.OK) evtx.Text = picker.FileName;
                };
                entries.Controls.Add(LabelFor("Timestamp window (s)"), 0, 4); entries.Controls.Add(tolerance, 1, 4);
                var buttons = Bar(); entries.Controls.Add(buttons, 0, 5); entries.SetColumnSpan(buttons, 3);
                var save = new Button(); Setup(save, "Use this audit", 115); buttons.Controls.Add(save);
                var disable = new Button(); Setup(disable, "Disable audit", 115); buttons.Controls.Add(disable);
                var close = new Button { DialogResult = DialogResult.Cancel }; Setup(close, "Cancel", 80); buttons.Controls.Add(close);
                dialog.CancelButton = close;
                save.Click += delegate
                {
                    try
                    {
                        string client = ScanOptions.Normalize(root.Text);
                        var chosen = new AuditOptions(server.Text, serverFolder.Text, evtx.Text, (int)tolerance.Value);
                        if (MessageBox.Show(dialog, "Confirm that this exact client folder maps to the exact server-local folder:\n" +
                            client + "\n" + chosen.ServerRoot, "Confirm audit mapping", MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question) != DialogResult.Yes) return;
                        audit = chosen; auditClientRoot = client; UpdateAuditLabel();
                        dialog.DialogResult = DialogResult.OK;
                    }
                    catch (Exception ex) { MessageBox.Show(dialog, ex.Message, "Audit settings", MessageBoxButtons.OK, MessageBoxIcon.Error); }
                };
                disable.Click += delegate { audit = null; auditClientRoot = null; UpdateAuditLabel(); dialog.DialogResult = DialogResult.OK; };
                dialog.ShowDialog(this);
            }
        }
        private void StartScan()
        {
            ScanOptions options;
            try
            {
                if (audit != null && !AuditRootMatches())
                    throw new ArgumentException("Scan folder changed. Reconfigure or disable writer audit before scanning.");
                options = new ScanOptions(root.Text, (ScanMode)mode.SelectedIndex, from.Value, to.Value, owner.Checked, document.Checked, audit);
            }
            catch (Exception ex) { Error(ex.Message); return; }
            result = null; selectedType = null; search.Clear();
            populating = true; types.Items.Clear(); populating = false;
            files.VirtualListSize = 0; visible.Clear();
            cancellation = new CancellationTokenSource();
            progress = new ScanProgress();
            var token = cancellation.Token;
            var currentProgress = progress;
            job = Task.Factory.StartNew(delegate { return Scanner.Run(options, currentProgress, token); },
                CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
            SetBusy(true); summary.Text = "Scanning..."; status.Text = "Enumerating files";
            timer.Start();
        }
        private void Poll()
        {
            if (job == null) return;
            summary.Text = String.Format("{0:N0} files examined  |  {1:N0} matches  |  {2:N0} folders  |  {3:N0} issues  |  {4:N0} reparse entries skipped",
                progress.Files, progress.Matches, progress.Directories, progress.Issues, progress.Skipped);
            folderStatus.Text = progress.CurrentFolder;
            if (!job.IsCompleted) return;
            timer.Stop();
            try
            {
                result = job.GetAwaiter().GetResult();
                PopulateTypes();
                Filter();
                status.Text = result.RootFailed ? "Root inaccessible" : result.Cancelled ? "Cancelled — partial results" :
                    result.Progress.Issues > 0 || result.Progress.Skipped > 0 ? "Complete with warnings" : "Complete";
                int correlated = result.Files.FindAll(delegate(FileRecord f) { return f.AuditStatus == "Correlated server write"; }).Count;
                folderStatus.Text = String.Format("{0:N0} correlated writers; {1:N0} issues; {2:N0} reparse entries skipped; {3:N0} owner failures",
                    correlated, result.Progress.Issues, result.Progress.Skipped, result.Progress.OwnerFailures);
            }
            catch (Exception ex) { status.Text = "Scan failed"; Error(ex.Message); }
            finally { job = null; cancellation.Dispose(); cancellation = null; SetBusy(false); }
        }
        private sealed class TypeStat { public string Extension; public long Count; public decimal Bytes; }
        private void PopulateTypes()
        {
            var counts = new Dictionary<string, TypeStat>(StringComparer.OrdinalIgnoreCase);
            foreach (var f in result.Files)
            {
                TypeStat s;
                if (!counts.TryGetValue(f.Extension, out s)) { s = new TypeStat { Extension = f.Extension }; counts.Add(f.Extension, s); }
                s.Count++; s.Bytes += f.Bytes;
            }
            var ordered = new List<TypeStat>(counts.Values);
            ordered.Sort(delegate(TypeStat a, TypeStat b) { int n = b.Count.CompareTo(a.Count); return n == 0 ? String.CompareOrdinal(a.Extension, b.Extension) : n; });
            populating = true; types.BeginUpdate();
            try
            {
                types.Items.Clear();
                decimal total = 0; foreach (var s in ordered) total += s.Bytes;
                var all = new ListViewItem(new[] { "All types", result.Files.Count.ToString("N0"), SizeText(total) });
                types.Items.Add(all); all.Selected = true;
                foreach (var s in ordered)
                {
                    var item = new ListViewItem(new[] { TypeName(s.Extension), s.Count.ToString("N0"), SizeText(s.Bytes) });
                    item.Tag = s.Extension; types.Items.Add(item);
                }
            }
            finally { types.EndUpdate(); populating = false; }
        }
        private static string TypeName(string extension) { return extension.Length == 0 ? "(no extension)" : extension; }
        private static string SizeText(decimal bytes)
        {
            string[] units = { "B", "KiB", "MiB", "GiB", "TiB", "PiB" };
            int index = 0;
            while (bytes >= 1024 && index < units.Length - 1) { bytes /= 1024; index++; }
            return bytes.ToString(index == 0 ? "N0" : "N1") + " " + units[index];
        }
        private static bool Contains(string value, string term) { return value != null && value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0; }
        private void Filter()
        {
            if (result == null) return;
            string term = search.Text.Trim();
            files.BeginUpdate();
            try
            {
                files.SelectedIndices.Clear();
                files.VirtualListSize = 0; visible.Clear();
                foreach (var f in result.Files)
                {
                    if (selectedType != null && !String.Equals(f.Extension, selectedType, StringComparison.OrdinalIgnoreCase)) continue;
                    if (term.Length > 0 && !(Contains(f.Name, term) || Contains(f.Folder, term) || Contains(f.Owner, term) || Contains(f.AuditWriter, term) || Contains(f.DocumentLastSavedBy, term) || Contains(f.AuditStatus, term) || Contains(f.DocumentStatus, term) || Contains(TypeName(f.Extension), term))) continue;
                    visible.Add(f);
                }
                visible.Sort(CompareFiles);
                files.VirtualListSize = visible.Count;
            }
            finally { files.EndUpdate(); }
            summary.Text = String.Format("{0:N0} displayed  |  {1:N0} date matches  |  {2:N0} files examined", visible.Count, result.Files.Count, result.Progress.Files);
            UpdateSelection();
        }
        private int CompareFiles(FileRecord a, FileRecord b)
        {
            int n;
            switch (sortColumn)
            {
                case 0: n = StringComparer.OrdinalIgnoreCase.Compare(a.Name, b.Name); break;
                case 1: n = StringComparer.OrdinalIgnoreCase.Compare(a.Folder, b.Folder); break;
                case 3: n = StringComparer.OrdinalIgnoreCase.Compare(a.AuditWriter, b.AuditWriter); break;
                case 4: n = StringComparer.OrdinalIgnoreCase.Compare(a.DocumentLastSavedBy, b.DocumentLastSavedBy); break;
                case 5: n = StringComparer.OrdinalIgnoreCase.Compare(a.AuditStatus, b.AuditStatus); break;
                case 6: n = StringComparer.OrdinalIgnoreCase.Compare(a.Owner, b.Owner); break;
                case 7: n = StringComparer.OrdinalIgnoreCase.Compare(a.Extension, b.Extension); break;
                case 8: n = a.Bytes.CompareTo(b.Bytes); break;
                case 9: n = Nullable.Compare(a.AuditWriteUtc, b.AuditWriteUtc); break;
                case 10: n = StringComparer.OrdinalIgnoreCase.Compare(a.DocumentStatus, b.DocumentStatus); break;
                case 11: n = StringComparer.OrdinalIgnoreCase.Compare(a.OwnerStatus, b.OwnerStatus); break;
                case 12: n = StringComparer.OrdinalIgnoreCase.Compare(a.AuditComputer, b.AuditComputer); break;
                case 13: n = StringComparer.OrdinalIgnoreCase.Compare(a.AuditRecordId, b.AuditRecordId); break;
                default: n = a.ModifiedUtc.CompareTo(b.ModifiedUtc); break;
            }
            if (n == 0) return StringComparer.OrdinalIgnoreCase.Compare(a.FullPath, b.FullPath);
            return ascending ? n : -n;
        }
        private void RetrieveFile(object sender, RetrieveVirtualItemEventArgs e)
        {
            if (e.ItemIndex < 0 || e.ItemIndex >= visible.Count) { e.Item = new ListViewItem(""); return; }
            FileRecord f = visible[e.ItemIndex];
            e.Item = new ListViewItem(new[] { f.Name, f.Folder, f.ModifiedLocal.ToString("yyyy-MM-dd HH:mm:ss"),
                f.AuditWriter, f.DocumentLastSavedBy, f.AuditStatus, f.Owner, TypeName(f.Extension), SizeText(f.Bytes),
                f.AuditWriteUtc.HasValue ? f.AuditWriteUtc.Value.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss") : "",
                f.DocumentStatus, f.OwnerStatus, f.AuditComputer, f.AuditRecordId });
        }
        private void UseSelection(bool openFolder)
        {
            if (job != null || files.SelectedIndices.Count != 1) return;
            int index = files.SelectedIndices[0];
            if (index < 0 || index >= visible.Count) return;
            string path = visible[index].FullPath;
            try
            {
                if (openFolder) Process.Start("explorer.exe", "/select,\"" + path + "\"");
                else Clipboard.SetText(path);
            }
            catch (Exception ex) { Error(ex.Message); }
        }
        private void ExportFiles()
        {
            using (var dialog = new SaveFileDialog { Filter = "CSV report (*.csv)|*.csv", FileName = "WorkTrack-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".csv", OverwritePrompt = true })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { Reports.WriteFiles(dialog.FileName, visible); status.Text = "Exported " + visible.Count.ToString("N0") + " displayed files"; }
                catch (Exception ex) { Error(ex.Message + "\nChoose a new filename; reports never overwrite existing files."); }
            }
        }
        private void ShowIssues()
        {
            if (result == null) return;
            using (var dialog = new Form { Text = "Scan issues", Size = new Size(1000, 530), StartPosition = FormStartPosition.CenterParent })
            {
                var list = new ListView(); SetupList(list, false);
                list.Columns.Add("Operation", 130); list.Columns.Add("Path", 450); list.Columns.Add("Code", 55); list.Columns.Add("Message", 300);
                list.BeginUpdate();
                foreach (var i in result.Issues) list.Items.Add(new ListViewItem(new[] { i.Operation, i.Path, i.Code.ToString(), i.Message }));
                list.EndUpdate(); dialog.Controls.Add(list);
                var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40 };
                var save = new Button(); Setup(save, "Export issues...", 120); bar.Controls.Add(save);
                bar.Controls.Add(LabelFor(String.Format("Showing {0:N0} of {1:N0} issues.", result.Issues.Count, result.Progress.Issues)));
                dialog.Controls.Add(bar);
                save.Click += delegate
                {
                    using (var picker = new SaveFileDialog { Filter = "CSV report (*.csv)|*.csv", FileName = "WorkTrack-issues-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".csv" })
                        if (picker.ShowDialog(dialog) == DialogResult.OK)
                            try { Reports.WriteIssues(picker.FileName, result.Issues); } catch (Exception ex) { Error(ex.Message); }
                };
                dialog.ShowDialog(this);
            }
        }
        private void Error(string message) { MessageBox.Show(this, message, "Work Track", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }
}
