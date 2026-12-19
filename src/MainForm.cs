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
        private readonly CheckBox owner = new CheckBox();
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
        private int sortColumn = 3;
        private bool ascending = false, populating;
        private string selectedType = null;

        public MainForm(string initialPath, ScanMode initialMode, DateTime initialFrom, DateTime initialTo, bool includeOwner)
        {
            Text = "Work Track  |  File review";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(1340, 820);
            MinimumSize = new Size(900, 580);
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.FromArgb(245, 247, 250);
            AutoScaleMode = AutoScaleMode.Dpi;

            var body = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 6 };
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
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

            var review = Bar();
            review.Controls.Add(LabelFor("Search results"));
            search.Width = 215; search.AccessibleName = "Filter by name, path, extension or owner"; review.Controls.Add(search);
            Setup(apply, "Filter", 65); review.Controls.Add(apply);
            Setup(export, "Export CSV...", 103); review.Controls.Add(export);
            Setup(issues, "Scan issues...", 103); review.Controls.Add(issues);
            Setup(copy, "Copy path", 90); review.Controls.Add(copy);
            Setup(locate, "Show folder", 95); review.Controls.Add(locate);
            body.Controls.Add(review, 0, 2);

            var split = new SplitContainer { Dock = DockStyle.Fill, Size = new Size(1300, 500), FixedPanel = FixedPanel.Panel1, SplitterDistance = 250, SplitterWidth = 6, Panel1MinSize = 170, Panel2MinSize = 350 };
            body.Controls.Add(split, 0, 3);
            SetupList(types, false);
            types.Columns.Add("File type", 112); types.Columns.Add("Files", 60, HorizontalAlignment.Right); types.Columns.Add("Size", 76, HorizontalAlignment.Right);
            split.Panel1.Controls.Add(types);
            SetupList(files, true);
            files.Columns.Add("File name", 245);
            files.Columns.Add("Folder path", 350);
            files.Columns.Add("File owner", 180);
            files.Columns.Add("Date modified", 150);
            files.Columns.Add("Type", 76);
            files.Columns.Add("Size", 95, HorizontalAlignment.Right);
            files.Columns.Add("Owner status", 120);
            split.Panel2.Controls.Add(files);

            summary.Dock = DockStyle.Fill; summary.TextAlign = ContentAlignment.MiddleLeft; summary.Font = new Font(Font, FontStyle.Bold);
            summary.Text = "Choose a folder and date filter to begin.";
            body.Controls.Add(summary, 0, 4);
            var statusBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            status.AutoSize = true; status.Text = "Ready"; status.ForeColor = Color.FromArgb(62, 76, 92);
            folderStatus.Dock = DockStyle.Fill; folderStatus.AutoEllipsis = true; folderStatus.ForeColor = status.ForeColor;
            statusBar.Controls.Add(status, 0, 0); statusBar.Controls.Add(folderStatus, 1, 0);
            body.Controls.Add(statusBar, 0, 5);

            browse.Click += delegate { ChooseFolder(); };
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
                else { sortColumn = e.Column; ascending = e.Column != 3 && e.Column != 5; }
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

        public static void ShowApp(string path, ScanMode mode, DateTime from, DateTime to, bool owner)
        {
            Application.EnableVisualStyles();
            using (var window = new MainForm(path, mode, from, to, owner)) Application.Run(window);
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
            root.Enabled = browse.Enabled = mode.Enabled = owner.Enabled = scan.Enabled = !busy;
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
        private void StartScan()
        {
            ScanOptions options;
            try { options = new ScanOptions(root.Text, (ScanMode)mode.SelectedIndex, from.Value, to.Value, owner.Checked); }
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
                folderStatus.Text = String.Format("{0:N0} folders examined; {1:N0} issues; {2:N0} reparse entries skipped; {3:N0} owner failures",
                    result.Progress.Directories, result.Progress.Issues, result.Progress.Skipped, result.Progress.OwnerFailures);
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
        private static bool Contains(string value, string term) { return value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0; }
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
                    if (term.Length > 0 && !(Contains(f.Name, term) || Contains(f.Folder, term) || Contains(f.Owner, term) || Contains(TypeName(f.Extension), term))) continue;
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
                case 2: n = StringComparer.OrdinalIgnoreCase.Compare(a.Owner, b.Owner); break;
                case 4: n = StringComparer.OrdinalIgnoreCase.Compare(a.Extension, b.Extension); break;
                case 5: n = a.Bytes.CompareTo(b.Bytes); break;
                case 6: n = StringComparer.OrdinalIgnoreCase.Compare(a.OwnerStatus, b.OwnerStatus); break;
                default: n = a.ModifiedUtc.CompareTo(b.ModifiedUtc); break;
            }
            if (n == 0) return StringComparer.OrdinalIgnoreCase.Compare(a.FullPath, b.FullPath);
            return ascending ? n : -n;
        }
        private void RetrieveFile(object sender, RetrieveVirtualItemEventArgs e)
        {
            if (e.ItemIndex < 0 || e.ItemIndex >= visible.Count) { e.Item = new ListViewItem(""); return; }
            FileRecord f = visible[e.ItemIndex];
            e.Item = new ListViewItem(new[] { f.Name, f.Folder, f.Owner, f.ModifiedLocal.ToString("yyyy-MM-dd HH:mm:ss"), TypeName(f.Extension), SizeText(f.Bytes), f.OwnerStatus });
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
