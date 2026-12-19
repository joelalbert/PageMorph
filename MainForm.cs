using System.Diagnostics;
using System.Text;

namespace PageMorph;

static class Program
{
    [STAThread]
    static void Main()
    {
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm());
    }
}

sealed class PasswordForm : Form
{
    readonly TextBox _box = new() { UseSystemPasswordChar = true, Width = 340 };
    public string? Result;

    PasswordForm(string name, int attempt)
    {
        Text = "Password required";
        FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent; ClientSize = new Size(380, 150);
        var msg = new Label { Left = 20, Top = 16, Width = 340, Height = 36, Text = $"“{name}” is password-protected." };
        var err = new Label { Left = 20, Top = 52, Width = 340, ForeColor = Color.Firebrick, Text = attempt > 0 ? "That password was incorrect. Try again." : "" };
        _box.Left = 20; _box.Top = 76;
        var ok = new Button { Text = "OK", Left = 270, Top = 110, Width = 90, DialogResult = DialogResult.OK };
        var skip = new Button { Text = "Skip file", Left = 170, Top = 110, Width = 90, DialogResult = DialogResult.Cancel };
        Controls.AddRange([msg, err, _box, ok, skip]);
        AcceptButton = ok; CancelButton = skip;
    }

    public static string? Ask(IWin32Window owner, string name, int attempt)
    {
        using var f = new PasswordForm(name, attempt);
        return f.ShowDialog(owner) == DialogResult.OK ? f._box.Text : null;
    }
}

sealed class MainForm : Form
{
    // key, label, extensions, dialog label
    static readonly (string Label, string Key, string[] Ext)[] TaskList =
    [
        ("Auto (mixed files)", "auto", Ext.All),
        ("Office → PDF  (Word, Excel, PowerPoint)", "office", Ext.Office),
        ("PDF → Word", "pdf2word", Ext.Pdf),
        ("Scanned PDF → Searchable PDF", "searchable", Ext.Pdf),
        ("Images → PDF", "img2pdf", Ext.Image),
        ("PDF → Images", "pdf2img", Ext.Pdf),
        ("Merge PDFs", "merge", Ext.Pdf),
        ("Split PDF", "split", Ext.Pdf),
        ("Rotate pages", "rotate", Ext.Pdf),
        ("Delete pages", "delete", Ext.Pdf),
        ("Reorder pages", "reorder", Ext.Pdf),
        ("Compress PDF (lossless)", "compress", Ext.Pdf),
        ("Remove PDF password", "unlock", Ext.Pdf),
    ];
    static readonly HashSet<string> OcrTasks = ["auto", "pdf2word", "searchable", "img2pdf"];

    // per-task option A (a choice) and option B (text)
    static readonly Dictionary<string, (string LabelA, string[] ItemsA, string LabelB, string HintB)> Cfg = new()
    {
        ["auto"] = ("PDFs become:", ["Word (.docx)", "Searchable PDF"], "", ""),
        ["img2pdf"] = ("Page size:", ["A4 (fit)", "Original size"], "", ""),
        ["pdf2img"] = ("Format:", ["PNG", "JPG"], "DPI:", "200"),
        ["split"] = ("Split:", ["Every page", "Every N pages", "Custom ranges"], "N or ranges:", "e.g. 10  or  1-3, 4-6, 7"),
        ["rotate"] = ("Rotate:", ["90° clockwise", "180°", "90° counter-clockwise"], "Pages:", "blank = all, or 1-3, 7"),
        ["delete"] = ("", [], "Pages to delete:", "e.g. 2, 5-7, last-1, last"),
        ["reorder"] = ("", [], "New order:", "e.g. 3, 1, 2, 5-9 (unlisted pages follow)"),
        ["merge"] = ("", [], "File name:", "merged"),
    };

    readonly Settings _cfg = Settings.Load();
    readonly List<string> _files = new();
    readonly Dictionary<string, string> _status = new(StringComparer.OrdinalIgnoreCase);
    List<string> _retry = new();
    CancellationTokenSource? _cts;
    bool _busy, _closing;

    readonly ComboBox _task = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320 };
    readonly ListView _list = new() { View = View.Details, FullRowSelect = true, Dock = DockStyle.Fill, AllowDrop = true, HideSelection = false };
    readonly Label _count = new() { AutoSize = true, Anchor = AnchorStyles.Right };
    readonly CheckBox _recursive = new() { Text = "Subfolders", AutoSize = true };

    readonly FlowLayoutPanel _ocrRow = new() { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
    readonly ComboBox _ocrMode = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 100 };
    readonly ComboBox _lang = new() { Width = 110 };
    readonly ComboBox _threads = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 60 };
    readonly CheckBox _keep = new() { Text = "Keep line breaks", AutoSize = true };
    readonly CheckBox _imgOcr = new() { Text = "Make searchable (OCR)", AutoSize = true };
    readonly CheckBox _combine = new() { Text = "Combine into one PDF", AutoSize = true, Checked = true };

    readonly FlowLayoutPanel _taskRow = new() { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
    readonly Label _lblA = new() { AutoSize = true, Anchor = AnchorStyles.Left };
    readonly ComboBox _optA = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 160 };
    readonly Label _lblB = new() { AutoSize = true, Anchor = AnchorStyles.Left };
    readonly TextBox _optB = new() { Width = 260 };

    readonly ComboBox _exists = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 110 };
    readonly CheckBox _openWhenDone = new() { Text = "Open folder when finished", AutoSize = true };
    readonly TextBox _out = new() { Dock = DockStyle.Fill, PlaceholderText = "Same folder as each source file" };
    readonly TextBox _log = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill };
    readonly ProgressBar _bar = new() { Dock = DockStyle.Fill, Maximum = 1000 };
    readonly Button _go = new() { Text = "Convert", Width = 110, Height = 32 };
    readonly Button _cancel = new() { Text = "Cancel", Width = 80, Height = 32, Enabled = false };
    readonly Button _retryBtn = new() { Text = "Retry failed", Width = 100, Height = 32, Enabled = false };

    string[] CurrentExt => TaskList.First(t => t.Label == (string)_task.SelectedItem!).Ext;
    string TaskKey => TaskList.First(t => t.Label == (string)_task.SelectedItem!).Key;

    public MainForm()
    {
        Text = "PageMorph";
        ClientSize = new Size(900, 760); MinimumSize = new Size(820, 680);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);
        AllowDrop = true;

        BuildUi();
        Restore();
        OnTaskChanged();

        DragEnter += (_, e) => { if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy; };
        DragDrop += OnDrop;
        _list.DragEnter += (_, e) => { if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy; };
        _list.DragDrop += OnDrop;
        _list.KeyDown += (_, e) => { if (e.KeyCode == Keys.Delete) RemoveSelected(); };
        _task.SelectedIndexChanged += (_, _) => OnTaskChanged();
        _go.Click += (_, _) => Start(null);
        _cancel.Click += (_, _) => { _cts?.Cancel(); _cancel.Enabled = false; AppendLog("Cancelling after the current step…"); };
        _retryBtn.Click += (_, _) => { if (_retry.Count > 0 && !_busy) Start(_retry.ToList()); };
        FormClosing += OnClosing;
        Shown += (_, _) => CheckTesseract();
    }

    // ---------------------------------------------------------------------------------- UI
    void BuildUi()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 8, Padding = new Padding(14) };
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // 0 task
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // 1 file buttons
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 60));       // 2 list
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // 3 ocr row
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // 4 task row + common
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // 5 output
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 40));       // 6 log
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // 7 bottom
        Controls.Add(root);

        // 0: task
        var top = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
        top.Controls.Add(new Label { Text = "Task:", AutoSize = true, Margin = new Padding(0, 6, 6, 0) });
        _task.Items.AddRange(TaskList.Select(t => (object)t.Label).ToArray());
        top.Controls.Add(_task);
        root.Controls.Add(top, 0, 0);

        // 1: file buttons
        var btns = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
        Button B(string text, EventHandler h, int w = 90) { var b = new Button { Text = text, Width = w, Height = 28 }; b.Click += h; return b; }
        btns.Controls.AddRange([
            B("Add files…", (_, _) => AddFiles()), B("Add folder…", (_, _) => AddFolder()), _recursive,
            B("Sort A→Z", (_, _) => { if (!_busy) { _files.Sort(Util.Natural); Refresh_(); } }, 80),
            B("▲", (_, _) => Move(-1), 34), B("▼", (_, _) => Move(1), 34),
            B("Remove", (_, _) => RemoveSelected(), 70),
            B("Clear", (_, _) => { if (!_busy) { _files.Clear(); _status.Clear(); Refresh_(); } }, 60), _count]);
        root.Controls.Add(btns, 0, 1);

        // 2: list
        _list.Columns.Add("File", 320); _list.Columns.Add("Folder", 520);
        root.Controls.Add(_list, 0, 2);

        // 3: OCR row
        _ocrMode.Items.AddRange(["Auto", "Force OCR", "Off"]);
        _threads.Items.AddRange(["Auto", "1", "2", "3", "4", "6", "8"]);
        _lang.Items.AddRange(["eng", "eng+hin", "eng+mal", "hin", "mal"]);
        void L(Control c, string t) { _ocrRow.Controls.Add(new Label { Text = t, AutoSize = true, Margin = new Padding(0, 6, 4, 0) }); _ocrRow.Controls.Add(c); }
        L(_ocrMode, "OCR:"); L(_lang, "Language:"); L(_threads, "Threads:");
        _ocrRow.Controls.AddRange([_keep, _imgOcr]);
        root.Controls.Add(_ocrRow, 0, 3);

        // 4: task options + common options
        var col = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false };
        _taskRow.Controls.AddRange([_lblA, _optA, _lblB, _optB, _combine]);
        _lblA.Margin = _lblB.Margin = new Padding(0, 6, 4, 0);
        _exists.Items.AddRange(["Auto-rename", "Overwrite"]);
        var common = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
        common.Controls.Add(new Label { Text = "If a file exists:", AutoSize = true, Margin = new Padding(0, 6, 4, 0) });
        common.Controls.AddRange([_exists, _openWhenDone]);
        col.Controls.AddRange([_taskRow, common]);
        root.Controls.Add(col, 0, 4);

        // 5: output
        var outRow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, AutoSize = true };
        outRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        outRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        outRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        outRow.Controls.Add(new Label { Text = "Save to:", AutoSize = true, Margin = new Padding(0, 6, 6, 0) }, 0, 0);
        outRow.Controls.Add(_out, 1, 0);
        outRow.Controls.Add(B("Browse…", (_, _) =>
        {
            using var d = new FolderBrowserDialog();
            if (d.ShowDialog(this) == DialogResult.OK) _out.Text = d.SelectedPath;
        }), 2, 0);
        root.Controls.Add(outRow, 0, 5);

        // 6: log
        root.Controls.Add(_log, 0, 6);

        // 7: bottom
        var bottom = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, AutoSize = true };
        for (int i = 0; i < 4; i++) bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottom.Controls.Add(_go, 0, 0); bottom.Controls.Add(_cancel, 1, 0); bottom.Controls.Add(_retryBtn, 2, 0);
        bottom.Controls.Add(B("Save log…", (_, _) => SaveLog(), 90), 3, 0);
        bottom.Controls.Add(_bar, 4, 0);
        root.Controls.Add(bottom, 0, 7);
    }

    void Restore()
    {
        var label = TaskList.FirstOrDefault(t => t.Key == _cfg.Task).Label ?? TaskList[0].Label;
        _task.SelectedItem = label;
        _out.Text = Directory.Exists(_cfg.OutDir) ? _cfg.OutDir : "";
        _lang.Text = _cfg.Lang;
        _ocrMode.SelectedItem = _cfg.OcrMode is "Auto" or "Force OCR" or "Off" ? _cfg.OcrMode : "Auto";
        _threads.SelectedItem = _cfg.Threads == 0 ? "Auto" : _cfg.Threads.ToString();
        if (_threads.SelectedIndex < 0) _threads.SelectedIndex = 0;
        _exists.SelectedIndex = _cfg.Overwrite ? 1 : 0;
        _openWhenDone.Checked = _cfg.OpenFolder;
    }

    void SaveSettings()
    {
        _cfg.Task = TaskKey; _cfg.OutDir = _out.Text.Trim(); _cfg.Lang = _lang.Text.Trim();
        _cfg.OcrMode = (string)_ocrMode.SelectedItem!;
        _cfg.Threads = int.TryParse((string)_threads.SelectedItem!, out var t) ? t : 0;
        _cfg.Overwrite = _exists.SelectedIndex == 1; _cfg.OpenFolder = _openWhenDone.Checked;
        _cfg.Save();
    }

    void OnTaskChanged()
    {
        string key = TaskKey;
        _files.RemoveAll(f => !CurrentExt.Contains(Path.GetExtension(f).ToLowerInvariant()));
        _status.Clear(); _retry.Clear(); _retryBtn.Enabled = false; _retryBtn.Text = "Retry failed";
        Refresh_();

        _ocrRow.Visible = OcrTasks.Contains(key);
        bool mode = key is "auto" or "pdf2word" or "searchable";
        _ocrMode.Enabled = mode;
        _keep.Visible = key is "auto" or "pdf2word";
        _imgOcr.Visible = key == "img2pdf";
        _combine.Visible = key == "img2pdf";
        _ocrMode.Items.Clear();
        _ocrMode.Items.AddRange(key == "searchable" ? ["Auto", "Force OCR"] : ["Auto", "Force OCR", "Off"]);
        _ocrMode.SelectedItem = _cfg.OcrMode is "Off" && key == "searchable" ? "Auto" : (_cfg.OcrMode is "Auto" or "Force OCR" or "Off" ? _cfg.OcrMode : "Auto");
        if (_ocrMode.SelectedIndex < 0) _ocrMode.SelectedIndex = 0;

        bool has = Cfg.TryGetValue(key, out var c);
        _taskRow.Visible = has || key == "img2pdf";
        if (has)
        {
            _lblA.Visible = _optA.Visible = c.ItemsA.Length > 0;
            _lblA.Text = c.LabelA; _optA.Items.Clear(); _optA.Items.AddRange(c.ItemsA.Cast<object>().ToArray());
            if (_optA.Items.Count > 0) _optA.SelectedIndex = 0;
            _lblB.Visible = _optB.Visible = c.LabelB.Length > 0;
            _lblB.Text = c.LabelB; _optB.Text = key is "pdf2img" or "merge" ? c.HintB : "";
            _optB.PlaceholderText = key is "pdf2img" or "merge" ? "" : c.HintB;
        }
    }

    // ---------------------------------------------------------------------------------- files
    void AddFiles()
    {
        using var d = new OpenFileDialog { Multiselect = true, Title = "Select files",
            Filter = $"Supported files|{string.Join(";", CurrentExt.Select(e => "*" + e))}|All files|*.*" };
        if (d.ShowDialog(this) == DialogResult.OK) AddPaths(d.FileNames);
    }

    void AddFolder()
    {
        using var d = new FolderBrowserDialog();
        if (d.ShowDialog(this) != DialogResult.OK) return;
        var found = Util.ScanFolder(d.SelectedPath, CurrentExt, _recursive.Checked);
        if (found.Count == 0) AppendLog("No matching files in that folder.");
        AddPaths(found);
    }

    void OnDrop(object? s, DragEventArgs e)
    {
        if (_busy || e.Data?.GetData(DataFormats.FileDrop) is not string[] items) return;
        var found = new List<string>(); var ignored = new List<string>();
        foreach (var p in items)
        {
            if (Directory.Exists(p)) found.AddRange(Util.ScanFolder(p, CurrentExt, _recursive.Checked));
            else if (CurrentExt.Contains(Path.GetExtension(p).ToLowerInvariant())) found.Add(p);
            else ignored.Add(Path.GetFileName(p));
        }
        if (ignored.Count > 0) AppendLog("Ignored (not supported for this task): " + string.Join(", ", ignored));
        AddPaths(found);
    }

    void AddPaths(IEnumerable<string> paths)
    {
        foreach (var p in paths)
            if (CurrentExt.Contains(Path.GetExtension(p).ToLowerInvariant()) && !Path.GetFileName(p).StartsWith("~$")
                && !_files.Contains(p, StringComparer.OrdinalIgnoreCase)) _files.Add(p);
        Refresh_();
    }

    void RemoveSelected()
    {
        if (_busy) return;
        var gone = _list.SelectedIndices.Cast<int>().ToHashSet();
        for (int i = _files.Count - 1; i >= 0; i--) if (gone.Contains(i)) { _status.Remove(_files[i]); _files.RemoveAt(i); }
        Refresh_();
    }

    void Move(int delta)
    {
        if (_busy) return;
        var idx = _list.SelectedIndices.Cast<int>().OrderBy(i => i).ToList();
        if (idx.Count == 0 || (delta < 0 && idx[0] == 0) || (delta > 0 && idx[^1] == _files.Count - 1)) return;
        if (delta > 0) idx.Reverse();
        foreach (int i in idx) (_files[i + delta], _files[i]) = (_files[i], _files[i + delta]);
        Refresh_();
        foreach (int i in idx) _list.Items[i + delta].Selected = true;
    }

    void Refresh_()
    {
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var p in _files)
        {
            _status.TryGetValue(p, out var st);
            var item = new ListViewItem((st == "ok" ? "✓  " : st == "fail" ? "✗  " : "") + Path.GetFileName(p));
            item.SubItems.Add(Path.GetDirectoryName(p) ?? "");
            if (st == "ok") item.ForeColor = Color.SeaGreen; else if (st == "fail") item.ForeColor = Color.Firebrick;
            _list.Items.Add(item);
        }
        _list.EndUpdate();
        _count.Text = $"{_files.Count} file{(_files.Count == 1 ? "" : "s")}";
    }

    // ---------------------------------------------------------------------------------- running
    void AppendLog(string text) => _log.AppendText(text + Environment.NewLine);

    void SaveLog()
    {
        if (_log.TextLength == 0) { MessageBox.Show(this, "The log is empty.", "Save log"); return; }
        using var d = new SaveFileDialog { Filter = "Text file|*.txt", FileName = $"pagemorph-log-{DateTime.Now:yyyyMMdd-HHmmss}.txt" };
        if (d.ShowDialog(this) == DialogResult.OK) File.WriteAllText(d.FileName, _log.Text, Encoding.UTF8);
    }

    void CheckTesseract()
    {
        if (Ocr.Locate())
        {
            var langs = Ocr.Languages();
            if (langs.Count > 0)
            {
                var items = langs.Concat(langs.Where(l => l != "eng" && langs.Contains("eng") && langs.Count <= 12).Select(l => "eng+" + l)).ToArray();
                _lang.Items.Clear(); _lang.Items.AddRange(items);
            }
            var missing = Ocr.MissingLanguages(_lang.Text);
            if (missing.Count > 0) AppendLog($"Note: OCR language pack(s) {string.Join(", ", missing)} are not installed. See {Ocr.LangPacksUrl}");
            return;
        }
        AppendLog("Tesseract OCR not found: OCR features are unavailable until it is installed.");
        if (_cfg.HideTessWarning) return;
        var r = MessageBox.Show(this, Ocr.MissingMessage + "\n\nOpen the download page now?", "Tesseract OCR not found",
                                MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (r == DialogResult.Yes) Process.Start(new ProcessStartInfo(Ocr.DownloadUrl) { UseShellExecute = true });
        _cfg.HideTessWarning = true; _cfg.Save();   // warn once; the log line above still appears each launch
    }

    Options Collect(List<string> files)
    {
        string outp = _out.Text.Trim();
        return new Options
        {
            Task = TaskKey, Files = files, OutDir = outp.Length > 0 ? outp : null,
            Overwrite = _exists.SelectedIndex == 1,
            OcrMode = (string)_ocrMode.SelectedItem!, Lang = _lang.Text.Trim().Length > 0 ? _lang.Text.Trim() : "eng",
            Threads = int.TryParse((string)_threads.SelectedItem!, out var t) ? t : 0,
            KeepBreaks = _keep.Checked, ModeA = (string?)_optA.SelectedItem ?? "", SpecB = _optB.Text,
            Combine = _combine.Checked, SearchableImages = _imgOcr.Checked,
        };
    }

    string? Validate(Options o)
    {
        if (o.OutDir != null && !Directory.Exists(o.OutDir)) return "That output folder does not exist.";
        if (o.Task == "merge" && o.Files.Count < 2) return "Add at least two PDFs to merge.";
        try
        {
            if (o.Task is "delete" or "reorder") PageSpec.CheckSyntax(o.SpecB);
            else if (o.Task == "rotate" && o.SpecB.Trim().Length > 0) PageSpec.CheckSyntax(o.SpecB);
            else if (o.Task == "split" && o.ModeA == "Every N pages" && (!int.TryParse(o.SpecB.Trim(), out int n) || n < 1))
                return "For 'Every N pages', enter a whole number such as 10.";
            else if (o.Task == "split" && o.ModeA == "Custom ranges") PageSpec.CheckSyntax(o.SpecB);
        }
        catch (FormatException e) { return "Page list problem: " + e.Message; }
        return null;
    }

    void Start(List<string>? files)
    {
        if (_busy) return;
        var o = Collect(files ?? _files.ToList());
        if (o.Files.Count == 0) { MessageBox.Show(this, "Add at least one file first.", "Nothing to do"); return; }
        if (Validate(o) is { } problem) { MessageBox.Show(this, problem, "Check your settings", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

        SaveSettings();
        _busy = true; _cts = new CancellationTokenSource();
        foreach (var f in o.Files) _status.Remove(f);
        Refresh_();
        _go.Enabled = false; _go.Text = "Working…"; _cancel.Enabled = true; _retryBtn.Enabled = false; _bar.Value = 0;

        var ct = _cts.Token;
        var thread = new Thread(() =>
        {
            Summary s;
            try
            {
                s = Tasks.RunBatch(o,
                    t => BeginInvoke(() => AppendLog(t)),
                    f => BeginInvoke(() => _bar.Value = (int)Math.Clamp(f * 1000, 0, 1000)),
                    ct,
                    (name, attempt) => ct.IsCancellationRequested ? null
                        : (string?)Invoke(new Func<string?>(() => PasswordForm.Ask(this, name, attempt))));
            }
            catch (Exception e)
            {
                BeginInvoke(() => AppendLog("✗ " + e.Message));
                s = new Summary(0, o.Files.Count, new(), o.Files.ToList(), new(), new(), false);
            }
            BeginInvoke(() => Finish(s));
        });
        thread.SetApartmentState(ApartmentState.STA);   // Office COM needs a single-threaded apartment
        thread.IsBackground = true;
        thread.Start();
    }

    void Finish(Summary r)
    {
        _busy = false;
        AppendLog($"\nDone. {r.Ok} succeeded, {r.Failed} failed{(r.Cancelled ? ", cancelled." : ".")}");
        _go.Enabled = true; _go.Text = "Convert"; _cancel.Enabled = false;
        foreach (var f in r.OkFiles) _status[f] = "ok";
        foreach (var f in r.FailedFiles) _status[f] = "fail";
        Refresh_();
        _retry = r.FailedFiles.Concat(r.Remaining).ToList();
        _retryBtn.Enabled = _retry.Count > 0;
        _retryBtn.Text = _retry.Count > 0 ? $"Retry ({_retry.Count})" : "Retry failed";
        SaveSettings();

        if (_closing) { Close(); return; }
        if (_openWhenDone.Checked && r.Outputs.Count > 0 && !r.Cancelled)
        {
            string first = r.Outputs[0];
            Util.OpenFolder(_out.Text.Trim().Length > 0 ? _out.Text.Trim() : Directory.Exists(first) ? first : Path.GetDirectoryName(first)!);
        }
        if (r.Cancelled) MessageBox.Show(this, $"Stopped. {r.Ok} finished, {r.Failed} failed, {r.Remaining.Count} not started.", "Cancelled");
        else if (r.Failed > 0) MessageBox.Show(this, $"{r.Ok} succeeded, {r.Failed} failed. See the log; use Retry to try the failed ones again.", "Finished with errors", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        else MessageBox.Show(this, $"All {r.Ok} item(s) done.", "Finished");
    }

    void OnClosing(object? s, FormClosingEventArgs e)
    {
        if (_busy)
        {
            e.Cancel = true;
            if (MessageBox.Show(this, "A conversion is running. Cancel it and quit?", "Quit", MessageBoxButtons.YesNo) == DialogResult.Yes)
            { _closing = true; _cts?.Cancel(); _cancel.Enabled = false; }
            return;
        }
        SaveSettings();
    }
}
