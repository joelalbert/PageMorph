using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using Wpf.Ui.Appearance;

namespace PageMorph;

public sealed record FileRow(int Index, string Display, string Folder, string Status);

public partial class MainWindow : Wpf.Ui.Controls.FluentWindow
{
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

    static readonly Dictionary<string, (string LabelA, string[] ItemsA, string LabelB, string HintB)> Cfg = new()
    {
        ["auto"] = ("PDFs become", ["Word (.docx)", "Searchable PDF"], "", ""),
        ["img2pdf"] = ("Page size", ["A4 (fit)", "Original size"], "", ""),
        ["pdf2img"] = ("Format", ["PNG", "JPG"], "DPI", "200"),
        ["split"] = ("Split", ["Every page", "Every N pages", "Custom ranges"], "N or ranges", "e.g. 10  or  1-3, 4-6, 7"),
        ["rotate"] = ("Rotate", ["90° clockwise", "180°", "90° counter-clockwise"], "Pages", "blank = all, or 1-3, 7"),
        ["delete"] = ("", [], "Pages to delete", "e.g. 2, 5-7, last-1, last"),
        ["reorder"] = ("", [], "New order", "e.g. 3, 1, 2, 5-9 (unlisted pages follow)"),
        ["merge"] = ("", [], "File name", "merged"),
    };

    readonly Settings _cfg = Settings.Load();
    readonly List<string> _files = new();
    readonly Dictionary<string, string> _status = new(StringComparer.OrdinalIgnoreCase);
    List<string> _retry = new();
    CancellationTokenSource? _cts;
    bool _busy, _closing;

    string[] CurrentExt => TaskList.First(t => t.Label == (string)TaskBox.SelectedItem).Ext;
    string TaskKey => TaskList.First(t => t.Label == (string)TaskBox.SelectedItem).Key;

    public MainWindow()
    {
        InitializeComponent();
        SystemThemeWatcher.Watch(this);   // follows Windows light / dark mode

        TaskBox.ItemsSource = TaskList.Select(t => t.Label).ToList();
        ThreadsBox.ItemsSource = new[] { "Auto", "1", "2", "3", "4", "6", "8" };
        LangBox.ItemsSource = new[] { "eng", "eng+hin", "eng+mal", "hin", "mal" };
        ExistsBox.ItemsSource = new[] { "Auto-rename", "Overwrite" };
        Restore();
        OnTaskChanged();

        TaskBox.SelectionChanged += (_, _) => OnTaskChanged();

        // Drag and drop: accept files and folders anywhere in the window
        PreviewDragOver += OnDragOver;
        FileList.PreviewDragOver += OnDragOver;
        Drop += OnDrop;
        FileList.Drop += OnDrop;
        FileList.KeyDown += (_, e) => { if (e.Key == System.Windows.Input.Key.Delete) Remove_Click(this, new RoutedEventArgs()); };

        Closing += OnClosing;
        ContentRendered += (_, _) => CheckTesseract();
    }

    // ---------------------------------------------------------------------------- settings
    void Restore()
    {
        TaskBox.SelectedItem = TaskList.FirstOrDefault(t => t.Key == _cfg.Task).Label ?? TaskList[0].Label;
        OutBox.Text = Directory.Exists(_cfg.OutDir) ? _cfg.OutDir : "";
        LangBox.Text = _cfg.Lang;
        ThreadsBox.SelectedItem = _cfg.Threads == 0 ? "Auto" : _cfg.Threads.ToString();
        if (ThreadsBox.SelectedIndex < 0) ThreadsBox.SelectedIndex = 0;
        ExistsBox.SelectedIndex = _cfg.Overwrite ? 1 : 0;
        OpenWhenDoneBox.IsChecked = _cfg.OpenFolder;
    }

    void SaveSettings()
    {
        _cfg.Task = TaskKey; _cfg.OutDir = OutBox.Text.Trim(); _cfg.Lang = LangBox.Text.Trim();
        _cfg.OcrMode = OcrModeBox.SelectedItem as string ?? "Auto";
        _cfg.Threads = int.TryParse(ThreadsBox.SelectedItem as string, out var t) ? t : 0;
        _cfg.Overwrite = ExistsBox.SelectedIndex == 1; _cfg.OpenFolder = OpenWhenDoneBox.IsChecked == true;
        _cfg.Save();
    }

    static Visibility Vis(bool v) => v ? Visibility.Visible : Visibility.Collapsed;

    void OnTaskChanged()
    {
        string key = TaskKey;
        _files.RemoveAll(f => !CurrentExt.Contains(Path.GetExtension(f).ToLowerInvariant()));
        _status.Clear(); _retry.Clear(); RetryBtn.IsEnabled = false; RetryBtn.Content = "Retry failed";
        RefreshList();

        OcrPanel.Visibility = Vis(OcrTasks.Contains(key));
        KeepBox.Visibility = Vis(key is "auto" or "pdf2word");
        ImgOcrBox.Visibility = Vis(key == "img2pdf");
        CombineBox.Visibility = Vis(key == "img2pdf");
        OcrModeBox.IsEnabled = key is "auto" or "pdf2word" or "searchable";
        OcrModeBox.ItemsSource = key == "searchable" ? new[] { "Auto", "Force OCR" } : new[] { "Auto", "Force OCR", "Off" };
        string wanted = key == "searchable" && _cfg.OcrMode == "Off" ? "Auto" : _cfg.OcrMode;
        OcrModeBox.SelectedItem = wanted is "Auto" or "Force OCR" or "Off" ? wanted : "Auto";
        if (OcrModeBox.SelectedIndex < 0) OcrModeBox.SelectedIndex = 0;

        bool has = Cfg.TryGetValue(key, out var c);
        TaskPanel.Visibility = Vis(has);
        if (!has) return;
        LabelA.Visibility = OptABox.Visibility = Vis(c.ItemsA.Length > 0);
        LabelA.Text = c.LabelA;
        OptABox.ItemsSource = c.ItemsA;
        if (c.ItemsA.Length > 0) OptABox.SelectedIndex = 0;
        LabelB.Visibility = OptBBox.Visibility = Vis(c.LabelB.Length > 0);
        LabelB.Text = c.LabelB;
        bool prefill = key is "pdf2img" or "merge";
        OptBBox.Text = prefill ? c.HintB : "";
        OptBBox.PlaceholderText = prefill ? "" : c.HintB;
    }

    // ---------------------------------------------------------------------------- files
    void AddFiles_Click(object s, RoutedEventArgs e)
    {
        var d = new OpenFileDialog
        {
            Multiselect = true, Title = "Select files",
            Filter = $"Supported files|{string.Join(";", CurrentExt.Select(x => "*" + x))}|All files|*.*"
        };
        if (d.ShowDialog(this) == true) AddPaths(d.FileNames);
    }

    void AddFolder_Click(object s, RoutedEventArgs e)
    {
        var d = new OpenFolderDialog { Title = "Select a folder" };
        if (d.ShowDialog(this) != true) return;
        var found = Util.ScanFolder(d.FolderName, CurrentExt, RecursiveBox.IsChecked == true);
        if (found.Count == 0) AppendLog("No matching files in that folder.");
        AddPaths(found);
    }

    void OnDragOver(object s, DragEventArgs e)
    {
        e.Effects = !_busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    void OnDrop(object s, DragEventArgs e)
    {
        e.Handled = true;
        if (_busy || e.Data.GetData(DataFormats.FileDrop) is not string[] items) return;
        var found = new List<string>(); var ignored = new List<string>();
        foreach (var p in items)
        {
            if (Directory.Exists(p)) found.AddRange(Util.ScanFolder(p, CurrentExt, RecursiveBox.IsChecked == true));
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
        RefreshList();
    }

    List<int> SelectedIndices() => FileList.SelectedItems.Cast<FileRow>().Select(r => r.Index).OrderBy(i => i).ToList();

    void Remove_Click(object s, RoutedEventArgs e)
    {
        if (_busy) return;
        var gone = SelectedIndices().ToHashSet();
        for (int i = _files.Count - 1; i >= 0; i--) if (gone.Contains(i)) { _status.Remove(_files[i]); _files.RemoveAt(i); }
        RefreshList();
    }

    void Move(int delta)
    {
        if (_busy) return;
        var idx = SelectedIndices();
        if (idx.Count == 0 || (delta < 0 && idx[0] == 0) || (delta > 0 && idx[^1] == _files.Count - 1)) return;
        if (delta > 0) idx.Reverse();
        foreach (int i in idx) (_files[i + delta], _files[i]) = (_files[i], _files[i + delta]);
        RefreshList();
        var rows = FileList.ItemsSource.Cast<FileRow>().ToList();
        foreach (int i in idx) FileList.SelectedItems.Add(rows[i + delta]);
    }

    void Up_Click(object s, RoutedEventArgs e) => Move(-1);
    void Down_Click(object s, RoutedEventArgs e) => Move(1);
    void Sort_Click(object s, RoutedEventArgs e) { if (!_busy) { _files.Sort(Util.Natural); RefreshList(); } }
    void Clear_Click(object s, RoutedEventArgs e) { if (!_busy) { _files.Clear(); _status.Clear(); RefreshList(); } }

    void RefreshList()
    {
        var rows = new List<FileRow>();
        for (int i = 0; i < _files.Count; i++)
        {
            string p = _files[i];
            _status.TryGetValue(p, out var st);
            string mark = st == "ok" ? "✓  " : st == "fail" ? "✗  " : "";
            rows.Add(new FileRow(i, mark + Path.GetFileName(p), Path.GetDirectoryName(p) ?? "", st ?? ""));
        }
        FileList.ItemsSource = rows;
        DropHint.Visibility = Vis(rows.Count == 0);
        CountText.Text = $"{rows.Count} file{(rows.Count == 1 ? "" : "s")}";
    }

    void Browse_Click(object s, RoutedEventArgs e)
    {
        var d = new OpenFolderDialog { Title = "Choose output folder" };
        if (d.ShowDialog(this) == true) OutBox.Text = d.FolderName;
    }

    // ---------------------------------------------------------------------------- log / tesseract
    void AppendLog(string text) { LogBox.AppendText(text + Environment.NewLine); LogBox.ScrollToEnd(); }

    void SaveLog_Click(object s, RoutedEventArgs e)
    {
        if (LogBox.Text.Length == 0) { System.Windows.MessageBox.Show(this, "The log is empty.", "Save log"); return; }
        var d = new SaveFileDialog { Filter = "Text file|*.txt", FileName = $"pagemorph-log-{DateTime.Now:yyyyMMdd-HHmmss}.txt" };
        if (d.ShowDialog(this) == true) File.WriteAllText(d.FileName, LogBox.Text, Encoding.UTF8);
    }

    void CheckTesseract()
    {
        if (Ocr.Locate())
        {
            var langs = Ocr.Languages();
            if (langs.Count > 0)
            {
                string current = LangBox.Text;
                var items = langs.Concat(langs.Where(l => l != "eng" && langs.Contains("eng") && langs.Count <= 12).Select(l => "eng+" + l)).ToList();
                LangBox.ItemsSource = items;
                LangBox.Text = current;
            }
            var missing = Ocr.MissingLanguages(LangBox.Text);
            if (missing.Count > 0) AppendLog($"Note: OCR language pack(s) {string.Join(", ", missing)} are not installed. See {Ocr.LangPacksUrl}");
            return;
        }
        AppendLog("Tesseract OCR not found: OCR features are unavailable until it is installed.");
        if (_cfg.HideTessWarning) return;
        var r = System.Windows.MessageBox.Show(this, Ocr.MissingMessage + "\n\nOpen the download page now?",
            "Tesseract OCR not found", MessageBoxButton.YesNo, MessageBoxImage.Warning);
        if (r == MessageBoxResult.Yes) Process.Start(new ProcessStartInfo(Ocr.DownloadUrl) { UseShellExecute = true });
        _cfg.HideTessWarning = true; _cfg.Save();   // warn once; the log line above still appears each launch
    }

    // ---------------------------------------------------------------------------- running
    Options Collect(List<string> files)
    {
        string outp = OutBox.Text.Trim();
        return new Options
        {
            Task = TaskKey, Files = files, OutDir = outp.Length > 0 ? outp : null,
            Overwrite = ExistsBox.SelectedIndex == 1,
            OcrMode = OcrModeBox.SelectedItem as string ?? "Auto",
            Lang = LangBox.Text.Trim().Length > 0 ? LangBox.Text.Trim() : "eng",
            Threads = int.TryParse(ThreadsBox.SelectedItem as string, out var t) ? t : 0,
            KeepBreaks = KeepBox.IsChecked == true, ModeA = OptABox.SelectedItem as string ?? "", SpecB = OptBBox.Text,
            Combine = CombineBox.IsChecked == true, SearchableImages = ImgOcrBox.IsChecked == true,
        };
    }

    static string? Validate(Options o)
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

    void Go_Click(object s, RoutedEventArgs e) => Start(null);
    void Retry_Click(object s, RoutedEventArgs e) { if (_retry.Count > 0 && !_busy) Start(_retry.ToList()); }
    void Cancel_Click(object s, RoutedEventArgs e) { _cts?.Cancel(); CancelBtn.IsEnabled = false; AppendLog("Cancelling after the current step…"); }

    void Start(List<string>? files)
    {
        if (_busy) return;
        var o = Collect(files ?? _files.ToList());
        if (o.Files.Count == 0) { System.Windows.MessageBox.Show(this, "Add at least one file first.", "Nothing to do"); return; }
        if (Validate(o) is { } problem)
        {
            System.Windows.MessageBox.Show(this, problem, "Check your settings", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        SaveSettings();
        _busy = true; _cts = new CancellationTokenSource();
        foreach (var f in o.Files) _status.Remove(f);
        RefreshList();
        GoBtn.IsEnabled = false; GoBtn.Content = "Working…"; CancelBtn.IsEnabled = true; RetryBtn.IsEnabled = false; Bar.Value = 0;

        var ct = _cts.Token;
        void UI(Action a) => Dispatcher.BeginInvoke(a);
        var thread = new Thread(() =>
        {
            Summary result;
            try
            {
                result = Tasks.RunBatch(o,
                    t => UI(() => AppendLog(t)),
                    f => UI(() => Bar.Value = Math.Clamp(f * 1000, 0, 1000)),
                    ct,
                    (name, attempt) => ct.IsCancellationRequested ? null
                        : Dispatcher.Invoke(() => PasswordDialog.Ask(this, name, attempt)));
            }
            catch (Exception ex)
            {
                UI(() => AppendLog("✗ " + ex.Message));
                result = new Summary(0, o.Files.Count, new(), o.Files.ToList(), new(), new(), false);
            }
            UI(() => Finish(result));
        });
        thread.SetApartmentState(ApartmentState.STA);   // Office COM needs a single-threaded apartment
        thread.IsBackground = true;
        thread.Start();
    }

    void Finish(Summary r)
    {
        _busy = false;
        AppendLog($"\nDone. {r.Ok} succeeded, {r.Failed} failed{(r.Cancelled ? ", cancelled." : ".")}");
        GoBtn.IsEnabled = true; GoBtn.Content = "Convert"; CancelBtn.IsEnabled = false;
        foreach (var f in r.OkFiles) _status[f] = "ok";
        foreach (var f in r.FailedFiles) _status[f] = "fail";
        RefreshList();
        _retry = r.FailedFiles.Concat(r.Remaining).ToList();
        RetryBtn.IsEnabled = _retry.Count > 0;
        RetryBtn.Content = _retry.Count > 0 ? $"Retry ({_retry.Count})" : "Retry failed";
        SaveSettings();

        if (_closing) { Close(); return; }
        if (OpenWhenDoneBox.IsChecked == true && r.Outputs.Count > 0 && !r.Cancelled)
        {
            string first = r.Outputs[0];
            Util.OpenFolder(OutBox.Text.Trim().Length > 0 ? OutBox.Text.Trim() : Directory.Exists(first) ? first : Path.GetDirectoryName(first)!);
        }
        if (r.Cancelled)
            System.Windows.MessageBox.Show(this, $"Stopped. {r.Ok} finished, {r.Failed} failed, {r.Remaining.Count} not started.", "Cancelled");
        else if (r.Failed > 0)
            System.Windows.MessageBox.Show(this, $"{r.Ok} succeeded, {r.Failed} failed. See the log; use Retry to try the failed ones again.",
                "Finished with errors", MessageBoxButton.OK, MessageBoxImage.Warning);
        else
            System.Windows.MessageBox.Show(this, $"All {r.Ok} item(s) done.", "Finished");
    }

    void OnClosing(object? s, CancelEventArgs e)
    {
        if (_busy)
        {
            e.Cancel = true;
            if (System.Windows.MessageBox.Show(this, "A conversion is running. Cancel it and quit?", "Quit", MessageBoxButton.YesNo) == MessageBoxResult.Yes)
            { _closing = true; _cts?.Cancel(); CancelBtn.IsEnabled = false; }
            return;
        }
        SaveSettings();
    }
}
