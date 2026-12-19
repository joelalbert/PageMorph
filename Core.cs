using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace PageMorph;

public static class Ext
{
    public static readonly string[] Word = [".doc", ".docx", ".docm", ".rtf", ".odt"];
    public static readonly string[] Excel = [".xls", ".xlsx", ".xlsm", ".xlsb"];
    public static readonly string[] Ppt = [".ppt", ".pptx", ".pptm", ".pps", ".ppsx"];
    public static readonly string[] Office = [.. Word, .. Excel, .. Ppt];
    public static readonly string[] Pdf = [".pdf"];
    public static readonly string[] Image = [".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".webp"];
    public static readonly string[] All = [.. Office, .. Pdf, .. Image];
}

public sealed class Options
{
    public string Task = "auto";
    public List<string> Files = new();
    public string? OutDir;
    public bool Overwrite;
    public string OcrMode = "Auto";     // Auto | Force OCR | Off
    public string Lang = "eng";
    public int Threads;                  // 0 = auto
    public bool KeepBreaks;
    public string ModeA = "";            // per-task choice (see MainForm.Cfg)
    public string SpecB = "";            // per-task text (page list, dpi, name ...)
    public bool Combine = true;          // images -> one PDF
    public bool SearchableImages;        // images -> OCR'd PDF
}

public sealed class PasswordSkipped : Exception
{
    public PasswordSkipped(string m) : base(m) { }
}

public sealed record Summary(int Ok, int Failed, List<string> OkFiles, List<string> FailedFiles,
                             List<string> Remaining, List<string> Outputs, bool Cancelled);

// ---------------------------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------------------------
public sealed class Settings
{
    public string Task { get; set; } = "auto";
    public string OutDir { get; set; } = "";
    public string Lang { get; set; } = "eng";
    public string OcrMode { get; set; } = "Auto";
    public int Threads { get; set; }
    public bool Overwrite { get; set; }
    public bool OpenFolder { get; set; } = true;
    public bool HideTessWarning { get; set; }

    static string FilePath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PageMorph", "settings.json");

    public static Settings Load()
    {
        try { return JsonSerializer.Deserialize<Settings>(File.ReadAllText(FilePath)) ?? new(); }
        catch { return new(); }
    }

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { /* never let settings break the app */ }
    }
}

// ---------------------------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------------------------
public static class Util
{
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    static extern int StrCmpLogicalW(string a, string b);

    /// <summary>Windows' own "natural" ordering (page2 before page10), same as Explorer.</summary>
    public static int Natural(string a, string b) => StrCmpLogicalW(a, b);

    public static List<string> ScanFolder(string folder, string[] exts, bool recursive)
    {
        var opt = new EnumerationOptions { RecurseSubdirectories = recursive, IgnoreInaccessible = true };
        var list = Directory.EnumerateFiles(folder, "*", opt)
            .Where(p => exts.Contains(Path.GetExtension(p).ToLowerInvariant()) && !Path.GetFileName(p).StartsWith("~$"))
            .ToList();
        list.Sort(Natural);
        return list;
    }

    /// <summary>Write into a temp file first; only a successful write replaces the final file.</summary>
    public static string Staged(string final, Action<string> write)
    {
        string td = Path.Combine(Path.GetTempPath(), "pm_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(td);
        try
        {
            string tmp = Path.Combine(td, Path.GetFileName(final));
            write(tmp);
            if (!File.Exists(tmp)) throw new InvalidOperationException("no output was produced");
            Directory.CreateDirectory(Path.GetDirectoryName(final)!);
            File.Move(tmp, final, true);
        }
        finally { try { Directory.Delete(td, true); } catch { } }
        return final;
    }

    public static string TempDir()
    {
        string td = Path.Combine(Path.GetTempPath(), "pm_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(td);
        return td;
    }

    public static void OpenFolder(string path)
    {
        try { Process.Start(new ProcessStartInfo("explorer.exe", $"\"{path}\"") { UseShellExecute = true }); } catch { }
    }

    public static string HumanSize(long n)
    {
        string[] u = ["B", "KB", "MB", "GB"];
        double d = n; int i = 0;
        while (d >= 1024 && i < u.Length - 1) { d /= 1024; i++; }
        return i == 0 ? $"{d:0} {u[i]}" : $"{d:0.0} {u[i]}";
    }

    /// <summary>A copy of every page, with document properties; the result carries no password.</summary>
    public static PdfDocument CloneDoc(PdfDocument src)
    {
        var d = new PdfDocument();
        d.Info.Title = src.Info.Title; d.Info.Author = src.Info.Author;
        d.Info.Subject = src.Info.Subject; d.Info.Keywords = src.Info.Keywords;
        foreach (var p in src.Pages) d.AddPage(p);
        return d;
    }
}

// ---------------------------------------------------------------------------------------------
// Page lists: "1-3, 7, 9-5, last-1"
// ---------------------------------------------------------------------------------------------
public static class PageSpec
{
    static readonly Regex Tok = new(@"^(\d+|last|end)(?:-(\d+|last|end))?$", RegexOptions.IgnoreCase);

    static List<Match> Tokens(string spec)
    {
        spec = spec.Replace('–', '-').Replace('—', '-');
        spec = Regex.Replace(spec.Trim(), @"\s*-\s*", "-");
        var res = new List<Match>();
        foreach (var t in Regex.Split(spec, @"[,;\s]+"))
        {
            if (t.Length == 0) continue;
            var m = Tok.Match(t);
            if (!m.Success) throw new FormatException($"'{t}' is not a valid page or range");
            res.Add(m);
        }
        return res;
    }

    public static void CheckSyntax(string spec)
    {
        if (Tokens(spec).Count == 0) throw new FormatException("enter at least one page");
    }

    public static List<List<int>> Groups(string spec, int n)
    {
        int Val(int v) => v >= 1 && v <= n ? v : throw new FormatException($"page {v} is out of range (this PDF has {n} pages)");
        int Num(string x) => x is "last" or "end" ? n : int.Parse(x);
        bool IsWord(string x) => x.Equals("last", StringComparison.OrdinalIgnoreCase) || x.Equals("end", StringComparison.OrdinalIgnoreCase);

        var groups = new List<List<int>>();
        foreach (var m in Tokens(spec))
        {
            string first = m.Groups[1].Value.ToLowerInvariant();
            string second = m.Groups[2].Value.ToLowerInvariant();
            if (IsWord(first) && second.Length > 0 && char.IsDigit(second[0]))
            {   // last-N = N pages before the last page
                int back = int.Parse(second);
                if (n - back < 1) throw new FormatException($"'{first}-{second}' goes past the first page (this PDF has {n} pages)");
                groups.Add([n - back - 1]);
                continue;
            }
            int a = Val(Num(first));
            int b = second.Length > 0 ? Val(Num(second)) : a;
            var g = new List<int>();
            if (a <= b) for (int i = a - 1; i <= b - 1; i++) g.Add(i);
            else for (int i = a - 1; i >= b - 1; i--) g.Add(i);
            groups.Add(g);
        }
        return groups;
    }

    public static List<int> Pages(string spec, int n, bool ordered = false)
    {
        var flat = Groups(spec, n).SelectMany(g => g).ToList();
        return ordered ? flat : flat.Distinct().OrderBy(x => x).ToList();
    }
}

// ---------------------------------------------------------------------------------------------
// Conversion context
// ---------------------------------------------------------------------------------------------
public sealed class Ctx : IDisposable
{
    public readonly Options O;
    public readonly Action<string> Log;
    public readonly CancellationToken Ct;
    public readonly OfficeApps Office = new();
    public readonly int Workers;
    public int Base, Total = 1;

    readonly Action<double> _progress;
    readonly Func<string, int, string?> _ask;
    readonly List<string> _known = new();
    readonly HashSet<string> _claimed = new(StringComparer.OrdinalIgnoreCase);
    readonly HashSet<string> _inputs;

    public Ctx(Options o, Action<string> log, Action<double> progress, CancellationToken ct, Func<string, int, string?> askPassword)
    {
        O = o; Log = log; _progress = progress; Ct = ct; _ask = askPassword;
        Workers = o.Threads > 0 ? o.Threads : Math.Clamp(Environment.ProcessorCount, 1, 8);
        _inputs = new(o.Files.Select(Path.GetFullPath), StringComparer.OrdinalIgnoreCase);
    }

    public void Progress(double f) => _progress((Base + Math.Clamp(f, 0, 1)) / Total);

    bool Busy(string q) =>
        _claimed.Contains(Path.GetFullPath(q)) || _inputs.Contains(Path.GetFullPath(q)) ||
        (!O.Overwrite && (File.Exists(q) || Directory.Exists(q)));

    /// <summary>Reserve an output name (" (1)", " (2)" ...). Source files and earlier outputs are never overwritten.</summary>
    public string Claim(string p, bool dir = false)
    {
        string q = p; int i = 1;
        while (Busy(q))
        {
            q = dir ? $"{p} ({i})"
                    : Path.Combine(Path.GetDirectoryName(p)!, $"{Path.GetFileNameWithoutExtension(p)} ({i}){Path.GetExtension(p)}");
            i++;
        }
        _claimed.Add(Path.GetFullPath(q));
        return q;
    }

    string Dir(string src) => O.OutDir ?? Path.GetDirectoryName(Path.GetFullPath(src))!;
    public string OutFile(string src, string suffix, string ext) =>
        Claim(Path.Combine(Dir(src), Path.GetFileNameWithoutExtension(src) + suffix + ext));
    public string OutFolder(string src, string suffix) =>
        Claim(Path.Combine(Dir(src), Path.GetFileNameWithoutExtension(src) + suffix), true);

    /// <summary>Open a PDF for reading. Asks for a password (3 tries) when needed.</summary>
    public PdfDocument OpenPdf(string path, out string? password)
    {
        string name = Path.GetFileName(path);
        string? used = null; int attempts = 0; bool skipped = false;
        var queue = new Queue<string>(_known);

        void Provider(PdfPasswordProviderArgs a)
        {
            if (queue.Count > 0) { used = a.Password = queue.Dequeue(); return; }
            if (attempts >= 3) { a.Abort = true; return; }
            var pw = _ask(name, attempts++);
            if (pw == null) { skipped = true; a.Abort = true; return; }
            used = a.Password = pw;
        }

        PdfDocument doc;
        try { doc = PdfReader.Open(path, PdfDocumentOpenMode.Import, Provider); }
        catch (Exception e)
        {
            if (skipped) throw new PasswordSkipped($"password required for {name} (skipped)");
            if (attempts >= 3) throw new InvalidOperationException("wrong password (3 attempts)");
            throw new InvalidOperationException($"could not open {name} (damaged or not a PDF?): {e.Message}", e);
        }
        if (doc.PageCount == 0) { doc.Dispose(); throw new InvalidOperationException($"{name} has no pages"); }
        if (used != null && !_known.Contains(used)) _known.Add(used);
        password = used;
        return doc;
    }

    public void Dispose() => Office.Dispose();
}
