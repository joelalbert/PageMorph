using System.Diagnostics;
using System.IO.Compression;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using PDFtoImage;

namespace PageMorph;

// ---------------------------------------------------------------------------------------------
// Microsoft Office via COM (late-bound, so no Office assemblies are needed to build)
// Must be used from one STA thread (the batch runs on one).
// ---------------------------------------------------------------------------------------------
public sealed class OfficeApps : IDisposable
{
    const string NoPassword = "no-password-supplied"; // makes protected files fail instead of prompting
    static readonly TimeSpan Timeout = TimeSpan.FromMinutes(10);

    readonly Dictionary<string, dynamic> _apps = new();
    readonly Dictionary<string, int> _pids = new();

    dynamic App(string kind)
    {
        if (_apps.TryGetValue(kind, out var existing)) return existing;
        string prog = kind switch { "word" => "Word.Application", "excel" => "Excel.Application", _ => "PowerPoint.Application" };
        string exe = kind switch { "word" => "WINWORD", "excel" => "EXCEL", _ => "POWERPNT" };
        var type = Type.GetTypeFromProgID(prog)
                   ?? throw new InvalidOperationException($"Microsoft {kind} is not installed on this computer.");
        var before = Process.GetProcessesByName(exe).Select(p => p.Id).ToHashSet();
        dynamic app = Activator.CreateInstance(type)!;
        try
        {
            if (kind != "powerpoint") app.Visible = false;
            if (kind == "word") app.DisplayAlerts = 0; else app.DisplayAlerts = false;
        }
        catch { }
        Thread.Sleep(300);
        var proc = Process.GetProcessesByName(exe).FirstOrDefault(p => !before.Contains(p.Id));
        _apps[kind] = app;
        _pids[kind] = proc?.Id ?? 0;
        return app;
    }

    static bool Alive(dynamic app) { try { _ = app.Name; return true; } catch { return false; } }

    void Run(string kind, Action<dynamic> work, CancellationToken ct, TimeSpan? limit = null)
    {
        var lim = limit ?? Timeout;
        dynamic app = App(kind);
        int pid = _pids.GetValueOrDefault(kind);
        bool fired = false;
        using var done = new CancellationTokenSource();
        var watchdog = Task.Run(async () =>
        {
            try
            {
                var end = DateTime.UtcNow + lim;
                while (true)
                {
                    await Task.Delay(500, done.Token);
                    if (ct.IsCancellationRequested || DateTime.UtcNow > end)
                    {
                        fired = true;
                        if (pid != 0) try { Process.GetProcessById(pid).Kill(true); } catch { }
                        return;
                    }
                }
            }
            catch (OperationCanceledException) { }
        });
        try { work(app); }
        catch (Exception e)
        {
            if (fired || !Alive(app)) { _apps.Remove(kind); _pids.Remove(kind); }  // next file starts a fresh one
            if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
            if (fired) throw new TimeoutException($"Microsoft {kind} did not finish within {lim.TotalMinutes:0} minutes and was stopped. If a Word window or dialog was waiting for you, that is why");
            if (e.Message.Contains("password", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("this file is password-protected; remove the password first");
            throw;
        }
        finally { done.Cancel(); }
    }

    public void ConvertToPdf(string kind, string src, string dst, CancellationToken ct)
    {
        string path = Path.GetFullPath(src), outp = Path.GetFullPath(dst);
        Run(kind, app =>
        {
            if (kind == "word")
            {
                dynamic doc = app.Documents.Open(FileName: path, ConfirmConversions: false, ReadOnly: true,
                    AddToRecentFiles: false, PasswordDocument: NoPassword, NoEncodingDialog: true);
                try { doc.ExportAsFixedFormat(outp, 17); } finally { doc.Close(false); }   // 17 = PDF
            }
            else if (kind == "excel")
            {
                dynamic wb = app.Workbooks.Open(path, 0, true, Type.Missing, NoPassword);
                try { wb.ExportAsFixedFormat(0, outp); } finally { wb.Close(false); }      // 0 = PDF
            }
            else
            {
                dynamic pres = app.Presentations.Open(path, -1, 0, 0);                      // read-only, untitled, no window
                try { pres.SaveAs(outp, 32); } finally { pres.Close(); }                    // 32 = PDF
            }
        }, ct);
    }

    /// <summary>
    /// Word opens a PDF, re-flows it into an editable document, and saves it as .docx.
    /// Word is made visible for this step so that any dialog it shows can be seen and answered,
    /// and the wait is limited to 5 minutes.
    /// </summary>
    public void PdfToDocx(string src, string dst, CancellationToken ct)
    {
        string path = Path.GetFullPath(src), outp = Path.GetFullPath(dst);
        Run("word", app =>
        {
            try { app.Visible = true; } catch { }
            dynamic doc = app.Documents.Open(FileName: path, ConfirmConversions: false, ReadOnly: true,
                AddToRecentFiles: false, Revert: false, Visible: true, OpenAndRepair: false, NoEncodingDialog: true);
            try { doc.SaveAs2(outp, 16); } finally { doc.Close(false); }                    // 16 = wdFormatDocumentDefault
            try { app.Visible = false; } catch { }
        }, ct, TimeSpan.FromMinutes(5));
    }

    public void Dispose()
    {
        foreach (var (kind, app) in _apps)
        {
            try { if (kind == "word") app.Quit(0); else app.Quit(); } catch { }
            try { Marshal.ReleaseComObject(app); } catch { }
        }
        _apps.Clear(); _pids.Clear();
    }
}

// ---------------------------------------------------------------------------------------------
// Tesseract (external program, found on PATH or in the default install folders)
// ---------------------------------------------------------------------------------------------
public static class Ocr
{
    public const string DownloadUrl = "https://github.com/UB-Mannheim/tesseract/wiki";
    public const string LangPacksUrl = "https://github.com/tesseract-ocr/tessdata_fast";
    public static readonly string MissingMessage =
        "Tesseract OCR was not found on this computer (checked the PATH and the default install folders).\n\n" +
        "OCR features (scanned PDFs, images, Force OCR) need it. Install Tesseract and tick the language packs " +
        "you need (e.g. Hindi, Malayalam) during setup, then run your conversion again.\n\n" + "Download: " + DownloadUrl;

    static string? _exe;
    static List<string>? _langs;

    public static bool Locate()
    {
        if (_exe != null && File.Exists(_exe)) return true;
        var candidates = new List<string>();
        foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator))
            if (dir.Length > 0) candidates.Add(Path.Combine(dir.Trim('"'), "tesseract.exe"));
        candidates.Add(@"C:\Program Files\Tesseract-OCR\tesseract.exe");
        candidates.Add(@"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe");
        var local = Environment.GetEnvironmentVariable("LOCALAPPDATA");
        if (local != null) candidates.Add(Path.Combine(local, "Programs", "Tesseract-OCR", "tesseract.exe"));
        _exe = candidates.FirstOrDefault(File.Exists);
        _langs = null;
        return _exe != null;
    }

    public static List<string> Languages()
    {
        if (_langs != null) return _langs;
        try
        {
            var psi = new ProcessStartInfo(_exe!, "--list-langs")
            { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false, CreateNoWindow = true };
            using var p = Process.Start(psi)!;
            string text = p.StandardOutput.ReadToEnd() + "\n" + p.StandardError.ReadToEnd();
            p.WaitForExit(30000);
            _langs = text.Split('\n').Select(l => l.Trim())
                .Where(l => Regex.IsMatch(l, "^[A-Za-z0-9_]+$") && l != "osd").Distinct().OrderBy(l => l).ToList();
        }
        catch { _langs = new(); }
        return _langs;
    }

    public static List<string> MissingLanguages(string lang)
    {
        var have = Languages();
        if (have.Count == 0) return new();
        return lang.Split('+').Select(x => x.Trim()).Where(x => x.Length > 0 && !have.Contains(x)).ToList();
    }

    public static void Need(string lang)
    {
        if (!Locate()) throw new InvalidOperationException(MissingMessage);
        var missing = MissingLanguages(lang);
        if (missing.Count > 0)
            throw new InvalidOperationException(
                $"Tesseract has no language pack for: {string.Join(", ", missing)}.\n" +
                $"Installed: {string.Join(", ", Languages())}.\n" +
                $"Re-run the Tesseract installer and tick the extra languages, or download the .traineddata " +
                $"file(s) from {LangPacksUrl} into {Path.Combine(Path.GetDirectoryName(_exe!)!, "tessdata")}");
    }

    static byte[] RunProcess(IEnumerable<string> args, CancellationToken ct, TimeSpan timeout, bool singleThread)
    {
        var psi = new ProcessStartInfo(_exe!)
        { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false, CreateNoWindow = true };
        foreach (var a in args) psi.ArgumentList.Add(a);
        if (singleThread) psi.Environment["OMP_THREAD_LIMIT"] = "1";   // parallel pages: one thread each
        using var p = Process.Start(psi)!;
        var ms = new MemoryStream();
        var outTask = p.StandardOutput.BaseStream.CopyToAsync(ms);
        var errTask = p.StandardError.ReadToEndAsync();
        var sw = Stopwatch.StartNew();
        while (!p.WaitForExit(100))
        {
            if (ct.IsCancellationRequested) { try { p.Kill(true); } catch { } throw new OperationCanceledException(ct); }
            if (sw.Elapsed > timeout) { try { p.Kill(true); } catch { } throw new TimeoutException($"OCR took longer than {timeout.TotalSeconds:0} seconds on one page"); }
        }
        outTask.Wait(); errTask.Wait();
        if (p.ExitCode != 0)
            throw new InvalidOperationException("Tesseract failed: " + (errTask.Result.Trim() is { Length: > 0 } e ? e : $"exit code {p.ExitCode}"));
        return ms.ToArray();
    }

    /// <summary>
    /// OCR the given pages in parallel. asPdf = false: result is UTF-8 text; true: a one-page PDF
    /// (page picture + invisible text). Pages are rendered one at a time (PDFium is single-threaded)
    /// and handed to a pool of Tesseract processes; each result goes to onResult as soon as it is ready.
    /// </summary>
    public static void Run(Ctx c, string pdfPath, string? password, IList<int> pages, bool asPdf,
                           Action<int, byte[]> onResult, Action<int, int>? onDone = null)
    {
        Need(c.O.Lang);
        const int dpi = 300;
        string td = Util.TempDir();
        using var abort = CancellationTokenSource.CreateLinkedTokenSource(c.Ct);
        using var sem = new SemaphoreSlim(c.Workers);
        var tasks = new List<Task>();
        var gate = new object();
        int finished = 0;
        bool single = c.Workers > 1;
        try
        {
            foreach (int i in pages)
            {
                sem.Wait(abort.Token);
                abort.Token.ThrowIfCancellationRequested();

                string png = Path.Combine(td, $"p{i}.png");
                Conversion.SavePng(png, pdfPath, i, password, new RenderOptions { Dpi = dpi });

                string input = png;
                if (asPdf)   // JPEG keeps the OCR'd PDF small
                {
                    input = Path.Combine(td, $"p{i}.jpg");
                    using (var bmp = new Bitmap(png))
                    {
                        var enc = ImageCodecInfo.GetImageEncoders().First(e => e.MimeType == "image/jpeg");
                        using var ep = new EncoderParameters(1);
                        ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 85L);
                        bmp.Save(input, enc, ep);
                    }
                    File.Delete(png);
                }

                int page = i;
                tasks.Add(Task.Run(() =>
                {
                    try
                    {
                        byte[] result;
                        var limit = TimeSpan.FromSeconds(300);
                        if (!asPdf)
                            result = RunProcess([input, "stdout", "-l", c.O.Lang, "--dpi", dpi.ToString()], abort.Token, limit, single);
                        else
                        {
                            string baseName = Path.Combine(td, $"o{page}");
                            RunProcess([input, baseName, "-l", c.O.Lang, "--dpi", dpi.ToString(), "pdf"], abort.Token, limit, single);
                            result = File.ReadAllBytes(baseName + ".pdf");
                            File.Delete(baseName + ".pdf");
                        }
                        lock (gate) { onResult(page, result); finished++; onDone?.Invoke(finished, pages.Count); }
                    }
                    catch { abort.Cancel(); throw; }
                    finally { sem.Release(); try { File.Delete(input); } catch { } }
                }));
            }
            Task.WaitAll(tasks.ToArray());
        }
        catch (Exception e)
        {
            abort.Cancel();
            try { Task.WaitAll(tasks.ToArray()); } catch { }
            if (c.Ct.IsCancellationRequested) throw new OperationCanceledException(c.Ct);
            var real = (e as AggregateException)?.Flatten().InnerExceptions.FirstOrDefault(x => x is not OperationCanceledException) ?? e;
            if (real is OperationCanceledException) throw;
            throw real is AggregateException ? e : real;
        }
        finally { try { Directory.Delete(td, true); } catch { } }
    }
}

// ---------------------------------------------------------------------------------------------
// pdf2docx, run as a separate helper program (pdf2docx-helper.exe, kept next to PageMorph.exe)
// ---------------------------------------------------------------------------------------------
public static class Pdf2DocxHelper
{
    /// <summary>
    /// The helper (a PyInstaller "onedir" folder) is zipped inside PageMorph.exe. The first time it is needed it
    /// is unpacked to %LOCALAPPDATA%\PageMorph\helper\<build id>; after that it starts instantly.
    /// For development, a pdf2docx-helper.exe sitting next to PageMorph.exe is used if nothing is embedded.
    /// </summary>
    public static string? Find(Action<string>? log = null)
    {
        var asm = typeof(Pdf2DocxHelper).Assembly;
        using var res = asm.GetManifestResourceStream("helper.zip");
        if (res == null)
        {
            string dir = Path.GetDirectoryName(Environment.ProcessPath) ?? AppContext.BaseDirectory;
            string p = Path.Combine(dir, "pdf2docx-helper.exe");
            return File.Exists(p) ? p : null;
        }

        string key = asm.ManifestModule.ModuleVersionId.ToString("N");   // changes with every build
        string parent = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PageMorph", "helper");
        string root = Path.Combine(parent, key);
        string exe = Path.Combine(root, "pdf2docx-helper.exe");
        if (File.Exists(exe) && File.Exists(Path.Combine(root, ".ok"))) return exe;

        log?.Invoke("  unpacking the PDF converter (first use only, may take a minute)");
        Directory.CreateDirectory(parent);
        string tmp = root + ".tmp-" + Guid.NewGuid().ToString("N");
        try
        {
            ZipFile.ExtractToDirectory(res, tmp);
            File.WriteAllText(Path.Combine(tmp, ".ok"), "");
            try { Directory.Move(tmp, root); }
            catch (IOException) { if (!File.Exists(exe)) throw; }   // another run unpacked it first
        }
        finally { try { if (Directory.Exists(tmp)) Directory.Delete(tmp, true); } catch { } }

        foreach (var old in Directory.GetDirectories(parent))      // remove helpers of older builds
            if (!string.Equals(Path.GetFileName(old), key, StringComparison.OrdinalIgnoreCase))
                try { Directory.Delete(old, true); } catch { }
        return File.Exists(exe) ? exe : null;
    }

    public static void Run(string exe, string src, string dst, CancellationToken ct, Action<double> progress)
    {
        var psi = new ProcessStartInfo(exe)
        { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false, CreateNoWindow = true };
        psi.ArgumentList.Add(src);
        psi.ArgumentList.Add(dst);
        using var p = Process.Start(psi)!;
        var err = p.StandardError.ReadToEndAsync();
        p.OutputDataReceived += (_, e) =>
        {
            if (e.Data is { } line && line.StartsWith("PROGRESS ") &&
                double.TryParse(line.AsSpan(9), System.Globalization.NumberStyles.Float,
                                System.Globalization.CultureInfo.InvariantCulture, out var f))
                progress(f);
        };
        p.BeginOutputReadLine();
        var sw = Stopwatch.StartNew();
        while (!p.WaitForExit(200))
        {
            if (ct.IsCancellationRequested) { try { p.Kill(true); } catch { } throw new OperationCanceledException(ct); }
            if (sw.Elapsed > TimeSpan.FromMinutes(60)) { try { p.Kill(true); } catch { } throw new TimeoutException("pdf2docx took longer than 60 minutes"); }
        }
        p.WaitForExit();   // let the last output lines arrive
        if (p.ExitCode != 0)
        {
            string msg = err.Result.Trim();
            throw new InvalidOperationException("pdf2docx failed: " + (msg.Length > 0 ? msg : $"exit code {p.ExitCode}"));
        }
    }
}
