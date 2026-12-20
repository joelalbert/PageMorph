using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using PDFtoImage;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PageMorph;

public static class Tasks
{
    const int ScanTextMax = 150;
    static readonly Regex Control = new(@"[\x00-\x08\x0b\x0c\x0e-\x1f]");

    // -------------------------------------------------------------------------------------
    // Page classification: "text" | "scan" | "blank"
    // -------------------------------------------------------------------------------------
    static List<string> Classify(string path, string? password)
    {
        var opts = new ParsingOptions { UseLenientParsing = true, Passwords = password == null ? new() : new() { password } };
        using var d = UglyToad.PdfPig.PdfDocument.Open(path, opts);
        var kinds = new List<string>();
        foreach (var page in d.GetPages())
        {
            int t = page.Text.Trim().Length;
            if (t >= ScanTextMax) { kinds.Add("text"); continue; }
            double area = Math.Max(page.Width * page.Height, 1.0), cover = 0;
            try { foreach (var im in page.GetImages()) cover = Math.Max(cover, im.Bounds.Width * im.Bounds.Height / area); } catch { }
            if (t > 20) kinds.Add(cover >= 0.8 ? "scan" : "text");
            else if (cover >= 0.25) kinds.Add("scan");
            else if (t == 0 && !page.Operations.Any(o => o.Operator is "S" or "f" or "B" or "re")) kinds.Add("blank");
            else kinds.Add("text");
        }
        return kinds;
    }

    // -------------------------------------------------------------------------------------
    // Convert
    // -------------------------------------------------------------------------------------
    public static List<string> OfficeToPdf(Ctx c, string src)
    {
        string ext = Path.GetExtension(src).ToLowerInvariant();
        string kind = Ext.Word.Contains(ext) ? "word" : Ext.Excel.Contains(ext) ? "excel" : "powerpoint";
        string final = c.OutFile(src, "", ".pdf");
        c.Log($"  converting with Microsoft {kind}");
        Util.Staged(final, tmp => c.Office.ConvertToPdf(kind, src, tmp, c.Ct));
        return [final];
    }

    static void WriteDocx(string path, List<string> pages, bool keepBreaks)
    {
        using var d = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
        var main = d.AddMainDocumentPart();
        main.Document = new W.Document(new W.Body());
        var body = main.Document.Body!;
        void Para(string s) => body.Append(new W.Paragraph(new W.Run(
            new W.Text(s) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve })));
        for (int i = 0; i < pages.Count; i++)
        {
            if (i > 0) body.Append(new W.Paragraph(new W.Run(new W.Break { Type = W.BreakValues.Page })));
            string text = Control.Replace(pages[i], "");
            if (keepBreaks)
                foreach (var line in text.Split('\n')) Para(line.TrimEnd('\r'));
            else
                foreach (var block in Regex.Split(text, @"\n\s*\n"))
                {
                    var joined = string.Join(" ", block.Split('\n').Select(l => l.Trim())).Trim();
                    if (joined.Length > 0) Para(joined);
                }
        }
        main.Document.Save();
    }

    public static List<string> PdfToWord(Ctx c, string src)
    {
        var o = c.O;
        string final = c.OutFile(src, "", ".docx");
        using var doc = c.OpenPdf(src, out var pw);
        int n = doc.PageCount;
        if (pw != null) c.Log("  note: the source is protected; the result is not");

        var kinds = Classify(src, pw);
        var scans = Enumerable.Range(0, n).Where(i => kinds[i] == "scan").ToList();
        var digital = Enumerable.Range(0, n).Where(i => kinds[i] == "text").ToList();
        bool few = digital.Count > 0 && scans.Count <= 0.2 * (scans.Count + digital.Count);

        // Digital PDF (or only a few picture pages): let Word re-flow it, keeping tables and columns
        if (o.OcrMode != "Force OCR" && (o.OcrMode == "Off" || scans.Count == 0 || few))
        {
            var helper = Pdf2DocxHelper.Find(c.Log);
            if (helper != null) c.Log("  converting with pdf2docx (layout preserved)");
            else c.Log($"  the pdf2docx helper is not included in this build; using Microsoft Word for {n} page(s) (layout may differ)");
            if (scans.Count > 0 && o.OcrMode == "Auto")
                c.Log($"  note: {scans.Count} image-only page(s) stay pictures; use Force OCR to read them as text");
            string source = src, unlocked = "";
            if (pw != null)
            {
                unlocked = Path.Combine(Path.GetTempPath(), $"pm_{Guid.NewGuid():N}.pdf");
                using var copy = Util.CloneDoc(doc);
                copy.Save(unlocked);
                source = unlocked;
            }
            try
            {
                Util.Staged(final, tmp =>
                {
                    if (helper != null) Pdf2DocxHelper.Run(helper, source, tmp, c.Ct, f => c.Progress(f));
                    else { c.Office.PdfToDocx(source, tmp, c.Ct); c.Log("  Word finished"); }
                });
            }
            finally { if (unlocked.Length > 0) try { File.Delete(unlocked); } catch { } }
            return [final];
        }

        // Mostly scanned, or Force OCR: OCR page by page and write a plain .docx
        var need = Enumerable.Range(0, n).Where(i => (o.OcrMode == "Force OCR" && kinds[i] != "blank") ||
                                                     (o.OcrMode == "Auto" && kinds[i] == "scan")).ToList();
        var texts = new string[n];
        for (int i = 0; i < n; i++) texts[i] = "";

        if (need.Count > 0)
        {
            c.Log($"  running OCR ({o.Lang}) on {need.Count} page(s) with {c.Workers} thread(s)");
            Ocr.Run(c, src, pw, need, false, (i, data) => texts[i] = System.Text.Encoding.UTF8.GetString(data),
                    (k, t) => c.Progress(0.9 * k / t));
        }
        var needSet = need.ToHashSet();
        if (digital.Count > 0)
        {
            using var pig = UglyToad.PdfPig.PdfDocument.Open(src,
                new ParsingOptions { UseLenientParsing = true, Passwords = pw == null ? new() : new() { pw } });
            foreach (int i in digital.Where(i => !needSet.Contains(i)))
                texts[i] = ContentOrderTextExtractor.GetText(pig.GetPage(i + 1));
        }
        Util.Staged(final, tmp => WriteDocx(tmp, texts.ToList(), o.KeepBreaks));
        return [final];
    }

    /// <summary>Scanned pages become "picture + invisible text" pages; pages with text are copied as they are.</summary>
    static int BuildSearchable(Ctx c, string src, string dst, bool force)
    {
        using var inDoc = c.OpenPdf(src, out var pw);
        int n = inDoc.PageCount;
        var kinds = Classify(src, pw);
        var need = Enumerable.Range(0, n).Where(i => (force && kinds[i] != "blank") || kinds[i] == "scan").ToList();
        string td = Util.TempDir();
        var opened = new List<PdfSharp.Pdf.PdfDocument>();
        try
        {
            if (need.Count > 0)
            {
                c.Log($"  running OCR ({c.O.Lang}) on {need.Count} of {n} page(s) with {c.Workers} thread(s)");
                Ocr.Run(c, src, pw, need, true, (i, data) => File.WriteAllBytes(Path.Combine(td, $"o{i}.pdf"), data),
                        (k, t) => c.Progress(0.9 * k / t));
            }
            else c.Log("  no page needed OCR (use Force OCR to redo pages that already have text)");

            using var outDoc = new PdfSharp.Pdf.PdfDocument();
            outDoc.Info.Title = inDoc.Info.Title; outDoc.Info.Author = inDoc.Info.Author;
            outDoc.Info.Subject = inDoc.Info.Subject; outDoc.Info.Keywords = inDoc.Info.Keywords;
            var needSet = need.ToHashSet();
            for (int i = 0; i < n; i++)
            {
                if (needSet.Contains(i))
                {
                    var od = PdfReader.Open(Path.Combine(td, $"o{i}.pdf"), PdfDocumentOpenMode.Import);
                    opened.Add(od);
                    outDoc.AddPage(od.Pages[0]);
                }
                else outDoc.AddPage(inDoc.Pages[i]);
            }
            outDoc.Save(dst);
        }
        finally
        {
            foreach (var d in opened) d.Dispose();
            try { Directory.Delete(td, true); } catch { }
        }
        return need.Count;
    }

    public static List<string> PdfToSearchable(Ctx c, string src)
    {
        string final = c.OutFile(src, "_searchable", ".pdf");
        Util.Staged(final, tmp => BuildSearchable(c, src, tmp, c.O.OcrMode == "Force OCR"));
        return [final];
    }

    public static List<string> ImagesToPdf(Ctx c, List<string> files)
    {
        var o = c.O;
        bool combine = o.Combine && files.Count > 1;
        bool a4 = o.ModeA.StartsWith("A4");
        string final = c.OutFile(files[0], combine ? "_combined" : "", ".pdf");

        using var doc = new PdfSharp.Pdf.PdfDocument();
        for (int k = 0; k < files.Count; k++)
        {
            c.Ct.ThrowIfCancellationRequested();
            using var img = XImage.FromFile(files[k]);
            double w = img.PixelWidth, h = img.PixelHeight;
            var page = doc.AddPage();
            XRect rect;
            if (a4)
            {
                double pw = h >= w ? 595 : 842, ph = h >= w ? 842 : 595;
                double s = Math.Min(pw / w, ph / h), iw = w * s, ih = h * s;
                page.Width = XUnit.FromPoint(pw); page.Height = XUnit.FromPoint(ph);
                rect = new XRect((pw - iw) / 2, (ph - ih) / 2, iw, ih);
            }
            else
            {
                double d = img.HorizontalResolution is >= 50 and <= 1200 ? img.HorizontalResolution : 96;
                double pw = w * 72 / d, ph = h * 72 / d;
                page.Width = XUnit.FromPoint(pw); page.Height = XUnit.FromPoint(ph);
                rect = new XRect(0, 0, pw, ph);
            }
            using var g = XGraphics.FromPdfPage(page);
            g.DrawImage(img, rect);
            c.Progress((o.SearchableImages ? 0.4 : 0.9) * (k + 1) / files.Count);
        }

        Util.Staged(final, tmp =>
        {
            if (!o.SearchableImages) { doc.Save(tmp); return; }
            string plain = tmp + ".plain.pdf";
            doc.Save(plain);
            BuildSearchable(c, plain, tmp, false);
        });
        return [final];
    }

    public static List<string> PdfToImages(Ctx c, string src)
    {
        bool png = c.O.ModeA != "JPG";
        int dpi = int.TryParse(c.O.SpecB, out var d) && d is >= 50 and <= 1200 ? d : 200;
        using var doc = c.OpenPdf(src, out var pw);
        int n = doc.PageCount;
        string folder = c.OutFolder(src, "_images");
        Directory.CreateDirectory(folder);
        int width = Math.Max(3, n.ToString().Length);
        c.Log($"  rendering {n} page(s) at {dpi} DPI to {(png ? "PNG" : "JPG")}");
        for (int i = 0; i < n; i++)
        {
            c.Ct.ThrowIfCancellationRequested();
            string target = Path.Combine(folder, $"{Path.GetFileNameWithoutExtension(src)}_page_{(i + 1).ToString().PadLeft(width, '0')}{(png ? ".png" : ".jpg")}");
            var ro = new RenderOptions { Dpi = dpi };
            if (png) Conversion.SavePng(target, src, i, pw, ro);
            else Conversion.SaveJpeg(target, src, i, pw, ro);
            c.Progress((i + 1.0) / n);
        }
        return [folder];
    }

    // -------------------------------------------------------------------------------------
    // PDF tools (all build a fresh document from imported pages, so the result has no password)
    // -------------------------------------------------------------------------------------
    public static List<string> MergePdfs(Ctx c, List<string> files)
    {
        if (files.Count < 2) throw new InvalidOperationException("Add at least two PDFs to merge.");
        string name = Regex.Replace(string.IsNullOrWhiteSpace(c.O.SpecB) ? "merged" : c.O.SpecB.Trim(), @"[\\/:*?""<>|]+", "_");
        if (name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) name = name[..^4];
        string final = c.Claim(Path.Combine(c.O.OutDir ?? Path.GetDirectoryName(Path.GetFullPath(files[0]))!, name + ".pdf"));
        using var outDoc = new PdfSharp.Pdf.PdfDocument();
        var opened = new List<PdfSharp.Pdf.PdfDocument>();
        try
        {
            for (int k = 0; k < files.Count; k++)
            {
                c.Ct.ThrowIfCancellationRequested();
                c.Log($"  adding {Path.GetFileName(files[k])}");
                var d = c.OpenPdf(files[k], out _);
                opened.Add(d);
                foreach (var p in d.Pages) outDoc.AddPage(p);
                c.Progress((k + 1.0) / files.Count);
            }
            outDoc.Info.Title = name;
            Util.Staged(final, tmp => outDoc.Save(tmp));
            c.Log($"  {outDoc.PageCount} pages in total (bookmarks are not carried over)");
        }
        finally { foreach (var d in opened) d.Dispose(); }
        return [final];
    }

    public static List<string> SplitPdf(Ctx c, string src)
    {
        string mode = c.O.ModeA, spec = c.O.SpecB.Trim();
        using var doc = c.OpenPdf(src, out _);
        int n = doc.PageCount;
        List<List<int>> groups;
        if (mode == "Every page") groups = Enumerable.Range(0, n).Select(i => new List<int> { i }).ToList();
        else if (mode == "Every N pages")
        {
            if (!int.TryParse(spec, out int size) || size < 1) throw new FormatException("N must be a whole number, 1 or more");
            groups = Enumerable.Range(0, (n + size - 1) / size)
                .Select(k => Enumerable.Range(k * size, Math.Min(size, n - k * size)).ToList()).ToList();
        }
        else groups = PageSpec.Groups(spec, n).Select(g => g.Distinct().OrderBy(x => x).ToList()).ToList();
        if (groups.Count == 0) throw new FormatException("nothing to split");

        string folder = c.OutFolder(src, "_split");
        Directory.CreateDirectory(folder);
        int w = n.ToString().Length;
        string stem = Path.GetFileNameWithoutExtension(src);
        for (int k = 0; k < groups.Count; k++)
        {
            c.Ct.ThrowIfCancellationRequested();
            var g = groups[k];
            string label = g.Count == 1 ? $"p{(g[0] + 1).ToString().PadLeft(w, '0')}"
                                        : $"p{(g[0] + 1).ToString().PadLeft(w, '0')}-{(g[^1] + 1).ToString().PadLeft(w, '0')}";
            string final = c.Claim(Path.Combine(folder, $"{stem}_{label}.pdf"));
            using var part = new PdfSharp.Pdf.PdfDocument();
            foreach (int i in g) part.AddPage(doc.Pages[i]);
            Util.Staged(final, tmp => part.Save(tmp));
            c.Progress((k + 1.0) / groups.Count);
        }
        c.Log($"  created {groups.Count} file(s) in {Path.GetFileName(folder)}");
        return [folder];
    }

    static List<string> SaveEdited(Ctx c, string src, string suffix, Func<PdfSharp.Pdf.PdfDocument, PdfSharp.Pdf.PdfDocument> edit)
    {
        string final = c.OutFile(src, suffix, ".pdf");
        using var doc = c.OpenPdf(src, out var pw);
        if (pw != null) c.Log("  note: the source is protected; the result is not");
        using var result = edit(doc);
        Util.Staged(final, tmp => result.Save(tmp));
        c.Progress(1);
        return [final];
    }

    public static List<string> RotatePdf(Ctx c, string src)
    {
        int angle = c.O.ModeA switch { "180°" => 180, "90° counter-clockwise" => 270, _ => 90 };
        string spec = c.O.SpecB.Trim();
        return SaveEdited(c, src, "_rotated", doc =>
        {
            var pages = spec.Length > 0 ? PageSpec.Pages(spec, doc.PageCount) : Enumerable.Range(0, doc.PageCount).ToList();
            var set = pages.ToHashSet();
            var res = new PdfSharp.Pdf.PdfDocument();
            res.Info.Title = doc.Info.Title; res.Info.Author = doc.Info.Author;
            for (int i = 0; i < doc.PageCount; i++)
            {
                var p = res.AddPage(doc.Pages[i]);
                if (set.Contains(i)) p.Rotate = (p.Rotate + angle) % 360;
            }
            c.Log($"  rotated {pages.Count} page(s)");
            return res;
        });
    }

    public static List<string> DeletePages(Ctx c, string src) =>
        SaveEdited(c, src, "_edited", doc =>
        {
            var gone = PageSpec.Pages(c.O.SpecB, doc.PageCount).ToHashSet();
            var keep = Enumerable.Range(0, doc.PageCount).Where(i => !gone.Contains(i)).ToList();
            if (keep.Count == 0) throw new InvalidOperationException("that would delete every page");
            var res = new PdfSharp.Pdf.PdfDocument();
            res.Info.Title = doc.Info.Title; res.Info.Author = doc.Info.Author;
            foreach (int i in keep) res.AddPage(doc.Pages[i]);
            c.Log($"  removed {gone.Count} page(s), {keep.Count} remain");
            return res;
        });

    public static List<string> ReorderPages(Ctx c, string src) =>
        SaveEdited(c, src, "_reordered", doc =>
        {
            int n = doc.PageCount;
            var order = PageSpec.Pages(c.O.SpecB, n, ordered: true);
            var listed = order.ToHashSet();
            if (order.Count > listed.Count) c.Log($"  note: {order.Count - listed.Count} page(s) are listed more than once and will be copied");
            order.AddRange(Enumerable.Range(0, n).Where(i => !listed.Contains(i)));   // unlisted pages follow
            var res = new PdfSharp.Pdf.PdfDocument();
            res.Info.Title = doc.Info.Title; res.Info.Author = doc.Info.Author;
            foreach (int i in order) res.AddPage(doc.Pages[i]);
            return res;
        });

    /// <summary>Lossless only for now: the pages are rewritten with fresh, compressed content streams.</summary>
    public static List<string> CompressPdf(Ctx c, string src)
    {
        string final = c.OutFile(src, "_compressed", ".pdf");
        long before = new FileInfo(src).Length;
        using var doc = c.OpenPdf(src, out _);
        using var res = Util.CloneDoc(doc);
        res.Options.CompressContentStreams = true;
        res.Options.NoCompression = false;
        using var ms = new MemoryStream();
        res.Save(ms, false);
        if (ms.Length >= before)
        {
            c.Log($"  already well compressed ({Util.HumanSize(before)}); no new file was made");
            return [];
        }
        Util.Staged(final, tmp => File.WriteAllBytes(tmp, ms.ToArray()));
        c.Log($"  {Util.HumanSize(before)} → {Util.HumanSize(ms.Length)} ({(ms.Length - before) * 100.0 / before:+0;-0}%)");
        return [final];
    }

    public static List<string> UnlockPdf(Ctx c, string src)
    {
        string final = c.OutFile(src, "_unlocked", ".pdf");
        using var doc = c.OpenPdf(src, out var pw);
        if (pw == null) { c.Log("  skipped: this PDF has no password"); return []; }
        using var res = Util.CloneDoc(doc);
        Util.Staged(final, tmp => res.Save(tmp));
        return [final];
    }

    // -------------------------------------------------------------------------------------
    // Routing and the batch loop
    // -------------------------------------------------------------------------------------
    static List<string> Auto(Ctx c, string src)
    {
        string ext = Path.GetExtension(src).ToLowerInvariant();
        if (Ext.Office.Contains(ext)) return OfficeToPdf(c, src);
        if (Ext.Image.Contains(ext)) return ImagesToPdf(c, [src]);
        if (Ext.Pdf.Contains(ext)) return c.O.ModeA.StartsWith("Searchable") ? PdfToSearchable(c, src) : PdfToWord(c, src);
        throw new InvalidOperationException("unsupported file type");
    }

    static readonly Dictionary<string, Func<Ctx, string, List<string>>> Single = new()
    {
        ["auto"] = Auto, ["office"] = OfficeToPdf, ["pdf2word"] = PdfToWord, ["searchable"] = PdfToSearchable,
        ["pdf2img"] = PdfToImages, ["split"] = SplitPdf, ["rotate"] = RotatePdf, ["delete"] = DeletePages,
        ["reorder"] = ReorderPages, ["compress"] = CompressPdf, ["unlock"] = UnlockPdf,
    };

    public static Summary RunBatch(Options o, Action<string> log, Action<double> progress, CancellationToken ct,
                                   Func<string, int, string?> askPassword)
    {
        bool grouped = o.Task == "merge" || (o.Task == "img2pdf" && o.Combine);
        var units = grouped ? new List<List<string>> { o.Files.ToList() } : o.Files.Select(f => new List<string> { f }).ToList();
        using var ctx = new Ctx(o, log, progress, ct, askPassword) { Total = units.Count };
        var okFiles = new List<string>(); var failedFiles = new List<string>(); var outputs = new List<string>();
        int ok = 0, failed = 0; bool cancelled = false;

        for (int idx = 0; idx < units.Count; idx++)
        {
            if (ct.IsCancellationRequested) { cancelled = true; break; }
            var unit = units[idx];
            ctx.Base = idx;
            log($"[{idx + 1}/{units.Count}] {(unit.Count == 1 ? Path.GetFileName(unit[0]) : unit.Count + " files")}");
            try
            {
                var outs = o.Task switch
                {
                    "merge" => MergePdfs(ctx, unit),
                    "img2pdf" => ImagesToPdf(ctx, unit),
                    _ => Single[o.Task](ctx, unit[0]),
                };
                foreach (var f in outs) log($"  ✓ saved: {f}");
                ok++; okFiles.AddRange(unit); outputs.AddRange(outs);
            }
            catch (OperationCanceledException) { log("  cancelled"); cancelled = true; break; }
            catch (PasswordSkipped e) { failed++; failedFiles.AddRange(unit); log($"  ✗ skipped: {e.Message}"); }
            catch (Exception e) { failed++; failedFiles.AddRange(unit); log($"  ✗ failed: {e.Message}"); }
            progress((idx + 1.0) / units.Count);
        }
        var handled = okFiles.Concat(failedFiles).ToHashSet();
        var remaining = cancelled ? o.Files.Where(f => !handled.Contains(f)).ToList() : new List<string>();
        return new Summary(ok, failed, okFiles, failedFiles, remaining, outputs, cancelled);
    }
}
