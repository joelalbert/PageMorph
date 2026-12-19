using System.IO;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using PDFtoImage;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using A = DocumentFormat.OpenXml.Drawing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using WP = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PageMorph;

public static class Tasks
{
    const int ScanTextMax = 150;
    static readonly Regex Control = new(@"[\x00-\x08\x0b\x0c\x0e-\x1f]");
    static readonly HashSet<string> PageGraphicsOperators =
        ["S", "s", "f", "F", "f*", "B", "B*", "b", "b*", "n", "m", "l", "c", "v", "y", "h",
         "re", "W", "W*", "sh", "Do"];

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

    sealed record PositionedGlyph(string Text, double X, double Right, double Top, double Height,
                                  double FontSize, string FontName, bool Bold, bool Italic, string Color);
    sealed record PositionedImage(byte[] Png, double X, double Top, double Width, double Height);
    sealed class PositionedLine(double top, double height, List<PositionedGlyph> glyphs)
    {
        public double Top { get; set; } = top;
        public double Height { get; set; } = height;
        public List<PositionedGlyph> Glyphs { get; } = glyphs;
        public List<PositionedImage> Images { get; } = [];
    }
    sealed class PositionedPage(double width, double height)
    {
        public double Width { get; } = width;
        public double Height { get; } = height;
        public List<PositionedLine> Lines { get; } = [];
        public List<PositionedImage> Images { get; } = [];
        public int SkippedImages { get; set; }
        public PositionedImage? FullPageFallback { get; set; }
    }
    sealed record PositionedTable(double Top, double Left, double Height,
                                  List<List<List<PositionedGlyph>>> Rows,
                                  List<double> ColumnStarts, List<double> ColumnRights);
    sealed record PositionedItem(double Top, double Left, PositionedLine? Line, PositionedImage? Image,
                                 PositionedTable? Table = null);
    sealed record PositionedFragment(double X, PositionedGlyph? Glyph, PositionedImage? Image);
    sealed record TableRowCandidate(int LineIndex, PositionedLine Line, List<List<PositionedGlyph>> Cells);

    static string PdfFontName(string name, out bool bold, out bool italic)
    {
        name = Regex.Replace(name ?? "", @"^[A-Z]{6}\+", "");
        bold = Regex.IsMatch(name, "bold|black|demi|heavy", RegexOptions.IgnoreCase);
        italic = Regex.IsMatch(name, "italic|oblique", RegexOptions.IgnoreCase);
        if (name.Contains("TimesNewRoman", StringComparison.OrdinalIgnoreCase)) return "Times New Roman";
        if (name.Contains("Arial", StringComparison.OrdinalIgnoreCase) ||
            name.Contains("Helvetica", StringComparison.OrdinalIgnoreCase)) return "Arial";
        if (name.Contains("Courier", StringComparison.OrdinalIgnoreCase)) return "Courier New";
        name = Regex.Replace(name, @"(MT|PS|Identity-H)$", "", RegexOptions.IgnoreCase);
        return string.IsNullOrWhiteSpace(name) ? "Arial" : name;
    }

    static string PdfColor(Letter letter)
    {
        try
        {
            var rgb = letter.Color.ToRGBValues();
            return string.Concat(
                ((int)Math.Round(Math.Clamp(rgb.Item1, 0, 1) * 255)).ToString("X2"),
                ((int)Math.Round(Math.Clamp(rgb.Item2, 0, 1) * 255)).ToString("X2"),
                ((int)Math.Round(Math.Clamp(rgb.Item3, 0, 1) * 255)).ToString("X2"));
        }
        catch (NotSupportedException) { return "000000"; }
    }

    static PositionedPage ReadPositionedPage(UglyToad.PdfPig.Content.Page page)
    {
        int rotation = page.Rotation.Value % 360;
        bool quarterTurn = rotation is 90 or 270;
        var crop = page.CropBox.Bounds;
        double cropWidth = crop.Width, cropHeight = crop.Height;
        var result = new PositionedPage(quarterTurn ? cropHeight : cropWidth,
            quarterTurn ? cropWidth : cropHeight);
        if (rotation != 0) return result;
        var lines = new List<(double Baseline, double Size, List<PositionedGlyph> Glyphs)>();
        var letters = page.Letters
            .Where(l => !string.IsNullOrEmpty(l.Value) && l.Value.Any(ch => !char.IsControl(ch)))
            .Select(l =>
            {
                string font = PdfFontName(l.FontName ?? "", out bool bold, out bool italic);
                double size = Math.Clamp((double)l.PointSize, 4, 96);
                double x = Math.Min(l.StartBaseLine.X, l.EndBaseLine.X);
                double right = Math.Max(l.StartBaseLine.X, l.EndBaseLine.X);
                double top = crop.Top - l.GlyphRectangle.Top;
                double height = Math.Max(0.5, l.GlyphRectangle.Height);
                return (Letter: l, X: x, Right: right, Top: top, Height: height,
                        Baseline: l.StartBaseLine.Y, Size: size, Font: font, Bold: bold,
                        Italic: italic, Color: PdfColor(l));
            })
            .OrderByDescending(x => x.Baseline)
            .ThenBy(x => x.X);

        foreach (var item in letters)
        {
            var line = lines.LastOrDefault();
            double tolerance = Math.Max(1.0, Math.Min(item.Size, line.Size == 0 ? item.Size : line.Size) * 0.35);
            if (line.Glyphs == null || Math.Abs(line.Baseline - item.Baseline) > tolerance)
            {
                line = (item.Baseline, item.Size, []);
                lines.Add(line);
            }
            line.Glyphs.Add(new PositionedGlyph(Control.Replace(item.Letter.Value, ""), item.X, item.Right,
                item.Top, item.Height, item.Size, item.Font, item.Bold, item.Italic, item.Color));
        }

        foreach (var line in lines.Where(x => x.Glyphs.Count > 0))
        {
            var glyphs = line.Glyphs.OrderBy(x => x.X).ToList();
            result.Lines.Add(new PositionedLine(glyphs.Min(x => x.Top),
                Math.Max(line.Size, glyphs.Max(x => x.Height)), glyphs));
        }

        try
        {
            foreach (var image in page.GetImages())
            {
                if (!image.TryGetPng(out var png) || png.Length == 0)
                {
                    result.SkippedImages++;
                    continue;
                }
                result.Images.Add(new PositionedImage(png, image.Bounds.Left - crop.Left,
                    crop.Top - image.Bounds.Top, image.Bounds.Width, image.Bounds.Height));
            }
        }
        catch (Exception) { result.SkippedImages++; }
        return result;
    }

    static PositionedImage RenderFullPageFallback(string src, string? password, int pageIndex, PositionedPage page)
    {
        string image = Path.Combine(Path.GetTempPath(), $"pm_{Guid.NewGuid():N}.png");
        try
        {
            Conversion.SavePng(image, src, pageIndex, password, new RenderOptions { Dpi = 300 });
            return new PositionedImage(File.ReadAllBytes(image), 0, 0, page.Width, page.Height);
        }
        finally { try { File.Delete(image); } catch { } }
    }

    static PositionedPage ReadOcrPage(byte[] tsv, double width, double height)
    {
        var result = new PositionedPage(width, height);
        var rows = new Dictionary<(int Block, int Paragraph, int Line), List<PositionedGlyph>>();
        using var reader = new StringReader(System.Text.Encoding.UTF8.GetString(tsv));
        _ = reader.ReadLine();
        while (reader.ReadLine() is { } row)
        {
            string[] fields = row.Split('\t', 12);
            if (fields.Length < 12 || fields[0] != "5" ||
                !double.TryParse(fields[6], System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double left) ||
                !double.TryParse(fields[7], System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double top) ||
                !double.TryParse(fields[8], System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double w) ||
                !double.TryParse(fields[9], System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double h) ||
                !int.TryParse(fields[2], out int block) ||
                !int.TryParse(fields[3], out int paragraph) ||
                !int.TryParse(fields[4], out int line) ||
                string.IsNullOrWhiteSpace(fields[11])) continue;

            const double pointsPerPixel = 72.0 / 300.0;
            double x = left * pointsPerPixel, y = top * pointsPerPixel;
            double fontSize = Math.Clamp(h * pointsPerPixel * 0.9, 4, 96);
            var key = (block, paragraph, line);
            if (!rows.TryGetValue(key, out var glyphs)) rows[key] = glyphs = [];
            glyphs.Add(new PositionedGlyph(Control.Replace(fields[11], ""), x,
                (left + w) * pointsPerPixel, y, h * pointsPerPixel, fontSize,
                "Arial", false, false, "000000"));
        }

        var extracted = rows.Values.Where(x => x.Count > 0)
            .Select(glyphs =>
            {
                var ordered = glyphs.OrderBy(x => x.X).ToList();
                return new PositionedLine(ordered.Min(x => x.Top),
                    Math.Max(4, ordered.Max(x => x.FontSize)), ordered);
            })
            .OrderBy(line => line.Top).ToList();
        foreach (var line in extracted)
        {
            var previous = result.Lines.LastOrDefault();
            double tolerance = previous == null ? 0 : Math.Max(2, Math.Min(previous.Height, line.Height) * 0.35);
            if (previous != null && Math.Abs(previous.Top - line.Top) <= tolerance)
            {
                var glyphs = previous.Glyphs.Concat(line.Glyphs).OrderBy(x => x.X).ToList();
                result.Lines[^1] = new PositionedLine(Math.Min(previous.Top, line.Top),
                    Math.Max(previous.Height, line.Height), glyphs);
            }
            else result.Lines.Add(line);
        }
        return result;
    }

    static W.Run TextRun(PositionedGlyph glyph)
    {
        var properties = new W.RunProperties(
            new W.RunFonts { Ascii = glyph.FontName, HighAnsi = glyph.FontName, EastAsia = glyph.FontName });
        if (glyph.Bold) properties.Append(new W.Bold());
        if (glyph.Italic) properties.Append(new W.Italic());
        properties.Append(new W.Color { Val = glyph.Color },
            new W.FontSize { Val = Math.Clamp((int)Math.Round(glyph.FontSize * 2), 8, 192).ToString() });
        return new W.Run(properties, new W.Text(glyph.Text)
        { Space = SpaceProcessingModeValues.Preserve });
    }

    static bool SameStyle(PositionedGlyph a, PositionedGlyph b) =>
        a.FontName == b.FontName && a.Bold == b.Bold && a.Italic == b.Italic &&
        a.Color == b.Color && Math.Abs(a.FontSize - b.FontSize) < 0.01;

    static List<List<PositionedGlyph>> SplitTableCells(PositionedLine line)
    {
        var glyphs = line.Glyphs.Where(glyph => glyph.Text.Length > 0).OrderBy(glyph => glyph.X).ToList();
        if (glyphs.Count < 2) return [];
        double typicalSize = glyphs.Select(glyph => glyph.FontSize).Order().ElementAt(glyphs.Count / 2);
        double gapThreshold = Math.Max(14, typicalSize * 1.15);
        var cells = new List<List<PositionedGlyph>> { new() };
        double right = glyphs[0].Right;
        cells[0].Add(glyphs[0]);
        for (int i = 1; i < glyphs.Count; i++)
        {
            if (glyphs[i].X - right > gapThreshold) cells.Add([]);
            cells[^1].Add(glyphs[i]);
            right = glyphs[i].Right;
        }
        return cells.Count >= 2 ? cells : [];
    }

    static List<PositionedTable> FindTables(List<PositionedLine> lines, out HashSet<int> tableLineIndexes)
    {
        var consumedLineIndexes = new HashSet<int>();
        tableLineIndexes = consumedLineIndexes;
        var candidates = lines.Select((line, index) =>
                new TableRowCandidate(index, line, SplitTableCells(line)))
                .Where(candidate => candidate.Cells.Count >= 2 && candidate.Line.Images.Count == 0)
            .ToList();
        var tables = new List<PositionedTable>();
        var group = new List<TableRowCandidate>();

        void CompleteGroup()
        {
            if (group.Count < 2) { group.Clear(); return; }
            int columns = group[0].Cells.Count;
            var starts = Enumerable.Range(0, columns)
                .Select(column => group.Min(row => row.Cells[column][0].X)).ToList();
            var rights = Enumerable.Range(0, columns)
                .Select(column => group.Max(row => row.Cells[column][^1].Right)).ToList();
            double top = group.Min(row => row.Line.Top);
            double bottom = group.Max(row => row.Line.Top + row.Line.Height);
            tables.Add(new PositionedTable(top, starts[0], bottom - top,
                group.Select(row => row.Cells).ToList(), starts, rights));
            foreach (var row in group) consumedLineIndexes.Add(row.LineIndex);
            group.Clear();
        }

        foreach (var candidate in candidates)
        {
            if (group.Count == 0) { group.Add(candidate); continue; }
            var previous = group[^1];
            bool adjacent = candidate.LineIndex == previous.LineIndex + 1;
            bool sameColumns = candidate.Cells.Count == previous.Cells.Count;
            double verticalGap = candidate.Line.Top - (previous.Line.Top + previous.Line.Height);
            double rowGapLimit = Math.Max(28, Math.Max(candidate.Line.Height, previous.Line.Height) * 2.5);
            double tolerance = Math.Max(10, Math.Min(candidate.Line.Height, previous.Line.Height) * 0.75);
            bool aligned = sameColumns && Enumerable.Range(0, candidate.Cells.Count).All(column =>
                Math.Abs(candidate.Cells[column][0].X - previous.Cells[column][0].X) <= tolerance);
            if (adjacent && verticalGap >= 0 && verticalGap <= rowGapLimit && aligned)
                group.Add(candidate);
            else
            {
                CompleteGroup();
                group.Add(candidate);
            }
        }
        CompleteGroup();
        return tables;
    }

    static void AppendCellText(W.Paragraph paragraph, List<PositionedGlyph> glyphs, double scale)
    {
        glyphs = glyphs.Where(glyph => glyph.Text.Length > 0).ToList();
        if (glyphs.Count == 0) return;
        PositionedGlyph? style = null;
        var text = new System.Text.StringBuilder();
        double previousRight = glyphs.Count == 0 ? 0 : glyphs[0].X * scale;
        void Flush()
        {
            if (style == null || text.Length == 0) return;
            paragraph.Append(TextRun(style with { Text = text.ToString(), FontSize = style.FontSize * scale }));
            style = null;
            text.Clear();
        }

        foreach (var glyph in glyphs.OrderBy(glyph => glyph.X))
        {
            double gap = glyph.X * scale - previousRight;
            if (style != null && !SameStyle(style, glyph)) Flush();
            if (gap > Math.Max(1, glyph.FontSize * scale * 0.2) &&
                previousRight > glyphs[0].X * scale && !char.IsWhiteSpace(glyph.Text[0]))
                text.Append(' ');
            if (style == null) style = glyph;
            text.Append(glyph.Text);
            previousRight = Math.Max(previousRight, glyph.Right * scale);
        }
        Flush();
    }

    static W.Table WriteTable(PositionedTable layout, double pageWidth, double scale)
    {
        var table = new W.Table();
        double left = layout.Left * scale;
        var columnWidths = new List<int>();
        for (int i = 0; i < layout.ColumnStarts.Count; i++)
        {
            double right = i + 1 < layout.ColumnStarts.Count
                ? layout.ColumnStarts[i + 1] : Math.Min(pageWidth, Math.Max(layout.ColumnRights[i] + 8, layout.ColumnStarts[i] + 48));
            columnWidths.Add(Math.Max(1, (int)Math.Round((right - layout.ColumnStarts[i]) * scale * 20)));
        }
        table.AppendChild(new W.TableProperties(
            new W.TableWidth { Width = columnWidths.Sum().ToString(), Type = W.TableWidthUnitValues.Dxa },
            new W.TableIndentation { Width = Math.Max(0, (int)Math.Round(left * 20)), Type = W.TableWidthUnitValues.Dxa },
            new W.TableLayout { Type = W.TableLayoutValues.Fixed },
            new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = 4, Color = "D0D0D0" },
                new W.LeftBorder { Val = W.BorderValues.Single, Size = 4, Color = "D0D0D0" },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = 4, Color = "D0D0D0" },
                new W.RightBorder { Val = W.BorderValues.Single, Size = 4, Color = "D0D0D0" },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 4, Color = "D0D0D0" },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 4, Color = "D0D0D0" })));
        table.AppendChild(new W.TableGrid(columnWidths.Select(width => new W.GridColumn { Width = width.ToString() })));

        foreach (var sourceRow in layout.Rows)
        {
            var row = new W.TableRow();
            for (int column = 0; column < columnWidths.Count; column++)
            {
                var cell = new W.TableCell();
                var paragraph = new W.Paragraph(new W.ParagraphProperties(
                    new W.SpacingBetweenLines { Before = "0", After = "0" }));
                if (column < sourceRow.Count) AppendCellText(paragraph, sourceRow[column], scale);
                cell.Append(paragraph, new W.TableCellProperties(
                    new W.TableCellWidth { Width = columnWidths[column].ToString(), Type = W.TableWidthUnitValues.Dxa },
                    new W.TableCellVerticalAlignment { Val = W.TableVerticalAlignmentValues.Center },
                    new W.TableCellMargin(
                        new W.TopMargin { Width = "40", Type = W.TableWidthUnitValues.Dxa },
                        new W.StartMargin { Width = "60", Type = W.TableWidthUnitValues.Dxa },
                        new W.BottomMargin { Width = "40", Type = W.TableWidthUnitValues.Dxa },
                        new W.EndMargin { Width = "60", Type = W.TableWidthUnitValues.Dxa })));
                row.Append(cell);
            }
            table.Append(row);
        }
        return table;
    }

    static W.Run ImageRun(MainDocumentPart main, PositionedImage image, uint id)
    {
        var part = main.AddImagePart(ImagePartType.Png);
        using (var stream = new MemoryStream(image.Png)) part.FeedData(stream);
        string relationship = main.GetIdOfPart(part);
        long cx = Math.Max(1, (long)(image.Width * 12700));
        long cy = Math.Max(1, (long)(image.Height * 12700));
        return new W.Run(new W.Drawing(new WP.Inline(
            new WP.Extent { Cx = cx, Cy = cy },
            new WP.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
            new WP.DocProperties { Id = id, Name = $"PDF image {id}" },
            new WP.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(new A.GraphicData(new PIC.Picture(
                new PIC.NonVisualPictureProperties(
                    new PIC.NonVisualDrawingProperties { Id = id, Name = $"PDF image {id}" },
                    new PIC.NonVisualPictureDrawingProperties()),
                new PIC.BlipFill(new A.Blip { Embed = relationship }, new A.Stretch(new A.FillRectangle())),
                new PIC.ShapeProperties(
                    new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = cx, Cy = cy }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U }));
    }

    static void WritePositionedDocx(string path, List<PositionedPage> pages)
    {
        using var d = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
        var main = d.AddMainDocumentPart();
        main.Document = new W.Document(new W.Body());
        var body = main.Document.Body!;
        uint imageId = 1;

        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
        {
            var page = pages[pageIndex];
            double scale = Math.Min(1, 1584 / Math.Max(page.Width, page.Height));
            if (page.FullPageFallback is { } fullPage)
            {
                var paragraph = new W.Paragraph(
                    new W.ParagraphProperties(
                        new W.SpacingBetweenLines
                        {
                            Before = "0", After = "0", Line = "1",
                            LineRule = W.LineSpacingRuleValues.Exact
                        },
                        new W.Indentation { Left = "0" }),
                    ImageRun(main, fullPage with
                    {
                        Width = fullPage.Width * scale,
                        Height = fullPage.Height * scale
                    }, imageId++));
                body.Append(paragraph);
                var fallbackSection = new W.SectionProperties();
                if (pageIndex + 1 < pages.Count)
                    fallbackSection.Append(new W.SectionType { Val = W.SectionMarkValues.NextPage });
                fallbackSection.Append(
                    new W.PageSize
                    {
                        Width = (uint)Math.Clamp(Math.Round(page.Width * scale * 20), 1, 31680),
                        Height = (uint)Math.Clamp(Math.Round(page.Height * scale * 20), 1, 31680),
                        Orient = page.Width > page.Height ? W.PageOrientationValues.Landscape : W.PageOrientationValues.Portrait
                    },
                    new W.PageMargin { Top = 0, Right = 0, Bottom = 0, Left = 0, Header = 0, Footer = 0, Gutter = 0 });
                paragraph.ParagraphProperties!.Append(fallbackSection);
                continue;
            }
            var tables = FindTables(page.Lines, out var tableLineIndexes);
            var separateImages = new List<PositionedImage>();
            foreach (var image in page.Images)
            {
                var line = page.Lines
                    .Where(line => Math.Abs(image.Top - line.Top) <= Math.Max(3, line.Height * 0.5) &&
                                   image.Height <= Math.Max(24, line.Height * 2))
                    .OrderBy(line => Math.Abs(image.Top - line.Top))
                    .FirstOrDefault();
                if (line == null) separateImages.Add(image);
                else
                {
                    line.Images.Add(image);
                    line.Top = Math.Min(line.Top, image.Top);
                    line.Height = Math.Max(line.Height, image.Height);
                }
            }
            var items = page.Lines.Select((line, index) => (line, index))
                .Where(pair => !tableLineIndexes.Contains(pair.index))
                .Select(pair => new PositionedItem(pair.line.Top, Math.Min(pair.line.Glyphs[0].X,
                    pair.line.Images.Count == 0 ? double.MaxValue : pair.line.Images.Min(image => image.X)), pair.line, null))
                .Concat(separateImages.Select(image =>
                    new PositionedItem(image.Top, image.X, null, image)))
                .Concat(tables.Select(table =>
                    new PositionedItem(table.Top, table.Left, null, null, table)))
                .OrderBy(item => item.Top).ThenBy(item => item.Left).ToList();
            double previousBottom = 0;
            W.Paragraph? last = null;

            foreach (var item in items)
            {
                var paragraph = new W.Paragraph();
                double left = Math.Clamp(item.Left * scale, 0, Math.Max(0, page.Width * scale - 1));
                double fontSize = item.Line?.Glyphs.Average(g => g.FontSize) * scale ?? 10;
                double height = (item.Line?.Height ?? item.Image!.Height) * scale;
                double before = Math.Max(0, item.Top * scale - previousBottom);
                paragraph.ParagraphProperties = new W.ParagraphProperties(
                    new W.SpacingBetweenLines
                    {
                        Before = ((int)Math.Round(before * 20)).ToString(),
                        After = "0",
                        Line = Math.Max(20, (int)Math.Round(height * 20)).ToString(),
                        LineRule = W.LineSpacingRuleValues.Exact
                    },
                    new W.Indentation { Left = ((int)Math.Round(left * 20)).ToString() });

                if (item.Table is { } table)
                {
                    paragraph.ParagraphProperties.GetFirstChild<W.SpacingBetweenLines>()!.Line = "1";
                    paragraph.ParagraphProperties.GetFirstChild<W.SpacingBetweenLines>()!.LineRule = W.LineSpacingRuleValues.Exact;
                    paragraph.Append(new W.Run(new W.RunProperties(new W.FontSize { Val = "2" }), new W.Text(" ")));
                    body.Append(paragraph);
                    body.Append(WriteTable(table, page.Width, scale));
                    previousBottom = table.Top * scale + table.Height * scale;
                    last = null;
                    continue;
                }
                else if (item.Line is { } line)
                {
                    var fragments = line.Glyphs
                        .Select(glyph => new PositionedFragment(glyph.X, glyph, null))
                        .Concat(line.Images.Select(image => new PositionedFragment(image.X, null, image)))
                        .OrderBy(fragment => fragment.X).ToList();
                    var tabs = new W.Tabs();
                    double previousRight = left;
                    foreach (var fragment in fragments)
                    {
                        double gap = fragment.X * scale - previousRight;
                        if (gap > Math.Max(24, fontSize * 3))
                        {
                            tabs.Append(new W.TabStop
                            {
                                Val = W.TabStopValues.Left,
                                Position = Math.Max(1, (int)Math.Round(fragment.X * scale * 20))
                            });
                        }
                        double right = fragment.Glyph?.Right ?? (fragment.Image!.X + fragment.Image.Width);
                        previousRight = Math.Max(previousRight, right * scale);
                    }
                    if (tabs.ChildElements.Count > 0)
                        paragraph.ParagraphProperties.InsertBefore(tabs,
                            paragraph.ParagraphProperties.GetFirstChild<W.SpacingBetweenLines>());

                    previousRight = left;
                    PositionedGlyph? runStyle = null;
                    var runText = new System.Text.StringBuilder();
                    void FlushRun()
                    {
                        if (runStyle == null || runText.Length == 0) return;
                        paragraph.Append(TextRun(runStyle with { Text = runText.ToString() }));
                        runStyle = null;
                        runText.Clear();
                    }
                    foreach (var fragment in fragments)
                    {
                        double gap = fragment.X * scale - previousRight;
                        bool tab = gap > Math.Max(24, fontSize * 3);
                        var glyph = fragment.Glyph;
                        bool space = !tab && glyph != null &&
                                     gap > Math.Max(1, Math.Min(glyph.FontSize * scale, fontSize) * 0.18) &&
                                     previousRight > left && glyph.Text.Length > 0 && !char.IsWhiteSpace(glyph.Text[0]);
                        if ((runStyle != null && glyph != null && !SameStyle(runStyle, glyph)) || tab || fragment.Image != null)
                            FlushRun();
                        if (tab)
                            paragraph.Append(new W.Run(new W.TabChar()));
                        else if (space) runText.Append(' ');
                        if (glyph != null)
                        {
                            if (runStyle == null) runStyle = glyph;
                            runText.Append(glyph.Text);
                            previousRight = Math.Max(previousRight, glyph.Right * scale);
                        }
                        else
                        {
                            var image = fragment.Image!;
                            paragraph.Append(ImageRun(main, image with
                            {
                                X = image.X * scale,
                                Top = image.Top * scale,
                                Width = image.Width * scale,
                                Height = image.Height * scale
                            }, imageId++));
                            previousRight = Math.Max(previousRight, (image.X + image.Width) * scale);
                        }
                    }
                    FlushRun();
                }
                else
                {
                    var image = item.Image!;
                    paragraph.Append(ImageRun(main, image with
                    {
                        X = image.X * scale,
                        Top = image.Top * scale,
                        Width = image.Width * scale,
                        Height = image.Height * scale
                    }, imageId++));
                    previousBottom = Math.Max(previousBottom, item.Top * scale + image.Height * scale);
                }

                body.Append(paragraph);
                last = paragraph;
                if (item.Line != null) previousBottom = Math.Max(previousBottom, item.Top * scale + height);
            }

            if (body.LastChild is not W.Paragraph)
            {
                last = new W.Paragraph();
                body.Append(last);
            }
            else last = (W.Paragraph)body.LastChild!;
            bool morePages = pageIndex + 1 < pages.Count;
            last.ParagraphProperties ??= new W.ParagraphProperties();
            var section = new W.SectionProperties();
            if (morePages) section.Append(new W.SectionType { Val = W.SectionMarkValues.NextPage });
            section.Append(
                new W.PageSize
                {
                    Width = (uint)Math.Clamp(Math.Round(page.Width * scale * 20), 1, 31680),
                    Height = (uint)Math.Clamp(Math.Round(page.Height * scale * 20), 1, 31680),
                    Orient = page.Width > page.Height ? W.PageOrientationValues.Landscape : W.PageOrientationValues.Portrait
                },
                new W.PageMargin { Top = 0, Right = 0, Bottom = 0, Left = 0, Header = 0, Footer = 0, Gutter = 0 });
            last.ParagraphProperties.Append(section);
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

        var layouts = new PositionedPage[n];
        var rotated = new bool[n];
        int fallbackPages = 0, undecodablePages = 0;

        c.Log($"  extracting positioned text and graphics from {n} page(s)");
        using (var pig = UglyToad.PdfPig.PdfDocument.Open(src,
            new ParsingOptions { UseLenientParsing = true, Passwords = pw == null ? new() : new() { pw } }))
        {
            for (int i = 0; i < n; i++)
            {
                c.Ct.ThrowIfCancellationRequested();
                try
                {
                    var page = pig.GetPage(i + 1);
                    rotated[i] = page.Rotation.Value % 360 != 0;
                    bool hasUnmodeledGraphics = page.Operations.Any(operation =>
                        PageGraphicsOperators.Contains(operation.Operator));
                    layouts[i] = ReadPositionedPage(page);
                    bool needsFallback = hasUnmodeledGraphics || layouts[i].SkippedImages > 0 ||
                                         kinds[i] == "scan" || rotated[i];
                    if (needsFallback)
                    {
                        layouts[i].FullPageFallback = RenderFullPageFallback(src, pw, i, layouts[i]);
                        fallbackPages++;
                        if (layouts[i].SkippedImages > 0) undecodablePages++;
                    }
                }
                catch (FormatException e) when (e.Message.Contains("Base-64", StringComparison.OrdinalIgnoreCase))
                {
                    var sourcePage = doc.Pages[i];
                    double width = sourcePage.Width.Point, height = sourcePage.Height.Point;
                    if (sourcePage.Rotate is 90 or 270) (width, height) = (height, width);
                    layouts[i] = new PositionedPage(width, height)
                    {
                        FullPageFallback = RenderFullPageFallback(src, pw, i, new PositionedPage(width, height))
                    };
                    fallbackPages++;
                    undecodablePages++;
                    c.Log($"  page {i + 1}: PDF text/graphics extraction encountered invalid Base-64 data; preserving the page with a full-page render");
                }
                c.Progress(0.15 * (i + 1) / n);
            }
        }
        var need = Enumerable.Range(0, n).Where(i =>
            layouts[i].FullPageFallback == null &&
            (o.OcrMode == "Force OCR" && kinds[i] != "blank" ||
             o.OcrMode == "Auto" && kinds[i] == "scan")).ToList();
        if (need.Count > 0)
        {
            c.Log($"  recognizing positioned text with OCR ({o.Lang}) on {need.Count} page(s) with {c.Workers} thread(s)");
            Ocr.Run(c, src, pw, need, false, (i, data) =>
                    layouts[i] = ReadOcrPage(data, layouts[i].Width, layouts[i].Height),
                (k, t) => c.Progress(0.15 + 0.75 * k / t), tsv: true);
        }

        if (fallbackPages > 0)
            c.Log($"  {fallbackPages} page(s) use a 300 DPI full-page visual fallback to retain all graphics; their content is not individually editable");
        if (undecodablePages > 0)
            c.Log($"  full-page rendering retained all visual content on {undecodablePages} page(s) containing data PdfPig could not decode");
        int tables = layouts.Sum(page => FindTables(page.Lines, out _).Count);
        c.Log(tables > 0
            ? $"  reconstructed {tables} aligned table(s) as editable Word tables"
            : "  no reliably aligned tables detected; remaining text stays in positioned paragraphs");

        Util.Staged(final, tmp => WritePositionedDocx(tmp, layouts.ToList()));
        c.Progress(1);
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
