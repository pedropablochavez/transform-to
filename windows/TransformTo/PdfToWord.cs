using System.Text.RegularExpressions;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;
using UglyToad.PdfPig.Graphics.Colors;
using UglyToad.PdfPig.Tokens;

namespace TransformTo;

/// <summary>
/// Turns a PDF into an editable Word document without Office. The text is read with PdfPig and rebuilt as real
/// paragraphs (not one text box per line): fonts, sizes, bold/italic, colors, alignment, indents, bullets, tables
/// with their shading and borders, shaded boxes, images and links. Charts drawn as vector graphics become pictures.
/// Scanned pages are read with Windows' built-in text recognition.
/// </summary>
static class PdfToWord
{
    public static void Convert(string input, string output)
    {
        // Windows' PDF and OCR APIs are awaited synchronously below: keep that off the caller's STA thread.
        Task.Run(() => ConvertCore(input, output)).GetAwaiter().GetResult();
    }

    static void ConvertCore(string input, string output)
    {
        PdfDocument doc;
        try
        {
            doc = PdfDocument.Open(input, new ParsingOptions { UseLenientParsing = true, SkipMissingFonts = true, ClipPaths = true });
        }
        catch (UglyToad.PdfPig.Exceptions.PdfDocumentEncryptedException)
        {
            throw new InvalidOperationException("The PDF is password-protected.");
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            throw new InvalidOperationException("The file couldn't be read. It may be damaged or not really a PDF.", ex);
        }

        using (doc)
        using (var raster = PdfRaster.TryOpen(input))
        {
            var pages = new List<PageContent>();
            for (var i = 1; i <= doc.NumberOfPages; i++)
            {
                Page page;
                try
                {
                    page = doc.GetPage(i);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    pages.Add(PageReader.Unreadable(i - 1, raster));
                    continue;
                }
                pages.Add(PageReader.Read(page, i - 1, raster));
            }

            var builder = new LayoutBuilder(pages);
            var layouts = builder.Build();
            var writer = new PdfDocxWriter
            {
                MarginLeft = builder.MarginLeft, MarginRight = builder.MarginRight,
                MarginTop = builder.MarginTop, MarginBottom = builder.MarginBottom,
                DefaultFont = builder.BodyFont, DefaultSize = builder.BodySize,
            };
            var temp = output + ".tmp";
            try
            {
                writer.Write(temp, layouts);
                File.Move(temp, output, overwrite: true);
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }
    }
}

// ---------------------------------------------------------------------------------------------------------------
// What a page contains, in points with (0, 0) at the bottom-left corner of its visible area.
// ---------------------------------------------------------------------------------------------------------------

readonly record struct FontFace(string Family, bool Bold, bool Italic);

sealed class Glyph
{
    public required string Text;
    public double X0, X1, Baseline, Size;
    public double ExactSize; // Size is rounded to Word's half points; this is the size in the PDF
    public FontFace Face;
    public string Color = "000000";
    public bool Superscript, Subscript;
}

sealed class TWord
{
    public readonly List<Glyph> Glyphs = [];
    public double X0, X1, Baseline, Size;
    public string Text => string.Concat(Glyphs.Select(g => g.Text));
    public double CoreBottom => Baseline - 0.2 * Size;
    public double CoreTop => Baseline + 0.7 * Size;
}

sealed class TLine
{
    public readonly List<TWord> Words = [];
    public readonly List<List<TWord>> Segments = [];
    public double Baseline, Size;
    public double Left => Words[0].X0;
    public double Right => Words.Max(w => w.X1);
    public double CoreBottom => Baseline - 0.15 * Size;
    public double CoreTop => Baseline + 0.65 * Size;
    public Box Box => new(Left, Baseline - 0.22 * Size, Right, Baseline + 0.78 * Size);
    public bool AllBold => Words.All(w => w.Glyphs.All(g => g.Face.Bold));

    /// <summary>A line made of some of another line's words (a table cell, a column).</summary>
    public TLine Part(IEnumerable<TWord> words)
    {
        var part = new TLine { Baseline = Baseline, Size = Size };
        part.Words.AddRange(words.OrderBy(w => w.X0));
        part.Segments.Add([.. part.Words]);
        return part;
    }
}

sealed record Fill(Box Box, string Color);
sealed record Rule(Box Box, string Color, double Thickness, bool Horizontal);
sealed record PlacedImage(Box Box, byte[] Data, bool Jpeg);

sealed class PageContent
{
    public int Index;
    public double Width, Height;
    public readonly List<TLine> Lines = [];
    public readonly List<Fill> Fills = [];
    public readonly List<Rule> Rules = [];
    public readonly List<PlacedImage> Images = [];
    public readonly List<(Box Box, string Uri)> Links = [];
    /// <summary>The text is an invisible layer (a scanned page that was run through OCR): its images are the scan.</summary>
    public bool InvisibleText;
}

static class PageReader
{
    public static PageContent Unreadable(int index, PdfRaster? raster)
    {
        var content = new PageContent { Index = index, Width = 612, Height = 792 };
        if (raster != null)
        {
            (content.Width, content.Height) = raster.PageSize(index);
            ReadScanned(content, raster);
        }
        return content;
    }

    public static PageContent Read(Page page, int index, PdfRaster? raster)
    {
        var crop = ToBox(page.CropBox.Bounds);
        var content = new PageContent { Index = index, Width = crop.Width, Height = crop.Height };
        Box Local(Box b) => new(b.Left - crop.Left, b.Bottom - crop.Bottom, b.Right - crop.Left, b.Top - crop.Bottom);
        var pageBox = new Box(0, 0, crop.Width, crop.Height);

        // Letters we can lay out: horizontal, on the page, not blank. Letters drawn twice at the same spot are a
        // common way to fake bold.
        var letters = new List<Letter>();
        var fakeBold = new HashSet<Letter>();
        foreach (var l in page.Letters
                     .Where(l => !string.IsNullOrWhiteSpace(l.Value) && l.TextOrientation == TextOrientation.Horizontal
                                 && l.PointSize > 0.5 && crop.Inflate(2).Contains(l.StartBaseLine.X, l.StartBaseLine.Y))
                     .OrderBy(l => Math.Round(l.StartBaseLine.Y, 1)).ThenBy(l => l.StartBaseLine.X))
        {
            var duplicate = false;
            for (var k = letters.Count - 1; k >= 0 && k >= letters.Count - 4; k--)
            {
                var p = letters[k];
                if (p.Value == l.Value && Math.Abs(p.StartBaseLine.X - l.StartBaseLine.X) < 0.7
                    && Math.Abs(p.StartBaseLine.Y - l.StartBaseLine.Y) < 0.7)
                {
                    fakeBold.Add(p);
                    duplicate = true;
                    break;
                }
            }
            if (!duplicate)
                letters.Add(l);
        }

        // Almost no readable text: a scan, text drawn as shapes, or text running sideways. Read it with OCR.
        if (letters.Count < 10 && raster != null
            && (page.NumberOfImages > 0 || page.Paths.Count > 20 || page.Letters.Count > letters.Count + 10))
        {
            (content.Width, content.Height) = raster.PageSize(index);
            ReadScanned(content, raster);
            return content;
        }

        // Shapes: shading behind text, lines used as rules and borders, and the rest (charts, drawings).
        var letterBoxes = letters.Select(l => Local(ToBox(l.BoundingBox))).Where(b => b.Area > 0).ToList();
        var drawings = new List<(Box Box, bool Curvy)>();
        var marks = new List<(Box Box, string Text, string Color)>(); // list bullets drawn as small shapes
        foreach (var path in page.Paths)
        {
            if (path.IsClipping)
                continue;
            var bounds = path.GetBoundingRectangle();
            if (bounds == null)
                continue;
            var box = Local(ToBox(bounds.Value));
            if (box.Right < 0 || box.Top < 0 || box.Left > pageBox.Right || box.Bottom > pageBox.Top)
                continue;
            var curvy = path.Any(Curved);
            if (path.IsStroked && !path.IsFilled && curvy && IsDot(box))
            {
                AddMark(marks, box, "◦", Hex(path.StrokeColor));
                continue;
            }
            if (path.IsFilled)
            {
                // One path often holds several separate rectangles (all the highlights of a paragraph, say).
                var color = Hex(path.FillColor);
                var pieces = path.Count > 1 && path.All(sub => sub.IsClosed() || sub.IsDrawnAsRectangle)
                    ? path.Select(sub => (Bounds: sub.GetBoundingRectangle(), Curvy: Curved(sub)))
                          .Where(x => x.Bounds != null).Select(x => (Box: Local(ToBox(x.Bounds!.Value)), x.Curvy)).ToList()
                    : [(box, curvy)];
                foreach (var (raw, pieceCurvy) in pieces)
                {
                    var piece = new Box(Math.Max(0, raw.Left), Math.Max(0, raw.Bottom), Math.Min(pageBox.Right, raw.Right), Math.Min(pageBox.Top, raw.Top));
                    if (piece.Width <= 0 || piece.Height <= 0)
                        continue;
                    if (IsDot(piece))
                        AddMark(marks, piece, pieceCurvy ? "•" : "▪", color);
                    else if (piece.Height <= 2.5 && piece.Width >= 6)
                        content.Rules.Add(new Rule(piece, color, Math.Max(0.25, piece.Height), true));
                    else if (piece.Width <= 2.5 && piece.Height >= 6)
                        content.Rules.Add(new Rule(piece, color, Math.Max(0.25, piece.Width), false));
                    else if (piece.Width <= 6.5 && piece.Height >= 12 && piece.Height >= 3 * piece.Width)
                        content.Rules.Add(new Rule(piece, color, piece.Width, false)); // a thick bar, e.g. a quote's left edge
                    else if (!IsWhite(color) && piece.Area < 0.85 * pageBox.Area)
                    {
                        var holdsText = letterBoxes.Any(l => piece.Contains(l.CenterX, l.CenterY));
                        if (holdsText)
                            content.Fills.Add(new Fill(piece, color));
                        else
                            drawings.Add((piece, pieceCurvy));
                    }
                }
            }
            if (path.IsStroked)
            {
                var color = Hex(path.StrokeColor);
                var width = Math.Clamp(path.LineWidth, 0.25, 6);
                var straight = true;
                foreach (var sub in path)
                {
                    PdfPoint? start = null, current = null;
                    foreach (var command in sub.Commands)
                    {
                        switch (command)
                        {
                            case PdfSubpath.Move move:
                                start = current = move.Location;
                                break;
                            case PdfSubpath.Line line:
                                straight &= AddStrokedLine(content, Local, line.From, line.To, color, width);
                                current = line.To;
                                break;
                            case PdfSubpath.Close when start != null && current != null:
                                straight &= AddStrokedLine(content, Local, current.Value, start.Value, color, width);
                                current = start;
                                break;
                            case PdfSubpath.BezierCurve:
                                straight = false;
                                break;
                        }
                    }
                }
                if (!straight && box.Area > 0)
                    drawings.Add((box, true));
            }
        }

        // Charts and drawings: groups of shapes covering a fair area with little text in it become one picture.
        var figures = new List<Box>();
        if (raster != null && page.Rotation.Value == 0)
        {
            foreach (var (box, count, curvy) in Cluster(drawings))
            {
                if (box.Area < 900 || box.Area > 0.9 * pageBox.Area || count < 3 && !curvy)
                    continue;
                var textArea = letterBoxes.Where(l => box.Contains(l.CenterX, l.CenterY)).Sum(l => l.Area);
                if (textArea / box.Area > 0.1)
                    continue;
                figures.Add(box.Inflate(1));
            }
            foreach (var box in figures)
            {
                var png = raster.Render(index, crop, Global(box, crop), 200, false);
                if (png != null)
                    content.Images.Add(new PlacedImage(box, png, false));
            }
        }
        bool InFigure(double x, double y) => figures.Any(f => f.Contains(x, y));

        // Words, with each glyph's font and color.
        var faces = new Dictionary<(string?, bool, bool), FontFace>();
        var textLetters = letters.Where(l =>
        {
            var b = Local(ToBox(l.BoundingBox));
            return !InFigure(b.CenterX, b.CenterY);
        }).ToList();
        var words = new List<TWord>();
        foreach (var word in NearestNeighbourWordExtractor.Instance.GetWords(textLetters))
        {
            var w = new TWord();
            foreach (var l in word.Letters.OrderBy(l => l.StartBaseLine.X))
            {
                var key = (l.FontName, l.FontDetails?.IsBold ?? false, l.FontDetails?.IsItalic ?? false);
                if (!faces.TryGetValue(key, out var face))
                    faces[key] = face = FontNames.Resolve(key.Item1, key.Item2, key.Item3);
                if (fakeBold.Contains(l) || l.RenderingMode == UglyToad.PdfPig.Core.TextRenderingMode.FillThenStroke)
                    face = face with { Bold = true };
                var x0 = l.StartBaseLine.X - crop.Left;
                var x1 = Math.Max(l.EndBaseLine.X - crop.Left, x0 + Math.Max(0, l.Width));
                var invisible = l.RenderingMode is UglyToad.PdfPig.Core.TextRenderingMode.Neither
                                    or UglyToad.PdfPig.Core.TextRenderingMode.NeitherClip;
                var stroked = l.RenderingMode is UglyToad.PdfPig.Core.TextRenderingMode.Stroke
                                  or UglyToad.PdfPig.Core.TextRenderingMode.StrokeClip;
                w.Glyphs.Add(new Glyph
                {
                    Text = l.Value, X0 = x0, X1 = x1, Baseline = l.StartBaseLine.Y - crop.Bottom,
                    Size = Math.Round(l.PointSize * 2) / 2, ExactSize = l.PointSize, Face = face,
                    Color = invisible ? "000000" : Hex(stroked ? l.StrokeColor : l.Color),
                });
            }
            if (w.Glyphs.Count == 0)
                continue;
            Finish(w);
            words.Add(w);
        }

        // Bullets drawn as shapes become bullet characters in front of the word they mark.
        foreach (var (box, text, color) in marks)
        {
            var target = words.Where(w => box.CenterY >= w.Baseline - 0.05 * w.Size && box.CenterY <= w.Baseline + 0.7 * w.Size
                                          && w.X0 - box.Right > 0 && w.X0 - box.Right <= 2.5 * w.Size)
                .MinBy(w => w.X0 - box.Right);
            if (target == null || box.Height > 0.75 * target.Size)
                continue;
            var bullet = new TWord();
            bullet.Glyphs.Add(new Glyph
            {
                Text = text, X0 = box.Left, X1 = box.Right, Baseline = target.Baseline, Size = target.Size,
                Face = target.Glyphs[0].Face with { Bold = false, Italic = false }, Color = color,
            });
            Finish(bullet);
            words.Add(bullet);
        }
        content.Lines.AddRange(BuildLines(words));
        content.InvisibleText = letters.Count(l => l.RenderingMode is UglyToad.PdfPig.Core.TextRenderingMode.Neither
                                                       or UglyToad.PdfPig.Core.TextRenderingMode.NeitherClip) > letters.Count / 2;

        // Pictures. JPEGs are kept as they are; other images are decoded, or drawn by Windows when that fails.
        foreach (var image in SafeImages(page))
        {
            var box = Local(ToBox(image.BoundingBox));
            var visible = new Box(Math.Max(0, box.Left), Math.Max(0, box.Bottom),
                                  Math.Min(pageBox.Right, box.Right), Math.Min(pageBox.Top, box.Top));
            if (visible.Width < 4 || visible.Height < 4 || InFigure(visible.CenterX, visible.CenterY))
                continue;
            if (content.InvisibleText && visible.Area > 0.5 * pageBox.Area)
                continue; // the scan under a PDF that already has its text
            var (data, jpeg) = ImageBytes(image);
            var clipped = visible.Area < 0.97 * box.Area;
            if ((data == null || clipped) && raster != null && page.Rotation.Value == 0)
            {
                var dpi = Math.Clamp(image.WidthInSamples / Math.Max(1, box.Width / 72), 96, 220);
                (data, jpeg) = (raster.Render(index, crop, Global(visible, crop), dpi, false), false);
            }
            if (data != null)
                content.Images.Add(new PlacedImage(visible, data, jpeg));
        }

        try
        {
            foreach (var link in page.GetHyperlinks())
                if (link.Uri is { } uri && (uri.StartsWith("http", StringComparison.OrdinalIgnoreCase)
                                            || uri.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)))
                    content.Links.Add((Local(ToBox(link.Bounds)), uri));
        }
        catch (Exception ex) when (ex is not OutOfMemoryException) { }

        return content;
    }

    /// <summary>Curves, or (after clipping, which turns curves into short lines) a closed shape with many sides.</summary>
    static bool Curved(PdfSubpath sub) =>
        sub.Commands.Any(c => c is PdfSubpath.BezierCurve) || sub.Commands.Count(c => c is PdfSubpath.Line) > 6;

    static bool IsDot(Box b) => b.Width is >= 1.5 and <= 7 && b.Height is >= 1.5 and <= 7 && Math.Abs(b.Width - b.Height) <= 1.5;

    static void AddMark(List<(Box Box, string Text, string Color)> marks, Box box, string text, string color)
    {
        if (!marks.Any(m => m.Box.OverlapArea(box) > 0))
            marks.Add((box, text, color));
    }

    static IEnumerable<IPdfImage> SafeImages(Page page)
    {
        List<IPdfImage> images;
        try { images = page.GetImages().ToList(); }
        catch (Exception ex) when (ex is not OutOfMemoryException) { yield break; }
        foreach (var image in images)
            yield return image;
    }

    static (byte[]? Data, bool Jpeg) ImageBytes(IPdfImage image)
    {
        try
        {
            var filter = image.ImageDictionary.Data.TryGetValue("Filter", out var f) ? f : null;
            var dct = filter is NameToken { Data: "DCTDecode" }
                      || filter is ArrayToken { Length: 1 } array && array[0] is NameToken { Data: "DCTDecode" };
            var simpleColors = image.ColorSpaceDetails?.NumberOfColorComponents is 1 or 3;
            if (dct && simpleColors && image.MaskImage == null && (image.Decode == null || image.Decode.Count == 0))
                return (image.RawMemory.ToArray(), true);
            if (image.MaskImage == null && image.TryGetPng(out var png))
                return (png, false);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException) { }
        return (null, false);
    }

    /// <summary>A scanned page (or one whose text is drawn as shapes): read it with OCR, or keep it as a picture.</summary>
    static void ReadScanned(PageContent content, PdfRaster raster)
    {
        var lines = raster.RecognizeText(content.Index) ?? [];

        // Font size from the words' boxes: a box reaches from the lowest descender to the highest ascender, so
        // what it measures depends on the letters in the word ("una" is shorter than "Hoy").
        static (double Top, double Depth) Reach(string text) => (
            text.Any(c => char.IsUpper(c) || char.IsDigit(c) || "bdfhiklt¿?¡!()[]{}/\\|%#&@$'\"«»".Contains(c)
                          || c > 127 && char.IsLetter(c)) ? 0.72 : 0.52,
            text.Any(c => "gjpqyQ,;()[]{}|ç".Contains(c)) ? 0.21 : 0);
        var measured = lines.Select(line =>
        {
            var size = Median(line.Select(w => w.Box.Height / (Reach(w.Text).Top + Reach(w.Text).Depth)));
            var baseline = Median(line.Select(w => w.Box.Bottom + Reach(w.Text).Depth * size));
            return (Line: line, Size: size, Baseline: baseline);
        }).ToList();
        // Recognition is a little uneven: sizes close to the page's most common one are that size.
        var body = measured.Count > 0
            ? measured.SelectMany(m => Enumerable.Repeat(m.Size, Math.Max(1, m.Line.Sum(w => w.Text.Length)))).Order()
                .ElementAt(measured.Sum(m => Math.Max(1, m.Line.Sum(w => w.Text.Length))) / 2)
            : 0;

        // The typeface: of the fonts every Windows has, the one whose widths are closest to the page's.
        var sample = measured.SelectMany(m => m.Line.Where(w => w.Text.Length >= 3).Select(w => (w.Text, w.Box, m.Size)))
            .Take(300).ToList();
        var family = new[] { "Arial", "Segoe UI", "Calibri", "Times New Roman", "Verdana" }.MinBy(f =>
        {
            double ink = 0, set = 0;
            foreach (var (text, box, size) in sample)
                if (TextWidth.Of(new FontFace(f, false, false), Math.Round(size * 2) / 2, text) is double width)
                    (ink, set) = (ink + box.Width, set + width);
            return set > 0 ? Math.Abs(Math.Log(ink / set / 0.97)) : double.MaxValue;
        })!;

        var words = new List<TWord>();
        foreach (var (line, rawSize, baseline) in measured)
        {
            var exact = Math.Abs(rawSize - body) <= 0.12 * body ? body : rawSize;
            var size = Math.Clamp(Math.Round(exact * 2) / 2, 4, 72);
            foreach (var (text, box) in line)
            {
                var w = new TWord();
                w.Glyphs.Add(new Glyph
                {
                    Text = text, X0 = box.Left, X1 = box.Right, Baseline = baseline, Size = size,
                    Face = new FontFace(family, false, false),
                });
                Finish(w);
                words.Add(w);
            }
        }
        if (words.Sum(w => w.Text.Length) >= 15)
        {
            content.Lines.AddRange(BuildLines(words));
            return;
        }
        var page = raster.Render(content.Index, default, null, 150, true);
        if (page != null)
            content.Images.Add(new PlacedImage(new Box(0, 0, content.Width, content.Height), page, true));
    }

    static void Finish(TWord w)
    {
        w.X0 = w.Glyphs.Min(g => g.X0);
        w.X1 = w.Glyphs.Max(g => g.X1);
        w.Size = w.Glyphs.Max(g => g.Size);
        w.Baseline = w.Glyphs.First(g => g.Size == w.Size).Baseline;
    }

    /// <summary>Groups words into text lines (words whose main body overlaps vertically) and splits each line at wide gaps.</summary>
    public static List<TLine> BuildLines(List<TWord> words)
    {
        var lines = new List<(TLine Line, TWord Anchor)>();
        foreach (var w in words.OrderByDescending(w => w.Baseline).ThenBy(w => w.X0))
        {
            var best = -1;
            var bestOverlap = 0.0;
            for (var k = lines.Count - 1; k >= 0 && k >= lines.Count - 8; k--)
            {
                var a = lines[k].Anchor;
                var overlap = Math.Min(a.CoreTop, w.CoreTop) - Math.Max(a.CoreBottom, w.CoreBottom);
                var ratio = overlap / Math.Min(a.CoreTop - a.CoreBottom, w.CoreTop - w.CoreBottom);
                if (ratio > bestOverlap)
                    (best, bestOverlap) = (k, ratio);
            }
            if (best >= 0 && bestOverlap >= 0.5)
            {
                lines[best].Line.Words.Add(w);
                if (w.Size > lines[best].Anchor.Size * 1.05)
                    lines[best] = (lines[best].Line, w);
            }
            else
            {
                var line = new TLine();
                line.Words.Add(w);
                lines.Add((line, w));
            }
        }

        var result = new List<TLine>();
        foreach (var (line, _) in lines)
        {
            line.Words.Sort((a, b) => a.X0.CompareTo(b.X0));
            var glyphs = line.Words.SelectMany(w => w.Glyphs).ToList();
            line.Size = glyphs.GroupBy(g => g.Size).OrderByDescending(g => g.Sum(x => x.Text.Length)).ThenByDescending(g => g.Key).First().Key;
            line.Baseline = Median(line.Words.Where(w => Math.Abs(w.Size - line.Size) < 0.6).Select(w => w.Baseline)
                                       .DefaultIfEmpty(line.Words[0].Baseline));
            foreach (var g in glyphs)
            {
                if (g.Size >= 0.85 * line.Size)
                    continue;
                if (g.Baseline > line.Baseline + 0.18 * line.Size)
                    g.Superscript = true;
                else if (g.Baseline < line.Baseline - 0.1 * line.Size)
                    g.Subscript = true;
            }
            var segment = new List<TWord> { line.Words[0] };
            for (var i = 1; i < line.Words.Count; i++)
            {
                var gap = line.Words[i].X0 - line.Words[i - 1].X1;
                if (gap > 1.1 * line.Size)
                {
                    line.Segments.Add(segment);
                    segment = [];
                }
                segment.Add(line.Words[i]);
            }
            line.Segments.Add(segment);
            result.Add(line);
        }
        return result.OrderByDescending(l => l.Baseline).ToList();
    }

    static bool AddStrokedLine(PageContent content, Func<Box, Box> local, PdfPoint a, PdfPoint b, string color, double width)
    {
        if (Math.Abs(a.Y - b.Y) < 0.6 && Math.Abs(a.X - b.X) >= 6)
        {
            var box = local(new Box(Math.Min(a.X, b.X), a.Y - width / 2, Math.Max(a.X, b.X), a.Y + width / 2));
            content.Rules.Add(new Rule(box, color, width, true));
            return true;
        }
        if (Math.Abs(a.X - b.X) < 0.6 && Math.Abs(a.Y - b.Y) >= 6)
        {
            var box = local(new Box(a.X - width / 2, Math.Min(a.Y, b.Y), a.X + width / 2, Math.Max(a.Y, b.Y)));
            content.Rules.Add(new Rule(box, color, width, false));
            return true;
        }
        return Math.Abs(a.X - b.X) < 0.6 && Math.Abs(a.Y - b.Y) < 0.6; // a dot: neither a rule nor a drawing
    }

    static List<(Box Box, int Count, bool Curvy)> Cluster(List<(Box Box, bool Curvy)> items)
    {
        var clusters = items.Select(i => (i.Box, Count: 1, i.Curvy)).ToList();
        for (var merged = true; merged;)
        {
            merged = false;
            for (var i = 0; i < clusters.Count && !merged; i++)
                for (var j = i + 1; j < clusters.Count; j++)
                {
                    if (clusters[i].Box.Inflate(4).OverlapArea(clusters[j].Box) <= 0)
                        continue;
                    clusters[i] = (clusters[i].Box.Union(clusters[j].Box), clusters[i].Count + clusters[j].Count,
                                   clusters[i].Curvy || clusters[j].Curvy);
                    clusters.RemoveAt(j);
                    merged = true;
                    break;
                }
        }
        return clusters;
    }

    static Box Global(Box b, Box crop) => new(b.Left + crop.Left, b.Bottom + crop.Bottom, b.Right + crop.Left, b.Top + crop.Bottom);

    static Box ToBox(PdfRectangle r) =>
        new(Math.Min(r.Left, r.Right), Math.Min(r.Bottom, r.Top), Math.Max(r.Left, r.Right), Math.Max(r.Bottom, r.Top));

    public static string Hex(IColor? color)
    {
        if (color == null)
            return "000000";
        try
        {
            var (r, g, b) = color.ToRGBValues();
            return $"{To255(r):X2}{To255(g):X2}{To255(b):X2}";
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return "000000";
        }
        static int To255(double v) => (int)Math.Round(Math.Clamp(v, 0, 1) * 255);
    }

    public static bool IsWhite(string hex) => Luminance(hex) > 0.985;

    public static double Luminance(string hex)
    {
        var v = System.Convert.ToInt32(hex, 16);
        return (0.299 * (v >> 16 & 255) + 0.587 * (v >> 8 & 255) + 0.114 * (v & 255)) / 255;
    }

    public static double Median(IEnumerable<double> values)
    {
        var sorted = values.OrderBy(v => v).ToList();
        return sorted.Count == 0 ? 0 : sorted.Count % 2 == 1
            ? sorted[sorted.Count / 2]
            : (sorted[sorted.Count / 2 - 1] + sorted[sorted.Count / 2]) / 2;
    }
}

/// <summary>Maps PDF font names ("ABCDEF+TimesNewRomanPS-BoldMT") to installed font families and styles.</summary>
static class FontNames
{
    static readonly Lazy<HashSet<string>> Installed = new(() =>
    {
        try
        {
            using var fonts = new System.Drawing.Text.InstalledFontCollection();
            return new HashSet<string>(fonts.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);
        }
        catch
        {
            return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        }
    });

    static readonly Dictionary<string, string> Aliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Helvetica"] = "Arial", ["Helvetica Neue"] = "Arial", ["Arial MT"] = "Arial", ["Times"] = "Times New Roman",
        ["Times Roman"] = "Times New Roman", ["Courier"] = "Courier New", ["Symbol MT"] = "Symbol",
        ["Liberation Sans"] = "Arial", ["Liberation Serif"] = "Times New Roman", ["Liberation Mono"] = "Courier New",
        ["Arimo"] = "Arial", ["Tinos"] = "Times New Roman", ["Cousine"] = "Courier New", ["Carlito"] = "Calibri",
        ["Caladea"] = "Cambria", ["DejaVu Sans"] = "Verdana", ["Nimbus Sans"] = "Arial", ["Nimbus Roman"] = "Times New Roman",
    };

    static readonly string[] WeightWords =
        ["Black", "Heavy", "ExtraBold", "UltraBold", "SemiBold", "DemiBold", "Semibold", "Light", "ExtraLight", "Thin",
         "Medium", "Condensed", "Narrow", "SemiLight", "Semilight"];

    public static FontFace Resolve(string? pdfName, bool flagBold, bool flagItalic)
    {
        var name = pdfName ?? "";
        var plus = name.IndexOf('+');
        if (plus >= 0 && plus <= 7)
            name = name[(plus + 1)..];
        var cut = name.IndexOfAny(['-', ',']);
        var family = cut > 0 ? name[..cut] : name;
        var style = cut > 0 ? name[(cut + 1)..] : "";
        family = Regex.Replace(family, "(PSMT|PS|MT)$", "");
        style = Regex.Replace(style, "(PSMT|MT)$", "");
        var styleLower = style.ToLowerInvariant();
        var bold = flagBold || Regex.IsMatch(styleLower, "bold|black|heavy");
        var italic = flagItalic || Regex.IsMatch(styleLower, "italic|oblique|^it$|it$");
        foreach (var embedded in new[] { "BoldItalic", "Bold", "Italic" })
            if (family.EndsWith(embedded, StringComparison.Ordinal) && family.Length > embedded.Length)
            {
                family = family[..^embedded.Length];
                bold |= embedded.Contains("Bold");
                italic |= embedded.Contains("Italic");
            }

        var spaced = SplitWords(family);
        // "Arial-Black", "SegoeUI-Semibold", "Calibri-Light": families of their own on Windows.
        foreach (var weight in WeightWords)
            if (style.Contains(weight, StringComparison.OrdinalIgnoreCase) && IsInstalled($"{spaced} {SplitWords(weight)}"))
                return new FontFace($"{spaced} {SplitWords(weight)}", Regex.IsMatch(styleLower.Replace(weight.ToLowerInvariant(), ""), "bold"), italic);

        if (Aliases.TryGetValue(spaced, out var alias))
            return new FontFace(alias, bold, italic);
        if (IsInstalled(spaced))
            return new FontFace(spaced, bold, italic);
        if (IsInstalled(family))
            return new FontFace(family, bold, italic);
        return new FontFace(Substitute(spaced), bold, italic);
    }

    static bool IsInstalled(string family) => Installed.Value.Contains(family);

    static string SplitWords(string name) =>
        Regex.Replace(Regex.Replace(name, "(?<=[a-z])(?=[A-Z])", " "), "(?<=[A-Z])(?=[A-Z][a-z])", " ").Trim();

    static string Substitute(string family)
    {
        var name = family.ToLowerInvariant();
        if (name.Contains("mono") || name.Contains("courier") || name.Contains("consol") || name.Contains("code"))
            return IsInstalled("Consolas") ? "Consolas" : "Courier New";
        if (name.Contains("serif") && !name.Contains("sans") || name.Contains("times") || name.Contains("roman")
            || name.Contains("georgia") || name.Contains("garamond") || name.Contains("minion") || name.Contains("book")
            || name.Contains("baskerville") || name.Contains("palatino") || name.Contains("cambria") || name.Contains("caslon"))
            return "Times New Roman";
        if (name.Contains("narrow") || name.Contains("condensed"))
            return IsInstalled("Arial Narrow") ? "Arial Narrow" : "Arial";
        if (name.Contains("symbol") || name.Contains("dingbat") || name.Contains("wingding"))
            return "Segoe UI Symbol";
        return "Arial";
    }
}

/// <summary>Word's single line height and descent for a font, as fractions of the font size.</summary>
/// <summary>How wide Word will set a piece of text: its advance widths in the font, unhinted, in points.</summary>
static class TextWidth
{
    static readonly System.Drawing.Bitmap Canvas = new(1, 1);
    static readonly System.Drawing.Graphics G = CreateGraphics();
    static readonly Dictionary<(string, bool, bool, double), System.Drawing.Font?> Fonts = [];

    static System.Drawing.Graphics CreateGraphics()
    {
        var g = System.Drawing.Graphics.FromImage(Canvas);
        g.PageUnit = System.Drawing.GraphicsUnit.Point;
        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
        return g;
    }

    public static double? Of(FontFace face, double size, string text)
    {
        lock (Fonts)
        {
            var key = (face.Family, face.Bold, face.Italic, size);
            if (!Fonts.TryGetValue(key, out var font))
            {
                try
                {
                    var style = (face.Bold ? System.Drawing.FontStyle.Bold : 0) | (face.Italic ? System.Drawing.FontStyle.Italic : 0);
                    font = new System.Drawing.Font(face.Family, (float)size, style, System.Drawing.GraphicsUnit.Point);
                    if (!string.Equals(font.Name, face.Family, StringComparison.OrdinalIgnoreCase))
                        font = null; // not installed: GDI would measure a stand-in
                }
                catch
                {
                    font = null;
                }
                Fonts[key] = font;
            }
            if (font == null)
                return null;
            return G.MeasureString(text, font, System.Drawing.PointF.Empty, System.Drawing.StringFormat.GenericTypographic).Width;
        }
    }
}

static class FontMetrics
{
    static readonly Dictionary<string, (double Line, double Descent)> Cache = new(StringComparer.OrdinalIgnoreCase);

    public static (double Line, double Descent) Of(string family)
    {
        lock (Cache)
        {
            if (Cache.TryGetValue(family, out var m))
                return m;
            try
            {
                using var f = new System.Drawing.FontFamily(family);
                var style = f.IsStyleAvailable(System.Drawing.FontStyle.Regular) ? System.Drawing.FontStyle.Regular
                          : f.IsStyleAvailable(System.Drawing.FontStyle.Bold) ? System.Drawing.FontStyle.Bold
                          : System.Drawing.FontStyle.Italic;
                double em = f.GetEmHeight(style);
                m = (f.GetLineSpacing(style) / em, f.GetCellDescent(style) / em);
            }
            catch
            {
                m = (1.15, 0.21);
            }
            return Cache[family] = m;
        }
    }
}
