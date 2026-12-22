using System.Text.RegularExpressions;

namespace TransformTo;

/// <summary>
/// Turns what <see cref="PageReader"/> found on each page into Word blocks: paragraphs, tables, pictures and rules,
/// each placed where it was on the page.
/// </summary>
sealed class LayoutBuilder(List<PageContent> pages)
{
    public double MarginLeft = 72, MarginRight = 72, MarginTop = 72, MarginBottom = 36;
    public string BodyFont = "Arial";
    public double BodySize = 11;
    readonly Dictionary<int, double> pitchBySize = [];

    public List<PageLayout> Build()
    {
        CollectStatistics();
        var layouts = pages.Select(BuildPage).ToList();

        // Vertical margins follow what the pages actually use, so each page's content fits on one Word page.
        var used = layouts.Where(l => l.Blocks.Count > 0).ToList();
        if (used.Count > 0)
        {
            MarginTop = Math.Clamp(used.Min(l => l.Height - l.Blocks.Max(b => b.TopEdge)) - 1, 4, 108);
            MarginBottom = Math.Clamp(used.Min(l => l.Blocks.Min(b => b.BottomEdge)) * 0.5, 4, 54);
        }
        foreach (var layout in layouts)
        {
            var spaced = Space(layout.Blocks, layout.Height - MarginTop);
            layout.Blocks.Clear();
            layout.Blocks.AddRange(spaced);
        }
        AssignOutlineLevels(layouts);
        return layouts;
    }

    void CollectStatistics()
    {
        var glyphs = pages.SelectMany(p => p.Lines).SelectMany(l => l.Words).SelectMany(w => w.Glyphs).ToList();
        if (glyphs.Count > 0)
        {
            BodySize = glyphs.GroupBy(g => g.Size).MaxBy(g => g.Sum(x => x.Text.Length))!.Key;
            BodyFont = glyphs.GroupBy(g => g.Face.Family).MaxBy(g => g.Sum(x => x.Text.Length))!.Key;
        }

        var pitches = new Dictionary<int, List<double>>();
        foreach (var page in pages)
            for (var i = 1; i < page.Lines.Count; i++)
            {
                TLine a = page.Lines[i - 1], b = page.Lines[i];
                var pitch = a.Baseline - b.Baseline;
                if (Math.Abs(a.Size - b.Size) < 0.6 && Math.Abs(a.Left - b.Left) < 3 * a.Size
                    && pitch > 0.9 * a.Size && pitch < 2.0 * a.Size)
                {
                    var key = (int)Math.Round(a.Size * 2);
                    if (!pitches.TryGetValue(key, out var list))
                        pitches[key] = list = [];
                    list.Add(pitch);
                }
            }
        foreach (var (key, list) in pitches)
            if (list.Count >= 2)
                pitchBySize[key] = PageReader.Median(list);

        var extents = new List<(double Left, double Right, double Width)>();
        foreach (var page in pages)
        {
            var boxes = page.Lines.Select(l => l.Box)
                .Concat(page.Images.Select(i => i.Box))
                .Concat(page.Rules.Where(r => r.Horizontal).Select(r => r.Box))
                .Concat(page.Fills.Where(f => page.Lines.Any(l => f.Box.Contains(l.Box.CenterX, l.Box.CenterY))).Select(f => f.Box))
                .Where(b => b.Width < 0.97 * page.Width)
                .ToList();
            if (boxes.Count > 0)
                extents.Add((boxes.Min(b => b.Left), boxes.Max(b => b.Right), page.Width));
        }
        if (extents.Count > 0)
        {
            var width = extents.Min(e => e.Width);
            MarginLeft = Math.Clamp(extents.Min(e => e.Left) - 1, 4, 0.4 * width);
            MarginRight = Math.Clamp(extents.Min(e => e.Width - e.Right) - 2, 4, 0.4 * width);
        }
    }

    double TypicalPitch(double size, string font) =>
        pitchBySize.TryGetValue((int)Math.Round(size * 2), out var pitch) ? pitch : FontMetrics.Of(font).Line * size;

    // -----------------------------------------------------------------------------------------------------------
    // Pages
    // -----------------------------------------------------------------------------------------------------------

    sealed class Frame
    {
        public Box Box;
        public readonly List<Fill> Fills = [];
        public readonly List<Rule> Rules = [];
    }

    sealed class Band
    {
        public readonly List<TLine> Lines = [];
        public double CoreBottom => Lines.Min(l => l.CoreBottom);
        public double CoreTop => Lines.Max(l => l.CoreTop);
        public double Size => Lines.Max(l => l.Size);
        public Box Box => Box.Of(Lines.Select(l => l.Box));
        public IEnumerable<(double L, double R)> Segments =>
            Lines.SelectMany(l => l.Segments).Select(s => (s[0].X0, s.Max(w => w.X1)));
        public bool HasGap => Merge(Segments).Count > 1;
    }

    enum ZoneKind { Flow, Table, Columns }

    sealed class Zone
    {
        public ZoneKind Kind;
        public readonly List<Band> Bands = [];
        public readonly List<Frame?> BandFrames = []; // the shading/lines each band sits in
        public IEnumerable<Frame> Frames => BandFrames.OfType<Frame>().Distinct();
        public IEnumerable<TLine> Lines => Bands.SelectMany(b => b.Lines);
        public double CoreBottom => Bands[^1].CoreBottom;
        public double Size => PageReader.Median(Lines.Select(l => l.Size));
        public List<(double L, double R)> Columns => Merge(Bands.SelectMany(b => b.Segments));
    }

    sealed class PageContext
    {
        public required PageContent Page;
        public required Box Area;
        public readonly HashSet<Rule> UsedRules = [];
        public readonly HashSet<Fill> UsedFills = [];
        public readonly HashSet<PlacedImage> UsedImages = [];
        /// <summary>Pictures with text beside them, and how far that text is pushed in (left, right).</summary>
        public readonly List<(Box Box, double ShiftLeft, double ShiftRight)> Wraps = [];
        public readonly List<Box> Behind = [];

        (double Box, double ShiftLeft, double ShiftRight)? WrapOf(TLine line)
        {
            foreach (var (box, left, right) in Wraps)
                if (line.Baseline + 0.3 * line.Size >= box.Bottom - 2 && line.Baseline + 0.3 * line.Size <= box.Top + 2)
                {
                    if (line.Left >= box.Right - 2)
                        return (0, left, 0);
                    if (line.Right <= box.Left + 2)
                        return (0, 0, right);
                }
            return null;
        }

        /// <summary>A line's left edge as if the picture beside it weren't there.</summary>
        public double Left(TLine line) => line.Left - (WrapOf(line)?.ShiftLeft ?? 0);
        public double Right(TLine line) => line.Right + (WrapOf(line)?.ShiftRight ?? 0);
        public bool Beside(TLine line) => WrapOf(line) != null;
    }

    PageLayout BuildPage(PageContent page)
    {
        var area = new Box(MarginLeft, 0, page.Width - MarginRight, page.Height);
        var ctx = new PageContext { Page = page, Area = area };
        var layout = new PageLayout { Width = page.Width, Height = page.Height };

        // Tables first (they take the pictures inside their cells), then pictures with text beside or over them,
        // then the running text, which flows around those pictures.
        var zones = BuildZones(page, BuildFrames(page));
        var built = new Dictionary<Zone, List<Block>>();
        foreach (var zone in zones.Where(z => z.Kind != ZoneKind.Flow))
            built[zone] = [zone.Kind == ZoneKind.Table ? BuildTable(ctx, zone) : BuildColumns(ctx, zone)];
        var anchored = new List<ImageBlock>();
        foreach (var image in page.Images.Where(i => !ctx.UsedImages.Contains(i)))
        {
            // Lines along a picture's edges are its frame: the picture stands for them.
            foreach (var rule in page.Rules.Where(r => image.Box.Inflate(3).Contains(r.Box)
                                                       && (r.Horizontal ? r.Box.Width : r.Box.Height) >= 0.5 * (r.Horizontal ? image.Box.Width : image.Box.Height)))
                ctx.UsedRules.Add(rule);
            var block = ImageFor(image, area);
            var over = page.Lines.Any(l => l.Box.OverlapArea(image.Box) > 0.3 * l.Box.Area);
            var beside = page.Lines.Where(l => l.Baseline + 0.3 * l.Size >= image.Box.Bottom && l.Baseline + 0.3 * l.Size <= image.Box.Top
                                               && (l.Left >= image.Box.Right - 2 || l.Right <= image.Box.Left + 2)).ToList();
            if (over || beside.Count > 0)
            {
                block.Placement = over ? Placement.BehindText : Placement.Wrapped;
                block.X = image.Box.Left;
                block.Y = page.Height - image.Box.Top;
                (block.Width, block.Height) = (image.Box.Width, image.Box.Height);
                if (over)
                    ctx.Behind.Add(image.Box);
                else
                {
                    var right = beside.Where(l => l.Left >= image.Box.Right - 2).Select(l => l.Left).DefaultIfEmpty().Min();
                    var left = beside.Where(l => l.Right <= image.Box.Left + 2).Select(l => l.Right).DefaultIfEmpty().Max();
                    block.WrapRight = right > 0 ? Math.Max(0, right - image.Box.Right) : 0;
                    block.WrapLeft = left > 0 ? Math.Max(0, image.Box.Left - left) : 0;
                    ctx.Wraps.Add((image.Box, right > 0 ? right - area.Left : 0, left > 0 ? area.Right - left : 0));
                }
                anchored.Add(block);
            }
            else
                layout.Blocks.Add(block);
        }
        foreach (var zone in zones)
            layout.Blocks.AddRange(built.TryGetValue(zone, out var blocks)
                ? blocks
                : BuildParagraphs(ctx, zone.Lines.ToList(), area, area, true, null));
        foreach (var rule in page.Rules.Where(r => r.Horizontal && !ctx.UsedRules.Contains(r) && r.Box.Width >= 0.15 * area.Width))
            layout.Blocks.Add(new Paragraph
            {
                LineHeight = 1, LineExact = true, FontSize = 1,
                IndentLeft = rule.Box.Left - area.Left, IndentRight = Math.Max(0, area.Right - rule.Box.Right),
                BorderBottom = new ParagraphBorder { Color = rule.Color, Width = rule.Thickness },
                TopEdge = rule.Box.Top + 1, BottomEdge = rule.Box.Bottom,
            });

        var ordered = layout.Blocks.OrderByDescending(b => b.TopEdge).ToList();
        layout.Blocks.Clear();
        layout.Blocks.AddRange(ordered);

        // Each floating picture hangs from the last paragraph that starts above it (any paragraph on the page works,
        // since it's placed relative to the page).
        foreach (var image in anchored)
        {
            // A paragraph with borders or shading can't sit beside a picture, so never hang the picture from one.
            var plain = layout.Blocks.OfType<Paragraph>()
                .Where(p => p.BorderTop == null && p.BorderBottom == null && p.BorderLeft == null && p.Shade == null).ToList();
            var host = plain.LastOrDefault(p => p.TopEdge >= page.Height - image.Y - 1) ?? plain.FirstOrDefault();
            if (host == null)
            {
                host = Paragraph.Spacer(1);
                host.TopEdge = page.Height - image.Y;
                host.BottomEdge = host.TopEdge - 1;
                layout.Blocks.Insert(0, host);
            }
            host.Anchors.Add(image);
        }
        return layout;
    }

    static ImageBlock ImageFor(PlacedImage image, Box area)
    {
        var (width, height) = (image.Box.Width, image.Box.Height);
        var room = area.Width + 0.6 * (area.Left);
        if (width > room)
            (width, height) = (room, height * room / width);
        var block = new ImageBlock
        {
            Data = image.Data, Jpeg = image.Jpeg, Width = width, Height = height,
            TopEdge = image.Box.Top, BottomEdge = image.Box.Top - height,
        };
        if (Math.Abs(image.Box.CenterX - area.CenterX) < 0.04 * area.Width && image.Box.Left > area.Left + 6)
            block.Align = Align.Center;
        else if (Math.Abs(image.Box.Right - area.Right) < 4 && image.Box.Left > area.Left + 0.3 * area.Width)
            block.Align = Align.Right;
        else
            block.IndentLeft = Math.Max(-area.Left * 0.6, Math.Min(image.Box.Left - area.Left, area.Width - width));
        return block;
    }

    /// <summary>Connected shading and rules: a table's fills and lines, a shaded box with its edge bar.</summary>
    List<Frame> BuildFrames(PageContent page)
    {
        var items = page.Fills.Select(f => (Box: f.Box, Fill: (Fill?)f, Rule: (Rule?)null))
            .Concat(page.Rules.Select(r => (Box: r.Box, Fill: (Fill?)null, Rule: (Rule?)r))).ToList();
        var parent = Enumerable.Range(0, items.Count).ToArray();
        int Find(int i) => parent[i] == i ? i : parent[i] = Find(parent[i]);
        for (var i = 0; i < items.Count; i++)
            for (var j = i + 1; j < items.Count; j++)
            {
                Box a = items[i].Box, b = items[j].Box;
                var touching = a.Inflate(1.5).OverlapArea(b) > 0 || a.Inflate(1.5).OverlapX(b) > 0 && a.Inflate(1.5).OverlapY(b) > 0;
                var stacked = items[i].Rule is { Horizontal: true } && items[j].Rule is { Horizontal: true }
                              && a.OverlapX(b) >= 0.8 * Math.Min(a.Width, b.Width)
                              && Math.Abs(a.CenterY - b.CenterY) <= 6 * BodySize;
                if (touching || stacked)
                    parent[Find(i)] = Find(j);
            }
        return items.Select((item, i) => (item, root: Find(i)))
            .GroupBy(x => x.root)
            .Select(g =>
            {
                var frame = new Frame { Box = Box.Of(g.Select(x => x.item.Box)) };
                foreach (var (item, _) in g)
                {
                    if (item.Fill != null)
                        frame.Fills.Add(item.Fill);
                    if (item.Rule != null)
                        frame.Rules.Add(item.Rule);
                }
                return frame;
            }).ToList();
    }

    List<Zone> BuildZones(PageContent page, List<Frame> frames)
    {
        // Bands: lines that overlap vertically (side-by-side columns whose lines don't line up end up in one band).
        var bands = new List<Band>();
        foreach (var line in page.Lines)
        {
            if (bands.Count > 0 && line.CoreTop > bands[^1].CoreBottom + 0.1 * line.Size)
                bands[^1].Lines.Add(line);
            else
            {
                var band = new Band();
                band.Lines.Add(line);
                bands.Add(band);
            }
        }

        Frame? FrameOf(Band band)
        {
            var box = band.Box;
            return frames.Where(f => f.Fills.Count > 0 || f.Rules.Count > 1)
                .Where(f => f.Box.Inflate(1).OverlapArea(box) >= 0.6 * box.Area)
                .MinBy(f => f.Box.Area);
        }

        var zones = new List<Zone>();
        foreach (var band in bands)
        {
            var frame = FrameOf(band);
            var last = zones.LastOrDefault();
            if (last != null && CanJoin(last, band, frame))
            {
                last.Bands.Add(band);
                last.BandFrames.Add(frame);
                continue;
            }
            var zone = new Zone();
            zone.Bands.Add(band);
            zone.BandFrames.Add(frame);
            zones.Add(zone);
        }

        foreach (var zone in zones)
            zone.Kind = Classify(zone, page);
        for (var i = 1; i < zones.Count; i++)
            if (zones[i].Kind == ZoneKind.Columns)
                TakeFirstLines(zones[i - 1], zones[i]);
        zones.RemoveAll(z => z.Bands.Count == 0);
        return zones;
    }

    /// <summary>
    /// Columns rarely start at the same height. The lines one has above the others looked like ordinary text on
    /// their own; they go back to their column, or they would be read before it.
    /// </summary>
    static void TakeFirstLines(Zone before, Zone zone)
    {
        while (before.Kind == ZoneKind.Flow && before.Bands.Count > 0)
        {
            var band = before.Bands[^1];
            var size = zone.Size;
            var pieces = Merge(band.Segments);
            if (before.BandFrames[^1] != null || pieces.Count != 1 || Math.Abs(band.Size - size) > 0.05 * size
                || band.CoreBottom - zone.Bands[0].CoreTop > size
                || !zone.Columns.Any(c => pieces[0].L >= c.L - 1 && pieces[0].R <= c.R + 1
                                          && pieces[0].R - pieces[0].L >= 0.6 * (c.R - c.L)))
                return;
            zone.Bands.Insert(0, band);
            zone.BandFrames.Insert(0, null);
            before.Bands.RemoveAt(before.Bands.Count - 1);
            before.BandFrames.RemoveAt(before.BandFrames.Count - 1);
        }
    }

    bool CanJoin(Zone zone, Band band, Frame? frame)
    {
        if (frame != null && zone.Frames.Contains(frame))
            return true;
        var grid = zone.Columns.Count > 1;
        if (!grid)
            return !band.HasGap && frame == zone.BandFrames[^1];
        var gap = zone.CoreBottom - band.CoreTop;
        var size = Math.Max(zone.Size, band.Size);
        if (gap > 2.5 * size || !band.HasGap && gap > 1.0 * size)
            return false;
        // No piece of the band may run into two of the zone's columns (text across the table ends it).
        var columns = zone.Columns;
        return !band.Segments.Any(s => columns.Count(c => Math.Min(c.R, s.R) - Math.Max(c.L, s.L) > 1) > 1);
    }

    ZoneKind Classify(Zone zone, PageContent page)
    {
        var columns = zone.Columns;
        if (columns.Count < 2)
            return ZoneKind.Flow;
        var lines = zone.Lines.ToList();
        var multi = lines.Count(l => l.Segments.Count > 1);
        if (multi < 2 && zone.Bands.Count < 2 && lines.Count < 3)
            return ZoneKind.Flow;
        if (multi == 0 && zone.Bands.All(b => b.Lines.Count == 1))
            return ZoneKind.Flow;

        // Text set in columns (newsletters, papers): few wide columns of long lines, no table shading or lines.
        var width = page.Width - MarginLeft - MarginRight;
        if (!zone.Frames.Any() && columns.Count <= 3 && columns.All(c => c.R - c.L >= 0.2 * width))
        {
            var perColumn = columns.Select(c => lines.SelectMany(l => l.Segments)
                .Where(s => s[0].X0 >= c.L - 1 && s.Max(w => w.X1) <= c.R + 1).ToList()).ToList();
            if (perColumn.All(segs => segs.Count >= 4
                                      && segs.Average(s => s.Max(w => w.X1) - s[0].X0) >= 0.6 * (columns[perColumn.IndexOf(segs)].R - columns[perColumn.IndexOf(segs)].L)))
                return ZoneKind.Columns;
        }
        return ZoneKind.Table;
    }

    static List<(double L, double R)> Merge(IEnumerable<(double L, double R)> intervals)
    {
        var merged = new List<(double L, double R)>();
        foreach (var (l, r) in intervals.OrderBy(i => i.L))
        {
            if (merged.Count > 0 && l <= merged[^1].R + 2)
                merged[^1] = (merged[^1].L, Math.Max(merged[^1].R, r));
            else
                merged.Add((l, r));
        }
        return merged;
    }

    // -----------------------------------------------------------------------------------------------------------
    // Paragraphs
    // -----------------------------------------------------------------------------------------------------------

    static readonly Regex NumberMarker = new(@"^\(?(\d{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,5})[.)]$");
    const string BulletChars = "•◦▪▫■□●○‣⁃–-*·→►✓✔❖➢➤";

    static double? MarkerTextStart(TLine line)
    {
        if (line.Words.Count < 2)
            return null;
        var t = line.Words[0].Text;
        var marker = t.Length == 1 && BulletChars.Contains(t[0]) || NumberMarker.IsMatch(t);
        return marker ? line.Words[1].X0 : null;
    }

    static Fill? FillOf(PageContext ctx, TLine line)
    {
        if (ctx.Beside(line))
            return null; // Word won't wrap a shaded paragraph around a picture
        var box = line.Box;
        return ctx.Page.Fills
            .Where(f => f.Box.Width >= 0.5 * ctx.Area.Width
                        || f.Box.Height >= 1.8 * line.Size && f.Box.Left <= line.Left - 3 && f.Box.Right >= line.Right + 3)
            .Where(f => f.Box.Inflate(1).OverlapArea(box) >= 0.9 * box.Area)
            .MinBy(f => f.Box.Area);
    }

    /// <summary>A vertical bar just left of the line (a quote or note marked with an edge line).</summary>
    static Rule? BarOf(PageContext ctx, TLine line)
    {
        if (ctx.Beside(line))
            return null;
        var y = line.Baseline + 0.3 * line.Size;
        return ctx.Page.Rules
            .Where(r => !r.Horizontal && r.Box.Bottom <= y && r.Box.Top >= y && r.Box.Right <= line.Left - 1
                        && line.Left - r.Box.Right <= Math.Max(31, 3 * line.Size))
            .MaxBy(r => r.Box.Right);
    }

    /// <summary>
    /// Joins lines into paragraphs. <paramref name="area"/> is the column the text sits in (page margins or a table
    /// cell); <paramref name="alignArea"/> is what centered or right-aligned text lines up with.
    /// </summary>
    List<Block> BuildParagraphs(PageContext ctx, List<TLine> lines, Box area, Box alignArea, bool shading, string? background)
    {
        var blocks = new List<Block>();
        if (lines.Count == 0)
            return blocks;
        lines = lines.OrderByDescending(l => l.Baseline).ToList();
        var textRight = lines.Max(ctx.Right);

        var groups = new List<List<TLine>>();
        foreach (var line in lines)
        {
            if (groups.Count > 0 && Continues(ctx, groups[^1], line, textRight, shading))
                groups[^1].Add(line);
            else
                groups.Add([line]);
        }

        var fills = new List<Fill?>();
        foreach (var group in groups)
        {
            var fill = shading ? FillOf(ctx, group[0]) : null;
            fills.Add(fill);
            blocks.Add(MakeParagraph(ctx, group, area, alignArea, textRight, fill?.Color ?? background));
        }
        if (shading)
        {
            ApplyBoxes(ctx, blocks.Cast<Paragraph>().ToList(), fills, groups, area);
            for (var i = 0; i < groups.Count; i++)
                if (fills[i] == null && BarOf(ctx, groups[i][0]) is { } bar)
                {
                    var p = (Paragraph)blocks[i];
                    var textLeft = groups[i].Min(l => l.Left);
                    p.BorderLeft = new ParagraphBorder { Color = bar.Color, Width = bar.Thickness, Space = Math.Clamp(textLeft - bar.Box.Right, 0, 31) };
                    ctx.UsedRules.Add(bar);
                }
        }
        return blocks;
    }

    bool Continues(PageContext ctx, List<TLine> group, TLine line, double textRight, bool shading)
    {
        var prev = group[^1];
        var size = prev.Size;
        if (shading && (FillOf(ctx, prev) != FillOf(ctx, line) || BarOf(ctx, prev) != BarOf(ctx, line)))
            return false;
        var pitch = prev.Baseline - line.Baseline;
        var typical = TypicalPitch(size, BodyFont);
        if (pitch < 0.5 * size || pitch > Math.Max(1.75 * size, 1.25 * typical))
            return false;
        if (group.Count >= 2 && Math.Abs(pitch - (group[^2].Baseline - prev.Baseline)) > 0.2 * size)
            return false;
        if (Math.Abs(line.Size - size) > 0.15 * size || MarkerTextStart(line) != null)
            return false;
        if (prev.AllBold && !line.AllBold)
            return false;
        // The previous line ended early although the next line's first word would have fitted: a paragraph end.
        var firstWord = line.Words[0].X1 - line.Words[0].X0;
        if (textRight - ctx.Right(prev) > firstWord + 0.8 * size)
            return false;
        double prevLeft = ctx.Left(prev), left = ctx.Left(line);
        if (group.Count == 1)
        {
            // A numbered paragraph goes on under its text, or under its number when it has no hanging indent.
            if (MarkerTextStart(prev) is double textStart)
                return Math.Abs(left - (textStart - (prev.Left - prevLeft))) < 0.8 * size
                       || Math.Abs(left - prevLeft) < 0.3 * size;
            return left <= prevLeft + 0.5 * size && left >= prevLeft - 4 * size;
        }
        return Math.Abs(left - ctx.Left(group[1])) < 0.8 * size;
    }

    Paragraph MakeParagraph(PageContext ctx, List<TLine> group, Box area, Box alignArea, double textRight, string? background)
    {
        var first = group[0];
        var glyphs = group.SelectMany(l => l.Words).SelectMany(w => w.Glyphs).ToList();
        var size = glyphs.GroupBy(g => g.Size).MaxBy(g => g.Sum(x => x.Text.Length))!.Key;
        var font = glyphs.GroupBy(g => g.Face.Family).MaxBy(g => g.Sum(x => x.Text.Length))!.Key;
        var p = new Paragraph { FontSize = size };

        var shift = first.Left - ctx.Left(first);
        var markerStart = MarkerTextStart(first) - shift;
        var contLeft = group.Count > 1 ? group.Skip(1).Min(ctx.Left) : markerStart ?? ctx.Left(first);
        var hanging = markerStart != null && (group.Count == 1 || contLeft > ctx.Left(first) + 0.3 * size);
        var minLeft = group.Min(l => l.Left);
        var a = alignArea;
        var plain = markerStart == null && group.All(l => l.Segments.Count == 1 && !ctx.Beside(l));
        var centered = plain
                       && group.All(l => Math.Abs((l.Left + l.Right) / 2 - a.CenterX) <= Math.Max(0.04 * a.Width, 0.6 * size))
                       && minLeft > a.Left + Math.Max(0.06 * a.Width, 2 * size);
        var right = !centered && plain
                    && group.All(l => Math.Abs(l.Right - a.Right) <= 0.8 * size)
                    && minLeft > a.Left + 0.2 * a.Width;
        if (centered || right)
        {
            p.Align = centered ? Align.Center : Align.Right;
            p.IndentLeft = a.Left - area.Left;
            p.IndentRight = Math.Max(0, area.Right - a.Right);
        }
        else
        {
            p.IndentLeft = contLeft - area.Left;
            p.FirstLine = ctx.Left(first) - contLeft;
            if (group.Count >= 2)
            {
                var inner = group.Take(group.Count - 1).Select(ctx.Right).ToList();
                if (inner.Max() - inner.Min() <= 1.2 && inner.Min() >= textRight - 1.5 * size && group.Count >= 3)
                    p.Align = Align.Justify;
            }
        }

        // Line height: as in the PDF. "At least" where the font fits, so the text stays easy to edit.
        var (lineFactor, descent) = FontMetrics.Of(font);
        var pitch = group.Count >= 2
            ? PageReader.Median(group.Zip(group.Skip(1), (x, y) => x.Baseline - y.Baseline))
            : TypicalPitch(size, font);
        pitch = Math.Max(pitch, 0.9 * size);
        p.LineHeight = pitch;
        p.LineExact = pitch < lineFactor * size - 0.05;
        p.TopEdge = first.Baseline + pitch - descent * size;
        p.BottomEdge = p.TopEdge - group.Count * pitch;

        // Text and formatting.
        var tracking = Tracking(group);
        void Add(string text, TextStyle style)
        {
            if (p.Runs.Count > 0 && p.Runs[^1].Style == style)
                p.Runs[^1] = p.Runs[^1] with { Text = p.Runs[^1].Text + text };
            else
                p.Runs.Add(new TextRun(text, style));
        }
        for (var i = 0; i < group.Count; i++)
        {
            var line = group[i];
            if (i > 0)
            {
                var last = p.Runs[^1];
                var next = line.Words[0].Text;
                if (last.Text.Length > 1 && last.Text[^1] == '-' && char.IsLetter(last.Text[^2])
                    && next.Length > 0 && char.IsLower(next[0]))
                    p.Runs[^1] = last with { Text = last.Text[..^1] };
                else
                    Add(" ", Style(ctx, line.Words[0].Glyphs[0], line, background, tracking));
            }
            for (var j = 0; j < line.Segments.Count; j++)
            {
                var segment = line.Segments[j];
                if (j > 0)
                {
                    Add(group.Count == 1 ? "\t" : " ", Style(ctx, segment[0].Glyphs[0], line, background, tracking));
                    if (group.Count == 1)
                    {
                        var segRight = segment.Max(w => w.X1);
                        var rightTab = j == line.Segments.Count - 1 && Math.Abs(segRight - textRight) < 1
                                       && segment[0].X0 > area.CenterX;
                        p.Tabs.Add(rightTab ? (segRight - area.Left - shift, true) : (segment[0].X0 - area.Left - shift, false));
                    }
                }
                for (var k = 0; k < segment.Count; k++)
                {
                    var word = segment[k];
                    if (k > 0)
                        Add(i == 0 && j == 0 && k == 1 && hanging ? "\t" : " ",
                            Style(ctx, word.Glyphs[0], line, background, tracking));
                    foreach (var g in word.Glyphs)
                        Add(g.Text, Style(ctx, g, line, background, tracking));
                }
            }
        }
        return p;
    }

    /// <summary>
    /// Letter spacing (twips) that makes Word set the paragraph's words as wide as the PDF does. Without it a line
    /// that is a little wider in Word (spacing the PDF added, a size rounded to Word's half points, a substitute
    /// font) pushes its last word to the next line, and the paragraph, and everything after it, grows.
    /// </summary>
    static int Tracking(List<TLine> group)
    {
        double diff = 0, gaps = 0;
        foreach (var word in group.SelectMany(l => l.Words))
        {
            var g0 = word.Glyphs[0];
            var text = word.Text;
            if (word.Glyphs.Count < 2 || g0.Superscript || g0.Subscript
                || word.Glyphs.Any(g => g.Face != g0.Face || g.Size != g0.Size))
                continue;
            if (TextWidth.Of(g0.Face, g0.Size, text) is not double width)
                continue;
            diff += word.X1 - word.X0 - width;
            gaps += text.Length - 1;
        }
        if (gaps < 8)
            return 0;
        var size = group[0].Size;
        var perLetter = Math.Clamp(diff / gaps, -0.05 * size, 0.05 * size);
        return (int)Math.Round(perLetter * 20);
    }

    TextStyle Style(PageContext ctx, Glyph g, TLine line, string? background, int tracking)
    {
        var page = ctx.Page;
        double x = (g.X0 + g.X1) / 2, y = g.Baseline + 0.3 * g.Size;
        var size = g.Superscript || g.Subscript ? Math.Min(line.Size, Math.Round(g.Size / 0.65 * 2) / 2) : g.Size;

        string? shade = null;
        var inline = page.Fills
            .Where(f => f.Box.Height <= 2.4 * g.Size && f.Box.Width <= 0.6 * page.Width && f.Box.Contains(x, y))
            .MinBy(f => f.Box.Area);
        if (inline != null && inline.Color != background)
        {
            shade = inline.Color;
            ctx.UsedFills.Add(inline);
        }

        var underline = false;
        foreach (var rule in page.Rules)
            if (rule.Horizontal && rule.Thickness <= 1.6 && rule.Box.Left <= x && rule.Box.Right >= x
                && rule.Box.Top <= g.Baseline + 0.05 * g.Size && rule.Box.Top >= g.Baseline - 0.3 * g.Size)
            {
                underline = true;
                ctx.UsedRules.Add(rule);
            }

        string? link = null;
        foreach (var (box, uri) in page.Links)
            if (box.Inflate(1).Contains(x, y))
                link = uri;

        var color = g.Color;
        var behind = shade ?? background;
        if (PageReader.Luminance(color) > 0.85 && (behind == null || PageReader.Luminance(behind) > 0.6)
            && !ctx.Behind.Any(b => b.Contains(x, y)))
            color = "000000"; // white text whose dark background didn't come along

        if (g.Superscript || g.Subscript)
            tracking = 0;
        return new TextStyle(g.Face.Family, size, g.Face.Bold, g.Face.Italic, color, shade,
                             g.Superscript, g.Subscript, link, underline, tracking);
    }

    /// <summary>Paragraphs inside a shaded box: shading, an edge bar if there is one, and padding up to the box.</summary>
    static void ApplyBoxes(PageContext ctx, List<Paragraph> paragraphs, List<Fill?> fills, List<List<TLine>> groups, Box area)
    {
        for (var start = 0; start < paragraphs.Count;)
        {
            var fill = fills[start];
            var end = start;
            while (end + 1 < paragraphs.Count && fills[end + 1] == fill)
                end++;
            if (fill != null)
            {
                var box = fill.Box;
                var bar = ctx.Page.Rules.Where(r => !r.Horizontal && r.Box.Height >= 0.6 * box.Height
                                                    && r.Box.OverlapY(box) >= 0.6 * box.Height
                                                    && (Math.Abs(r.Box.Left - box.Left) <= 2 || Math.Abs(r.Box.Right - box.Left) <= 2))
                    .MinBy(r => r.Box.Left);
                var textLeft = groups.Skip(start).Take(end - start + 1).SelectMany(g => g).Min(l => l.Left);
                var edge = bar != null ? Math.Max(bar.Box.Right, box.Left) : box.Left;
                var padLeft = Math.Clamp(textLeft - edge, 0, 31);
                var padTop = Math.Clamp(box.Top - paragraphs[start].TopEdge, 0, 31);
                var padBottom = Math.Clamp(paragraphs[end].BottomEdge - box.Bottom, 0, 31);
                for (var i = start; i <= end; i++)
                {
                    var p = paragraphs[i];
                    p.Shade = fill.Color;
                    p.IndentRight = Math.Max(0, area.Right - (box.Right - padLeft));
                    p.BorderLeft = bar != null
                        ? new ParagraphBorder { Color = bar.Color, Width = bar.Thickness, Space = padLeft }
                        : new ParagraphBorder { Visible = false, Width = 0.25, Space = padLeft };
                    p.BorderRight = new ParagraphBorder { Visible = false, Width = 0.25, Space = padLeft };
                    p.BorderTop = new ParagraphBorder { Visible = false, Width = 0.25, Space = padTop };
                    p.BorderBottom = new ParagraphBorder { Visible = false, Width = 0.25, Space = padBottom };
                }
                paragraphs[start].TopEdge = box.Top;
                paragraphs[end].BottomEdge = box.Bottom;
                ctx.UsedFills.Add(fill);
                if (bar != null)
                    ctx.UsedRules.Add(bar);
            }
            start = end + 1;
        }
    }

    // -----------------------------------------------------------------------------------------------------------
    // Tables and columns
    // -----------------------------------------------------------------------------------------------------------

    TableBlock BuildTable(PageContext ctx, Zone zone)
    {
        var lines = zone.Lines.OrderByDescending(l => l.Baseline).ToList();
        var size = zone.Size;
        var columns = zone.Columns;
        var n = columns.Count;

        // The table's shading and lines: its frames, plus anything else drawn within its text.
        var textBox = Box.Of(lines.Select(l => l.Box));
        var frameBoxes = zone.Frames.Select(f => f.Box).ToList();
        var tableBox = frameBoxes.Count > 0 ? Box.Of(frameBoxes.Append(textBox)) : textBox;
        var fills = ctx.Page.Fills.Where(f => tableBox.Inflate(2).Contains(f.Box) && f.Box.Height > 2.0 * size).ToList();
        var rules = ctx.Page.Rules.Where(r => tableBox.Inflate(2).Contains(r.Box)).ToList();

        double outerLeft = frameBoxes.Count > 0 ? Math.Min(tableBox.Left, columns[0].L) : columns[0].L - 4;
        double outerRight = frameBoxes.Count > 0 ? Math.Max(tableBox.Right, columns[^1].R) : columns[^1].R + 4;
        var padLeft = Math.Clamp(columns[0].L - outerLeft, 0, 14);
        const double padRight = 1;
        var bounds = new double[n + 1];
        bounds[0] = outerLeft;
        bounds[n] = outerRight;
        for (var k = 1; k < n; k++)
            bounds[k] = Math.Max(columns[k].L - padLeft, columns[k - 1].R + padRight + 0.5);
        var tableWidth = outerRight - outerLeft;

        // Row boundaries: lines across the table and the edges of shading across it (often drawn cell by cell).
        var separators = new List<(double Y, Rule? Rule)>();
        foreach (var level in rules.Where(r => r.Horizontal).GroupBy(r => Math.Round(r.Box.CenterY)))
            if (level.Sum(r => r.Box.Width) >= 0.3 * tableWidth)
                separators.Add((level.Average(r => r.Box.CenterY), level.MaxBy(r => r.Box.Width)));
        foreach (var level in fills.GroupBy(f => (Math.Round(f.Box.Top), Math.Round(f.Box.Bottom))))
            if (level.Sum(f => f.Box.Width) >= 0.5 * tableWidth)
            {
                separators.Add((level.First().Box.Top, null));
                separators.Add((level.First().Box.Bottom, null));
            }
        separators = separators.OrderByDescending(s => s.Y).ThenBy(s => s.Rule == null)
            .Aggregate(new List<(double Y, Rule? Rule)>(), (list, s) =>
            {
                if (list.Count == 0 || list[^1].Y - s.Y > 2)
                    list.Add(s);
                return list;
            });
        var delimited = separators.Count >= 3;

        var grouped = lines.GroupBy(l => separators.Count(s => s.Y > (l.CoreTop + l.CoreBottom) / 2)).ToList();
        var groups = grouped.Select(g => g.ToList()).ToList();
        // Lines between two separators are one row (cells that wrap), unless a wider gap says otherwise.
        var bounded = grouped.Select(g => g.Key > 0 && g.Key < separators.Count).ToList();
        var pitches = groups.SelectMany(g => g.Zip(g.Skip(1), (x, y) => x.Baseline - y.Baseline)).Where(p => p > 0).ToList();
        var tight = pitches.Count > 0 ? pitches.Min() : 1.2 * size;
        var padded = pitches.Any(p => p > tight * 1.3 + 0.5);
        var rows = new List<List<TLine>>();
        for (var gi = 0; gi < groups.Count; gi++)
        {
            var group = groups[gi];
            rows.Add([group[0]]);
            for (var i = 1; i < group.Count; i++)
            {
                var pitch = group[i - 1].Baseline - group[i].Baseline;
                if (pitch > tight * 1.3 + 0.5 || !delimited && !padded && !bounded[gi])
                    rows.Add([]);
                rows[^1].Add(group[i]);
            }
        }

        // Row edges: a separator between two rows when there is one, else halfway.
        var tops = new double[rows.Count];
        var bottoms = new double[rows.Count];
        for (var r = 0; r < rows.Count; r++)
        {
            double textTop = rows[r].Max(l => l.Box.Top), textBottom = rows[r].Min(l => l.Box.Bottom);
            var above = separators.Where(s => s.Y >= textTop - 1 && s.Y <= textTop + 2.5 * size).Select(s => (double?)s.Y).LastOrDefault();
            var below = separators.Where(s => s.Y <= textBottom + 1 && s.Y >= textBottom - 2.5 * size).Select(s => (double?)s.Y).FirstOrDefault();
            tops[r] = above ?? textTop + 0.25 * size;
            bottoms[r] = below ?? textBottom - 0.25 * size;
        }
        for (var r = 1; r < rows.Count; r++)
            if (bottoms[r - 1] < tops[r] || separators.All(s => Math.Abs(s.Y - bottoms[r - 1]) > 0.5))
            {
                var mid = (rows[r - 1].Min(l => l.Box.Bottom) + rows[r].Max(l => l.Box.Top)) / 2;
                if (separators.Any(s => Math.Abs(s.Y - bottoms[r - 1]) <= 0.5))
                    mid = bottoms[r - 1];
                bottoms[r - 1] = tops[r] = mid;
            }
            else
                tops[r] = bottoms[r - 1];

        var table = new TableBlock
        {
            Indent = outerLeft - ctx.Area.Left, PadLeft = padLeft, PadRight = padRight,
            TopEdge = tops[0], BottomEdge = bottoms[^1],
        };
        for (var k = 0; k < n; k++)
            table.Columns.Add(bounds[k + 1] - bounds[k]);

        for (var r = 0; r < rows.Count; r++)
        {
            var row = new TableRow { Height = Math.Max(0, tops[r] - bottoms[r]) };
            var cellLines = Enumerable.Range(0, n).Select(_ => new List<TLine>()).ToArray();
            var spans = Enumerable.Repeat(1, n).ToArray();
            foreach (var line in rows[r])
                foreach (var segment in line.Segments)
                {
                    double left = segment[0].X0, right = segment.Max(w => w.X1);
                    var c = 0;
                    while (c + 1 < n && bounds[c + 1] <= left + 0.5)
                        c++;
                    var span = 1 + Enumerable.Range(c + 1, n - c - 1).Count(k => bounds[k] < right - 1);
                    cellLines[c].Add(line.Part(segment));
                    spans[c] = Math.Max(spans[c], span);
                }
            for (var c = 0; c < n; c++)
            {
                if (spans[c] > 1)
                    for (var k = c + 1; k < c + spans[c]; k++)
                        if (cellLines[k].Count > 0)
                        {
                            spans[c] = k - c;
                            break;
                        }
            }

            for (var c = 0; c < n;)
            {
                var cell = new TableCell { Column = c, Span = spans[c] };
                var cellBox = new Box(bounds[c], bottoms[r], bounds[c + cell.Span], tops[r]);
                var fill = fills.Where(f => f.Box.Inflate(1).Contains(cellBox.CenterX, cellBox.CenterY)
                                            && f.Box.OverlapArea(cellBox) >= 0.75 * cellBox.Area).MinBy(f => f.Box.Area);
                if (fill != null)
                {
                    cell.Fill = fill.Color;
                    ctx.UsedFills.Add(fill);
                }
                foreach (var rule in rules)
                {
                    if (rule.Horizontal && rule.Box.OverlapX(cellBox) >= 0.5 * cellBox.Width)
                    {
                        if (Math.Abs(rule.Box.CenterY - bottoms[r]) <= 2.5)
                            cell.Bottom = Border(rule, ctx);
                        else if (Math.Abs(rule.Box.CenterY - tops[r]) <= 2.5)
                            cell.Top = Border(rule, ctx);
                    }
                    else if (!rule.Horizontal && rule.Box.OverlapY(cellBox) >= 0.5 * cellBox.Height)
                    {
                        if (Math.Abs(rule.Box.CenterX - cellBox.Left) <= 3)
                            cell.Left = Border(rule, ctx);
                        else if (Math.Abs(rule.Box.CenterX - cellBox.Right) <= 3)
                            cell.Right = Border(rule, ctx);
                    }
                }

                var contentArea = new Box(cellBox.Left + padLeft, cellBox.Bottom, cellBox.Right - padRight, cellBox.Top);
                var alignArea = new Box(columns[c].L, cellBox.Bottom, columns[c + cell.Span - 1].R, cellBox.Top);
                var blocks = BuildParagraphs(ctx, cellLines[c], contentArea, alignArea, false, cell.Fill);
                foreach (var image in ctx.Page.Images.Where(i => !ctx.UsedImages.Contains(i) && cellBox.Contains(i.Box.CenterX, i.Box.CenterY)))
                {
                    blocks.Add(ImageFor(image, contentArea));
                    ctx.UsedImages.Add(image);
                }
                cell.Content.AddRange(Space(blocks.OrderByDescending(b => b.TopEdge).ToList(), tops[r]));
                row.Cells.Add(cell);
                for (var k = c + 1; k < c + cell.Span; k++)
                    row.Cells.Add(new TableCell { Column = k, MergedAway = true });
                c += cell.Span;
            }
            row.Header = r == 0 && rows.Count > 2 && row.Cells.Any(cell => cell.Fill != null)
                         && rows[0].All(l => l.AllBold);
            table.Rows.Add(row);
        }
        return table;
    }

    static ParagraphBorder Border(Rule rule, PageContext ctx)
    {
        ctx.UsedRules.Add(rule);
        return new ParagraphBorder { Color = rule.Color, Width = rule.Thickness };
    }

    /// <summary>Text set in side-by-side columns: a borderless one-row table, one cell per column.</summary>
    TableBlock BuildColumns(PageContext ctx, Zone zone)
    {
        var columns = zone.Columns;
        var lines = zone.Lines.ToList();
        var n = columns.Count;
        var bounds = columns.Select(c => c.L).Append(columns[^1].R + 2).ToArray();
        var padRight = Math.Max(2, Enumerable.Range(1, n - 1).Min(k => columns[k].L - columns[k - 1].R) - 2);
        var cells = new List<(TableCell Cell, List<Block> Blocks)>();
        for (var c = 0; c < n; c++)
        {
            var (left, right) = columns[c];
            var parts = lines.Select(l => l.Part(l.Words.Where(w => (w.X0 + w.X1) / 2 >= left - 1 && (w.X0 + w.X1) / 2 <= right + 1)))
                .Where(p => p.Words.Count > 0).ToList();
            foreach (var part in parts)
            {
                // Lines of different columns that nearly line up were read as one: each has its own height.
                part.Baseline = PageReader.Median(part.Words.Select(w => w.Baseline));
                // Rebuild the segments: a column's line may still have wide gaps (a tab stop) of its own.
                var words = part.Words.ToList();
                part.Segments.Clear();
                var segment = new List<TWord> { words[0] };
                for (var i = 1; i < words.Count; i++)
                {
                    if (words[i].X0 - words[i - 1].X1 > 1.1 * part.Size)
                    {
                        part.Segments.Add(segment);
                        segment = [];
                    }
                    segment.Add(words[i]);
                }
                part.Segments.Add(segment);
            }
            var area = new Box(left, 0, (c + 1 < n ? bounds[c + 1] : bounds[n]) - (c + 1 < n ? padRight : 0), ctx.Page.Height);
            cells.Add((new TableCell { Column = c }, BuildParagraphs(ctx, parts, area, new Box(left, 0, right, ctx.Page.Height), true, null)));
        }
        var top = cells.SelectMany(c => c.Blocks).Max(b => b.TopEdge);
        var bottom = cells.SelectMany(c => c.Blocks).Min(b => b.BottomEdge);
        var table = new TableBlock { Indent = bounds[0] - ctx.Area.Left, PadLeft = 0, PadRight = padRight, TopEdge = top, BottomEdge = bottom };
        for (var k = 0; k < n; k++)
            table.Columns.Add(bounds[k + 1] - bounds[k] + (k + 1 < n ? 0 : padRight));
        var row = new TableRow();
        foreach (var (cell, blocks) in cells)
        {
            cell.Content.AddRange(Space(blocks, top));
            row.Cells.Add(cell);
        }
        table.Rows.Add(row);
        return table;
    }

    // -----------------------------------------------------------------------------------------------------------
    // Spacing and headings
    // -----------------------------------------------------------------------------------------------------------

    /// <summary>
    /// Sets each block's space before so it lands where it was in the PDF. Word has no space-before for tables, so
    /// the gap goes after the previous paragraph, or into a thin spacer paragraph.
    /// </summary>
    static List<Block> Space(List<Block> blocks, double top)
    {
        var result = new List<Block>();
        var previous = top;
        var floats = blocks.OfType<Paragraph>().SelectMany(p => p.Anchors).Where(a => a.Placement == Placement.Wrapped).ToList();
        foreach (var block in blocks)
        {
            var gap = Math.Max(0, previous - block.TopEdge);
            if (block is TableBlock)
            {
                if (result.LastOrDefault() is Paragraph p && gap > 0.5)
                    p.SpaceAfter += gap;
                else if (gap > 0.5 || result.LastOrDefault() is TableBlock)
                    result.Add(Paragraph.Spacer(Math.Max(1, gap)));
            }
            else if (block is Paragraph { BorderTop: not null } or Paragraph { BorderBottom: not null }
                         or Paragraph { BorderLeft: not null } or Paragraph { Shade: not null }
                     && gap > 2 && result.Count > 0
                     && floats.Any(f => f.BottomEdge < previous + 1 && f.BottomEdge > block.TopEdge - 2))
            {
                // Word narrows a paragraph beside a picture from where its space before starts, and a border or
                // shading would show that. Below a picture, an empty paragraph takes the space instead.
                result.Add(Paragraph.Spacer(gap));
            }
            else
                block.SpaceBefore = gap;
            result.Add(block);
            previous = Math.Min(previous, block.BottomEdge);
        }
        return result;
    }

    /// <summary>Marks headings (larger or bold short lines) so they show in Word's navigation pane.</summary>
    void AssignOutlineLevels(List<PageLayout> layouts)
    {
        var candidates = layouts.SelectMany(l => l.Blocks).OfType<Paragraph>()
            .Where(p => !p.IsEmpty && p.Shade == null)
            .Select(p => (Paragraph: p, Size: p.Runs.Max(r => r.Style.Size), Text: string.Concat(p.Runs.Select(r => r.Text)).Trim()))
            .Where(c => c.Text.Length is >= 2 and <= 150 && c.Size >= 1.15 * BodySize
                        && (c.Paragraph.Runs.All(r => r.Style.Bold || string.IsNullOrWhiteSpace(r.Text)) || c.Size >= 1.4 * BodySize))
            .ToList();
        var levels = candidates.Select(c => Math.Round(c.Size)).Distinct().OrderByDescending(s => s).Take(3).ToList();
        foreach (var (paragraph, size, _) in candidates)
        {
            var level = levels.IndexOf(Math.Round(size));
            if (level >= 0)
                paragraph.OutlineLevel = level;
        }
    }
}
