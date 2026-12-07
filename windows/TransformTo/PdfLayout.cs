namespace TransformTo;

// The page model PdfToWord builds and PdfDocxWriter writes. Geometry is in PDF points with y growing upwards, as in
// the PDF itself; the writer turns it into Word's twips and half-points.

readonly record struct Box(double Left, double Bottom, double Right, double Top)
{
    public double Width => Right - Left;
    public double Height => Top - Bottom;
    public double CenterX => (Left + Right) / 2;
    public double CenterY => (Top + Bottom) / 2;
    public double Area => Math.Max(0, Width) * Math.Max(0, Height);

    public Box Union(Box o) =>
        new(Math.Min(Left, o.Left), Math.Min(Bottom, o.Bottom), Math.Max(Right, o.Right), Math.Max(Top, o.Top));

    public Box Inflate(double d) => new(Left - d, Bottom - d, Right + d, Top + d);

    public bool Contains(double x, double y) => x >= Left && x <= Right && y >= Bottom && y <= Top;

    public bool Contains(Box o, double tolerance = 0) =>
        o.Left >= Left - tolerance && o.Right <= Right + tolerance &&
        o.Bottom >= Bottom - tolerance && o.Top <= Top + tolerance;

    public double OverlapX(Box o) => Math.Max(0, Math.Min(Right, o.Right) - Math.Max(Left, o.Left));
    public double OverlapY(Box o) => Math.Max(0, Math.Min(Top, o.Top) - Math.Max(Bottom, o.Bottom));
    public double OverlapArea(Box o) => OverlapX(o) * OverlapY(o);

    public static Box Of(IEnumerable<Box> boxes) => boxes.Aggregate((a, b) => a.Union(b));
}

/// <summary>Character formatting of a run of text. Colors are "RRGGBB".</summary>
sealed record TextStyle(string Font, double Size, bool Bold, bool Italic, string Color, string? Shade = null,
                        bool Superscript = false, bool Subscript = false, string? Link = null, bool Underline = false,
                        int Tracking = 0);

sealed record TextRun(string Text, TextStyle Style);

enum Align { Left, Center, Right, Justify }

abstract class Block
{
    /// <summary>Where the block starts and ends on the page, as Word will lay it out (outer edges, PDF y).</summary>
    public double TopEdge, BottomEdge;
    /// <summary>Filled in by the layout pass: empty space before the block, in points.</summary>
    public double SpaceBefore;
    public bool PageBreakBefore;
}

sealed class ParagraphBorder
{
    public string Color = "000000";
    public double Width = 0.5;   // points
    public double Space;         // points between border and text
    public bool Visible = true;  // false: drawn in the shading color, only there to pad the shading
}

sealed class Paragraph : Block
{
    public readonly List<TextRun> Runs = [];
    public Align Align = Align.Left;
    public double IndentLeft, IndentRight, FirstLine;    // points; FirstLine < 0 is a hanging indent
    public double LineHeight;                            // points per line; 0 = Word's single spacing
    public bool LineExact;                               // exact (true) or at-least (false) line height
    public double SpaceAfter;
    public double FontSize = 11;                         // for the paragraph mark (empty paragraphs)
    public string? Shade;
    public ParagraphBorder? BorderTop, BorderBottom, BorderLeft, BorderRight;
    public readonly List<(double Pos, bool Right)> Tabs = [];
    public int OutlineLevel = -1;
    /// <summary>Pictures placed on the page at a fixed spot, anchored to this paragraph.</summary>
    public readonly List<ImageBlock> Anchors = [];

    public bool IsEmpty => Runs.Count == 0 || Runs.All(r => r.Text.Length == 0);

    public static Paragraph Spacer(double height) => new()
    {
        LineHeight = Math.Max(1, height), LineExact = true, FontSize = 1,
    };
}

enum Placement { Inline, Wrapped, BehindText }

sealed class ImageBlock : Block
{
    public required byte[] Data;
    public required bool Jpeg;
    public double Width, Height;   // points
    public Align Align = Align.Left;
    public double IndentLeft;
    /// <summary>Wrapped and BehindText pictures sit at (X, Y) from the page's top-left corner, outside the text flow.</summary>
    public Placement Placement;
    public double X, Y, WrapLeft, WrapRight;
}

sealed class TableCell
{
    public int Column, Span = 1;
    public readonly List<Block> Content = [];
    public string? Fill;
    public ParagraphBorder? Top, Bottom, Left, Right;
    public bool MergedAway; // covered by a gridSpan to its left
}

sealed class TableRow
{
    public double Height;          // points, at least
    public bool Header;
    public readonly List<TableCell> Cells = [];
}

sealed class TableBlock : Block
{
    public readonly List<double> Columns = [];  // widths in points
    public readonly List<TableRow> Rows = [];
    public double Indent;                       // from the content area's left edge to the table's left edge
    public double PadLeft = 5, PadRight = 5;    // cell margins
}

sealed class PageLayout
{
    public double Width, Height;
    public readonly List<Block> Blocks = [];
}
