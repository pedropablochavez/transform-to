using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace TransformTo;

/// <summary>Writes the page model built by <see cref="PdfToWord"/> as a .docx (plain WordprocessingML, no Office needed).</summary>
sealed class PdfDocxWriter
{
    public double MarginLeft = 72, MarginRight = 72, MarginTop = 72, MarginBottom = 72;
    public string DefaultFont = "Calibri";
    public double DefaultSize = 11;

    readonly List<(string Id, string Target, bool External)> relationships = [];
    readonly List<(string Name, byte[] Data)> media = [];
    int drawingId;

    public void Write(string path, IReadOnlyList<PageLayout> pages)
    {
        var body = new StringBuilder();
        for (var i = 0; i < pages.Count; i++)
        {
            var page = pages[i];
            var blocks = page.Blocks.ToList();
            if (blocks.Count == 0)
                blocks.Add(Paragraph.Spacer(1));
            if (i > 0)
            {
                // A new page starts with a page break, unless a new section (different page size) already starts it.
                // Word drops the space before a paragraph at the top of a page, so that space becomes a spacer line.
                var sameSize = SameSize(pages[i - 1], page);
                if (blocks[0] is not TableBlock && blocks[0].SpaceBefore < 0.5)
                    blocks[0].PageBreakBefore = sameSize;
                else
                {
                    var spacer = Paragraph.Spacer(Math.Max(1, blocks[0] is TableBlock ? 1 : blocks[0].SpaceBefore));
                    spacer.PageBreakBefore = sameSize;
                    blocks[0].SpaceBefore = 0;
                    blocks.Insert(0, spacer);
                }
            }

            var nextDiffers = i + 1 < pages.Count && !SameSize(page, pages[i + 1]);
            if (nextDiffers && blocks[^1] is not Paragraph)
                blocks.Add(Paragraph.Spacer(1));
            for (var b = 0; b < blocks.Count; b++)
            {
                var sectionEnd = nextDiffers && b == blocks.Count - 1 ? page : null;
                WriteBlock(body, blocks[b], sectionEnd);
            }
        }
        body.Append(SectionProperties(pages.Count > 0 ? pages[^1] : new PageLayout { Width = 612, Height = 792 }));

        if (File.Exists(path))
            File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        Add(zip, "[Content_Types].xml", ContentTypes());
        Add(zip, "_rels/.rels",
            Xml("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                "</Relationships>"));
        Add(zip, "word/document.xml", Xml(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
            "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
            "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
            "<w:body>" + body + "</w:body></w:document>"));
        Add(zip, "word/styles.xml", Styles());
        Add(zip, "word/settings.xml", Xml(
            "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:defaultTabStop w:val=\"720\"/><w:characterSpacingControl w:val=\"doNotCompress\"/>" +
            "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat>" +
            "</w:settings>"));
        var rels = new StringBuilder(
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
            "<Relationship Id=\"rIdSettings\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings\" Target=\"settings.xml\"/>");
        foreach (var (id, target, external) in relationships)
            rels.Append(external
                ? $"<Relationship Id=\"{id}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"{Escape(target)}\" TargetMode=\"External\"/>"
                : $"<Relationship Id=\"{id}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"{target}\"/>");
        rels.Append("</Relationships>");
        Add(zip, "word/_rels/document.xml.rels", Xml(rels.ToString()));
        foreach (var (name, data) in media)
        {
            using var stream = zip.CreateEntry("word/media/" + name, CompressionLevel.Fastest).Open();
            stream.Write(data);
        }
    }

    static bool SameSize(PageLayout a, PageLayout b) =>
        Math.Abs(a.Width - b.Width) < 1 && Math.Abs(a.Height - b.Height) < 1;

    void WriteBlock(StringBuilder sb, Block block, PageLayout? sectionEnd)
    {
        switch (block)
        {
            case Paragraph p: WriteParagraph(sb, p, sectionEnd); break;
            case ImageBlock img: WriteImage(sb, img, sectionEnd); break;
            case TableBlock t: WriteTable(sb, t); break;
        }
    }

    void WriteParagraph(StringBuilder sb, Paragraph p, PageLayout? sectionEnd)
    {
        sb.Append("<w:p><w:pPr>");
        if (p.PageBreakBefore)
            sb.Append("<w:pageBreakBefore/>");
        if (p.BorderTop != null || p.BorderBottom != null || p.BorderLeft != null || p.BorderRight != null)
        {
            sb.Append("<w:pBdr>");
            Border(sb, "top", p.BorderTop, p.Shade);
            Border(sb, "left", p.BorderLeft, p.Shade);
            Border(sb, "bottom", p.BorderBottom, p.Shade);
            Border(sb, "right", p.BorderRight, p.Shade);
            sb.Append("</w:pBdr>");
        }
        if (p.Shade != null)
            sb.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{p.Shade}\"/>");
        if (p.Tabs.Count > 0)
        {
            sb.Append("<w:tabs>");
            foreach (var (pos, right) in p.Tabs.OrderBy(t => t.Pos))
                sb.Append($"<w:tab w:val=\"{(right ? "right" : "left")}\" w:pos=\"{Tw(pos)}\"/>");
            sb.Append("</w:tabs>");
        }
        sb.Append($"<w:spacing w:before=\"{Tw(p.SpaceBefore)}\" w:after=\"{Tw(p.SpaceAfter)}\"");
        if (p.LineHeight > 0)
            sb.Append($" w:line=\"{Math.Max(1, Tw(p.LineHeight))}\" w:lineRule=\"{(p.LineExact ? "exact" : "atLeast")}\"");
        else
            sb.Append(" w:line=\"240\" w:lineRule=\"auto\"");
        sb.Append("/>");
        sb.Append($"<w:ind w:left=\"{Tw(p.IndentLeft)}\" w:right=\"{Tw(p.IndentRight)}\"");
        if (p.FirstLine < -0.05)
            sb.Append($" w:hanging=\"{Tw(-p.FirstLine)}\"");
        else if (p.FirstLine > 0.05)
            sb.Append($" w:firstLine=\"{Tw(p.FirstLine)}\"");
        sb.Append("/>");
        sb.Append($"<w:jc w:val=\"{p.Align switch { Align.Center => "center", Align.Right => "right", Align.Justify => "both", _ => "left" }}\"/>");
        if (p.OutlineLevel >= 0)
            sb.Append($"<w:outlineLvl w:val=\"{p.OutlineLevel}\"/>");
        sb.Append($"<w:rPr><w:sz w:val=\"{HalfPoints(p.FontSize)}\"/><w:szCs w:val=\"{HalfPoints(p.FontSize)}\"/></w:rPr>");
        if (sectionEnd != null)
            sb.Append(SectionProperties(sectionEnd));
        sb.Append("</w:pPr>");
        foreach (var anchor in p.Anchors)
            WriteAnchor(sb, anchor);

        string? link = null;
        foreach (var run in p.Runs)
        {
            if (run.Style.Link != link)
            {
                if (link != null)
                    sb.Append("</w:hyperlink>");
                link = run.Style.Link;
                if (link != null)
                    sb.Append($"<w:hyperlink r:id=\"{AddRelationship(link, true)}\">");
            }
            WriteRun(sb, run);
        }
        if (link != null)
            sb.Append("</w:hyperlink>");
        sb.Append("</w:p>");
    }

    void Border(StringBuilder sb, string side, ParagraphBorder? b, string? shade)
    {
        if (b == null)
            return;
        var color = b.Visible ? b.Color : shade ?? "FFFFFF";
        sb.Append($"<w:{side} w:val=\"single\" w:sz=\"{BorderSize(b.Width)}\" w:space=\"{Math.Clamp((int)Math.Round(b.Space), 0, 31)}\" w:color=\"{color}\"/>");
    }

    static int BorderSize(double points) => Math.Clamp((int)Math.Round(points * 8), 2, 96);

    void WriteRun(StringBuilder sb, TextRun run)
    {
        var s = run.Style;
        sb.Append("<w:r><w:rPr>");
        if (!string.Equals(s.Font, DefaultFont, StringComparison.OrdinalIgnoreCase))
        {
            var f = Escape(s.Font);
            sb.Append($"<w:rFonts w:ascii=\"{f}\" w:hAnsi=\"{f}\" w:cs=\"{f}\" w:eastAsia=\"{f}\"/>");
        }
        if (s.Bold)
            sb.Append("<w:b/><w:bCs/>");
        if (s.Italic)
            sb.Append("<w:i/><w:iCs/>");
        if (s.Color != "000000")
            sb.Append($"<w:color w:val=\"{s.Color}\"/>");
        if (s.Tracking != 0)
            sb.Append($"<w:spacing w:val=\"{s.Tracking}\"/>");
        sb.Append($"<w:sz w:val=\"{HalfPoints(s.Size)}\"/><w:szCs w:val=\"{HalfPoints(s.Size)}\"/>");
        if (s.Underline)
            sb.Append("<w:u w:val=\"single\"/>");
        if (s.Shade != null)
            sb.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{s.Shade}\"/>");
        if (s.Superscript)
            sb.Append("<w:vertAlign w:val=\"superscript\"/>");
        else if (s.Subscript)
            sb.Append("<w:vertAlign w:val=\"subscript\"/>");
        sb.Append("</w:rPr>");
        var parts = run.Text.Split('\t');
        for (var i = 0; i < parts.Length; i++)
        {
            if (i > 0)
                sb.Append("<w:tab/>");
            if (parts[i].Length > 0)
                sb.Append($"<w:t xml:space=\"preserve\">{Escape(parts[i])}</w:t>");
        }
        sb.Append("</w:r>");
    }

    (int Id, string Graphic) Picture(ImageBlock img)
    {
        var name = $"image{media.Count + 1}.{(img.Jpeg ? "jpeg" : "png")}";
        media.Add((name, img.Data));
        var rid = AddRelationship("media/" + name, false);
        var id = ++drawingId;
        long cx = Emu(img.Width), cy = Emu(img.Height);
        return (id, $"<wp:docPr id=\"{id}\" name=\"Picture {id}\"/>" +
                    "<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
                    "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
                    $"<pic:nvPicPr><pic:cNvPr id=\"{id}\" name=\"{name}\"/><pic:cNvPicPr/></pic:nvPicPr>" +
                    $"<pic:blipFill><a:blip r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                    $"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>" +
                    "</pic:pic></a:graphicData></a:graphic>");
    }

    void WriteAnchor(StringBuilder sb, ImageBlock img)
    {
        var (id, graphic) = Picture(img);
        var behind = img.Placement == Placement.BehindText;
        sb.Append("<w:r><w:drawing>");
        sb.Append($"<wp:anchor distT=\"0\" distB=\"0\" distL=\"{Emu(img.WrapLeft)}\" distR=\"{Emu(img.WrapRight)}\" simplePos=\"0\" " +
                  $"relativeHeight=\"{251658240 + id}\" behindDoc=\"{(behind ? 1 : 0)}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">");
        sb.Append("<wp:simplePos x=\"0\" y=\"0\"/>");
        sb.Append($"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emu(img.X)}</wp:posOffset></wp:positionH>");
        sb.Append($"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emu(img.Y)}</wp:posOffset></wp:positionV>");
        sb.Append($"<wp:extent cx=\"{Emu(img.Width)}\" cy=\"{Emu(img.Height)}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>");
        sb.Append(behind ? "<wp:wrapNone/>" : "<wp:wrapSquare wrapText=\"bothSides\"/>");
        sb.Append(graphic);
        sb.Append("</wp:anchor></w:drawing></w:r>");
    }

    void WriteImage(StringBuilder sb, ImageBlock img, PageLayout? sectionEnd)
    {
        var (id, graphic) = Picture(img);
        long cx = Emu(img.Width), cy = Emu(img.Height);
        sb.Append("<w:p><w:pPr>");
        if (img.PageBreakBefore)
            sb.Append("<w:pageBreakBefore/>");
        sb.Append($"<w:spacing w:before=\"{Tw(img.SpaceBefore)}\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>");
        sb.Append($"<w:ind w:left=\"{Tw(img.IndentLeft)}\"/>");
        sb.Append($"<w:jc w:val=\"{img.Align switch { Align.Center => "center", Align.Right => "right", _ => "left" }}\"/>");
        sb.Append("<w:rPr><w:sz w:val=\"2\"/><w:szCs w:val=\"2\"/></w:rPr>");
        if (sectionEnd != null)
            sb.Append(SectionProperties(sectionEnd));
        sb.Append("</w:pPr><w:r><w:rPr><w:sz w:val=\"2\"/></w:rPr><w:drawing>");
        sb.Append($"<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/>");
        sb.Append(graphic);
        sb.Append("</wp:inline></w:drawing></w:r></w:p>");
    }

    void WriteTable(StringBuilder sb, TableBlock t)
    {
        var total = t.Columns.Sum(Tw);
        sb.Append("<w:tbl><w:tblPr>");
        sb.Append($"<w:tblW w:w=\"{total}\" w:type=\"dxa\"/>");
        sb.Append($"<w:tblInd w:w=\"{Tw(t.Indent)}\" w:type=\"dxa\"/>");
        sb.Append("<w:tblBorders><w:top w:val=\"nil\"/><w:left w:val=\"nil\"/><w:bottom w:val=\"nil\"/><w:right w:val=\"nil\"/>" +
                  "<w:insideH w:val=\"nil\"/><w:insideV w:val=\"nil\"/></w:tblBorders>");
        sb.Append("<w:tblLayout w:type=\"fixed\"/>");
        sb.Append($"<w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"{Tw(t.PadLeft)}\" w:type=\"dxa\"/>" +
                  $"<w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"{Tw(t.PadRight)}\" w:type=\"dxa\"/></w:tblCellMar>");
        sb.Append("<w:tblLook w:val=\"0000\" w:firstRow=\"0\" w:lastRow=\"0\" w:firstColumn=\"0\" w:lastColumn=\"0\" w:noHBand=\"1\" w:noVBand=\"1\"/>");
        sb.Append("</w:tblPr><w:tblGrid>");
        foreach (var w in t.Columns)
            sb.Append($"<w:gridCol w:w=\"{Tw(w)}\"/>");
        sb.Append("</w:tblGrid>");
        foreach (var row in t.Rows)
        {
            sb.Append("<w:tr><w:trPr>");
            if (row.Height > 0)
                sb.Append($"<w:trHeight w:val=\"{Tw(row.Height)}\" w:hRule=\"atLeast\"/>");
            if (row.Header)
                sb.Append("<w:tblHeader/>");
            sb.Append("</w:trPr>");
            foreach (var cell in row.Cells.Where(c => !c.MergedAway))
            {
                var width = t.Columns.Skip(cell.Column).Take(cell.Span).Sum(Tw);
                sb.Append($"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/>");
                if (cell.Span > 1)
                    sb.Append($"<w:gridSpan w:val=\"{cell.Span}\"/>");
                if (cell.Top != null || cell.Bottom != null || cell.Left != null || cell.Right != null)
                {
                    sb.Append("<w:tcBorders>");
                    CellBorder(sb, "top", cell.Top);
                    CellBorder(sb, "left", cell.Left);
                    CellBorder(sb, "bottom", cell.Bottom);
                    CellBorder(sb, "right", cell.Right);
                    sb.Append("</w:tcBorders>");
                }
                if (cell.Fill != null)
                    sb.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{cell.Fill}\"/>");
                sb.Append("</w:tcPr>");
                var content = cell.Content.Count == 0 || cell.Content[^1] is TableBlock
                    ? cell.Content.Append(Paragraph.Spacer(1)).ToList()
                    : cell.Content;
                foreach (var block in content)
                    WriteBlock(sb, block, null);
                sb.Append("</w:tc>");
            }
            sb.Append("</w:tr>");
        }
        sb.Append("</w:tbl>");
    }

    static void CellBorder(StringBuilder sb, string side, ParagraphBorder? b)
    {
        if (b != null)
            sb.Append($"<w:{side} w:val=\"single\" w:sz=\"{BorderSize(b.Width)}\" w:space=\"0\" w:color=\"{b.Color}\"/>");
    }

    string SectionProperties(PageLayout page)
    {
        var landscape = page.Width > page.Height ? " w:orient=\"landscape\"" : "";
        return $"<w:sectPr><w:pgSz w:w=\"{Tw(page.Width)}\" w:h=\"{Tw(page.Height)}\"{landscape}/>" +
               $"<w:pgMar w:top=\"{Tw(MarginTop)}\" w:right=\"{Tw(MarginRight)}\" w:bottom=\"{Tw(MarginBottom)}\" " +
               $"w:left=\"{Tw(MarginLeft)}\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/><w:cols w:space=\"720\"/></w:sectPr>";
    }

    string AddRelationship(string target, bool external)
    {
        var existing = relationships.FirstOrDefault(r => r.Target == target && r.External == external);
        if (existing.Id != null)
            return existing.Id;
        var id = $"rId{relationships.Count + 1}";
        relationships.Add((id, target, external));
        return id;
    }

    string ContentTypes() => Xml(
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
        "<Default Extension=\"png\" ContentType=\"image/png\"/>" +
        "<Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>" +
        "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
        "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
        "<Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>" +
        "</Types>");

    string Styles()
    {
        var f = Escape(DefaultFont);
        return Xml(
            "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:docDefaults><w:rPrDefault><w:rPr>" +
            $"<w:rFonts w:ascii=\"{f}\" w:hAnsi=\"{f}\" w:cs=\"{f}\" w:eastAsia=\"{f}\"/>" +
            $"<w:sz w:val=\"{HalfPoints(DefaultSize)}\"/><w:szCs w:val=\"{HalfPoints(DefaultSize)}\"/>" +
            "<w:lang w:val=\"es-ES\" w:eastAsia=\"en-US\" w:bidi=\"ar-SA\"/>" +
            "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>" +
            "<w:style w:type=\"character\" w:default=\"1\" w:styleId=\"DefaultParagraphFont\"><w:name w:val=\"Default Paragraph Font\"/><w:uiPriority w:val=\"1\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>" +
            "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/>" +
            "<w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>" +
            "</w:styles>");
    }

    static string Xml(string body) => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + body;

    static void Add(ZipArchive zip, string name, string content)
    {
        using var writer = new StreamWriter(zip.CreateEntry(name, CompressionLevel.Optimal).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    static int Tw(double points) => (int)Math.Round(points * 20);
    static long Emu(double points) => (long)Math.Round(points * 12700);
    static string HalfPoints(double size) => Math.Max(2, (int)Math.Round(size * 2)).ToString(CultureInfo.InvariantCulture);

    static string Escape(string text)
    {
        var sb = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                sb.Append(c).Append(text[++i]);
                continue;
            }
            if (char.IsSurrogate(c) || c < 0x20 && c != '\t' || c is '￾' or '￿')
                continue; // not allowed in XML
            sb.Append(c switch { '&' => "&amp;", '<' => "&lt;", '>' => "&gt;", '"' => "&quot;", _ => c.ToString() });
        }
        return sb.ToString();
    }
}
