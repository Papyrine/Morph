/// <summary>
/// Documents holding DrawingML text boxes, as the 2026-12-24 probes were built: 12pt Arial on single lines
/// with no spacing, on a Letter page with 1in margins, and what the layout makes of them.
/// </summary>
static class TextBoxProbe
{
    const string namespaces =
        """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" """;

    public const string Rectangle = """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";

    public const string Top = "<wp:wrapTopAndBottom/>";

    public const string NewPage = """<w:p><w:r><w:br w:type="page"/></w:r></w:p>""";

    /// <summary>"page n of m", the numbers as the file saved them: both wrong on every page.</summary>
    public static readonly string PageOf = Paragraph($"{Run("page ")}{Field("PAGE", "77")}{Run(" of ")}{Field("NUMPAGES", "88")}");

    public static string Run(string text, string properties = "") =>
        $"""<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";

    public static string Field(string instruction, string saved) =>
        $"""<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{Run(saved)}<w:r><w:fldChar w:fldCharType="end"/></w:r>""";

    public static string Paragraph(string runs, string properties = "") =>
        $"""<w:p><w:pPr>{properties}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>{runs}</w:p>""";

    public static string Text(string text) =>
        Paragraph(Run(text));

    public static string Table(string content, int width = 4000) =>
        $"""<w:tbl><w:tblPr><w:tblW w:w="{width}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{content}</w:tc></w:tr></w:tbl>""";

    public static string Solid(string hex) =>
        $"""<a:solidFill><a:srgbClr val="{hex}"/></a:solidFill>""";

    public static string Line(double points, string hex = "0000FF") =>
        $"""<a:ln w="{points * 12700}">{Solid(hex)}</a:ln>""";

    /// <summary>A style as Word writes one, drawing nothing but naming a colour for the shape's text.</summary>
    public static string Style(string font) =>
        $"""<wps:style><a:lnRef idx="0"><a:srgbClr val="000000"/></a:lnRef><a:fillRef idx="0"><a:srgbClr val="000000"/></a:fillRef><a:effectRef idx="0"><a:srgbClr val="000000"/></a:effectRef><a:fontRef idx="minor">{font}</a:fontRef></wps:style>""";

    /// <summary>A run holding a box, 36pt below its paragraph's top and at its left.</summary>
    public static string Box(
        string content,
        double width = 200,
        double height = 60,
        string look = "",
        string geometry = Rectangle,
        string style = "",
        string body = "<wps:bodyPr/>",
        string wrap = "<wp:wrapNone/>") =>
        $"""
         <w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
         <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>
         <wp:extent cx="{width * 12700}" cy="{height * 12700}"/>{wrap}<wp:docPr id="7" name="box"/><wp:cNvGraphicFramePr/>{Shape(content, width, height, look, geometry, style, body)}</wp:anchor></w:drawing></w:r>
         """;

    /// <summary>A run holding a box in its line.</summary>
    public static string Inline(string content, double width = 200, double height = 40) =>
        $"""<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{width * 12700}" cy="{height * 12700}"/><wp:docPr id="8" name="inline"/><wp:cNvGraphicFramePr/>{Shape(content, width, height, "", Rectangle, "", "<wps:bodyPr/>")}</wp:inline></w:drawing></w:r>""";

    static string Shape(string content, double width, double height, string look, string geometry, string style, string body) =>
        $"""<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width * 12700}" cy="{height * 12700}"/></a:xfrm>{geometry}{look}</wps:spPr>{style}<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>{body}</wps:wsp></a:graphicData></a:graphic>""";

    public static ParsedDocument Parse(string body, string? header = null)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            var reference = "";
            if (header != null)
            {
                Write(main.AddNewPart<HeaderPart>("header"), $"<w:hdr {namespaces}>{header}</w:hdr>");
                reference = """<w:headerReference w:type="default" r:id="header"/>""";
            }

            Write(
                main,
                $"""<w:document {namespaces}><w:body>{body}<w:sectPr>{reference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>""");
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    public static IReadOnlyList<LaidOutPage> Layout(string body, string? header = null)
    {
        var document = Parse(body, header);
        return new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(
                document.Elements, document.PageSettings, document.Header, document.Footer,
                document.FirstPageHeader, document.FirstPageFooter, document.EvenPageHeader, document.EvenPageFooter)
            .Pages;
    }

    /// <summary>Every line of a page, and every line of WordArt, wherever it stands on it.</summary>
    public static List<(string Text, float X, float Baseline, string? Color)> Lines(LaidOutPage page) =>
        [.. Lines(page.Items)];

    static IEnumerable<(string Text, float X, float Baseline, string? Color)> Lines(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedLine {Runs.Count: > 0} line => [(string.Concat(line.Runs.Select(_ => _.Text)), line.Runs[0].X, line.Baseline, line.Runs[0].Properties.ColorHex)],
            PlacedWordArt art => [(art.Visual.Text, art.X, art.Y, art.Visual.FillColorHex)],
            PlacedTableRow row => row.Cells.SelectMany(_ => Lines(_.Floats).Concat(Lines(_.Content))),
            PlacedRotatedGroup group => Lines(group.Items),
            PlacedClipGroup clip => Lines(clip.Items),
            PlacedScaledGroup scaled => Lines(scaled.Items),
            _ => Enumerable.Empty<(string, float, float, string?)>()
        });

    static void Write(OpenXmlPart part, string xml)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }
}
