/// <summary>
/// Documents holding DrawingML text boxes, as the 2026-12-24 probes were built: 12pt Arial on single lines
/// with no spacing, on a Letter page with 1in margins, and what the layout makes of them.
/// </summary>
static class TextBoxProbe
{
    const string namespaces =
        """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" """;

    // Fills 1 to 3: the reference's colour, a gradient from white to it, and one from it to black; lines of
    // 0.5, 1 and 1.5pt.
    const string theme =
        """
        <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="probe"><a:themeElements>
        <a:clrScheme name="probe"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="222222"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
        <a:fontScheme name="probe"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
        <a:fmtScheme name="probe"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
        <a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst>
        <a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
        <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
        <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>
        """;

    public const string Rectangle = """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";

    public const string Top = "<wp:wrapTopAndBottom/>";

    /// <summary>A fill of the picture every probe carries, of one red pixel.</summary>
    public const string Picture = """<a:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>""";

    static readonly byte[] picture = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC");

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

    /// <summary>
    /// A style as Word writes one, naming a colour for the shape's text and, by index, one of the theme's fills
    /// and one of its lines.
    /// </summary>
    public static string Style(string font, int fill = 0, int line = 0, string fillHex = "000000", string lineHex = "000000") =>
        $"""<wps:style><a:lnRef idx="{line}"><a:srgbClr val="{lineHex}"/></a:lnRef><a:fillRef idx="{fill}"><a:srgbClr val="{fillHex}"/></a:fillRef><a:effectRef idx="0"><a:srgbClr val="000000"/></a:effectRef><a:fontRef idx="minor">{font}</a:fontRef></wps:style>""";

    /// <summary>A run holding a box, 36pt below its paragraph's top and at its left.</summary>
    public static string Box(
        string? content,
        double width = 200,
        double height = 60,
        string look = "",
        string geometry = Rectangle,
        string style = "",
        string body = "<wps:bodyPr/>",
        string wrap = "<wp:wrapNone/>",
        bool behind = false,
        string turn = "") =>
        Float(Shape(content, width, height, look, geometry, style, body, turn: turn), width, height, wrap, behind);

    /// <summary>A run holding a drawing, 36pt below its paragraph's top and at its left.</summary>
    public static string Float(string drawing, double width, double height, string wrap = "<wp:wrapNone/>", bool behind = false) =>
        $"""
         <w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="5" behindDoc="{(behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1">
         <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>
         <wp:extent cx="{Emu(width)}" cy="{Emu(height)}"/>{wrap}<wp:docPr id="7" name="box"/><wp:cNvGraphicFramePr/>{Graphic(drawing)}</wp:anchor></w:drawing></w:r>
         """;

    /// <summary>A run holding a box in its line.</summary>
    public static string Inline(
        string? content,
        double width = 200,
        double height = 40,
        string look = "",
        string geometry = Rectangle,
        string style = "",
        string body = "<wps:bodyPr/>",
        string turn = "",
        (double Left, double Top, double Right, double Bottom)? edges = null) =>
        InLine(Shape(content, width, height, look, geometry, style, body, turn: turn), width, height, edges);

    /// <summary>A run holding a drawing in its line, with the room its effects take beside it.</summary>
    public static string InLine(string drawing, double width, double height, (double Left, double Top, double Right, double Bottom)? edges = null, string properties = "")
    {
        var effect = edges is var (left, top, right, bottom)
            ? $"""<wp:effectExtent l="{Emu(left)}" t="{Emu(top)}" r="{Emu(right)}" b="{Emu(bottom)}"/>"""
            : "";
        return $"""<w:r><w:rPr>{properties}</w:rPr><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{Emu(width)}" cy="{Emu(height)}"/>{effect}<wp:docPr id="8" name="inline"/><wp:cNvGraphicFramePr/>{Graphic(drawing)}</wp:inline></w:drawing></w:r>""";
    }

    /// <summary>A run holding the probe's picture in its line.</summary>
    public static string InlinePicture(double width = 40, double height = 30) =>
        InLine(PictureOf(width, height), width, height);

    /// <summary>The probe's picture as a drawing.</summary>
    public static string PictureOf(double width, double height) =>
        $"""<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{Emu(width)}" cy="{Emu(height)}"/></a:xfrm>{Rectangle}</pic:spPr></pic:pic>""";

    /// <summary>A shape, holding text where it is given some, at a place in its group.</summary>
    public static string Shape(
        string? content,
        double width,
        double height,
        string look = "",
        string geometry = Rectangle,
        string style = "",
        string body = "<wps:bodyPr/>",
        double x = 0,
        double y = 0,
        string turn = "") =>
        $"""<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm {turn}><a:off x="{Emu(x)}" y="{Emu(y)}"/><a:ext cx="{Emu(width)}" cy="{Emu(height)}"/></a:xfrm>{geometry}{look}</wps:spPr>{style}{(content == null ? "" : $"<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>")}{body}</wps:wsp>""";

    /// <summary>A group of shapes, its own space as large as it is.</summary>
    public static string Group(string shapes, double width, double height) =>
        $"""<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{Emu(width)}" cy="{Emu(height)}"/><a:chOff x="0" y="0"/><a:chExt cx="{Emu(width)}" cy="{Emu(height)}"/></a:xfrm></wpg:grpSpPr>{shapes}</wpg:wgp>""";

    static string Graphic(string drawing)
    {
        var uri = drawing[1..4] switch
        {
            "pic" => "http://schemas.openxmlformats.org/drawingml/2006/picture",
            "wpg" => "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
            _ => "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        };
        return $"""<a:graphic><a:graphicData uri="{uri}">{drawing}</a:graphicData></a:graphic>""";
    }

    static long Emu(double points) =>
        (long) Math.Round(points * 12700);

    public static ParsedDocument Parse(string body, string? header = null, int? mode = null)
    {
        using var stream = new MemoryStream(File(body, header, mode));
        return new DocumentParser().Parse(stream);
    }

    /// <summary>
    /// A Word file of <paramref name="body"/>, which has <paramref name="embedded"/> wherever it says
    /// <see cref="EmbeddedFile.Chunk"/>.
    /// </summary>
    public static byte[] File(string body, string? header = null, int? mode = null, byte[]? embedded = null)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Write(main.AddNewPart<ThemePart>(), theme);
            Store(main.AddImagePart(ImagePartType.Png, "picture"));

            if (embedded != null)
            {
                using var data = new MemoryStream(embedded);
                main.AddNewPart<AlternativeFormatImportPart>(EmbeddedFile.Docx, "chunk").FeedData(data);
            }

            if (mode != null)
            {
                Write(main.AddNewPart<DocumentSettingsPart>(), $"""<w:settings {namespaces}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>""");
            }

            var reference = "";
            if (header != null)
            {
                var part = main.AddNewPart<HeaderPart>("header");
                Write(part, $"<w:hdr {namespaces}>{header}</w:hdr>");
                Store(part.AddImagePart(ImagePartType.Png, "headerPicture"));
                reference = """<w:headerReference w:type="default" r:id="header"/>""";
            }

            Write(
                main,
                $"""<w:document {namespaces}><w:body>{body}<w:sectPr>{reference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>""");
        }

        return stream.ToArray();
    }

    public static IReadOnlyList<LaidOutPage> Layout(string body, string? header = null, int? mode = null) =>
        Layout(Parse(body, header, mode));

    public static IReadOnlyList<LaidOutPage> Layout(ParsedDocument document) =>
        new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(
                document.Elements, document.PageSettings, document.Header, document.Footer,
                document.FirstPageHeader, document.FirstPageFooter, document.EvenPageHeader, document.EvenPageFooter)
            .Pages;

    /// <summary>Every line of a page, and every line of WordArt, wherever it stands on it.</summary>
    public static List<(string Text, float X, float Baseline, string? Color)> Lines(LaidOutPage page) =>
        [.. Lines(page.Items)];

    static IEnumerable<(string Text, float X, float Baseline, string? Color)> Lines(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedLine line => line.Runs
                .Take(1)
                .Select(_ => (string.Concat(line.Runs.Select(run => run.Text)), _.X, line.Baseline, _.Properties.ColorHex))
                .Concat(Lines(Within(line))),
            PlacedWordArt art => [(art.Visual.Text, art.X, art.Y, art.Visual.FillColorHex)],
            PlacedTableRow row => row.Cells.SelectMany(_ => Lines(_.Floats).Concat(Lines(_.Content))),
            PlacedRotatedGroup group => Lines(group.Items),
            PlacedClipGroup clip => Lines(clip.Items),
            PlacedScaledGroup scaled => Lines(scaled.Items),
            _ => Enumerable.Empty<(string, float, float, string?)>()
        });

    /// <summary>
    /// Every line of a page where it is drawn: where its pen starts, and how far clockwise of the page's own it
    /// is turned, from -180 up to 180.
    /// </summary>
    public static List<(string Text, float X, float Y, float Turn)> Drawn(LaidOutPage page) =>
        [.. Drawn(page.Items)];

    static IEnumerable<(string Text, float X, float Y, float Turn)> Drawn(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedLine line => line.Runs
                .Take(1)
                .Select(_ => (string.Concat(line.Runs.Select(run => run.Text)), _.X, line.Baseline, 0f))
                .Concat(Drawn(Within(line))),
            PlacedTableRow row => row.Cells.SelectMany(_ => Drawn(_.Floats).Concat(Drawn(_.Content))),
            PlacedRotatedGroup group => Drawn(group.Items).Select(_ => Turned(_, group)),
            PlacedClipGroup clip => Drawn(clip.Items),
            _ => Enumerable.Empty<(string, float, float, float)>()
        });

    static (string Text, float X, float Y, float Turn) Turned((string Text, float X, float Y, float Turn) line, PlacedRotatedGroup group)
    {
        var (sine, cosine) = Math.SinCos(group.RotationDegrees * Math.PI / 180);
        var middle = (X: group.X + group.Width / 2, Y: group.Y + group.Height / 2);
        var (across, down) = (line.X - middle.X, line.Y - middle.Y);
        var turn = (line.Turn + group.RotationDegrees) % 360;
        return (
            line.Text,
            (float) (middle.X + across * cosine - down * sine),
            (float) (middle.Y + across * sine + down * cosine),
            (float) (turn >= 180 ? turn - 360 : turn));
    }

    /// <summary>Every shape and picture of a page, wherever it stands on it, in the order they are painted.</summary>
    public static List<PlacedItem> Shapes(LaidOutPage page) =>
        [.. Shapes(page.Items)];

    static IEnumerable<PlacedItem> Shapes(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedShape or PlacedImage => [item],
            PlacedLine line => Shapes(Within(line)),
            PlacedTableRow row => row.Cells.SelectMany(_ => Shapes(_.Floats).Concat(Shapes(_.Content))),
            PlacedRotatedGroup group => Shapes(group.Items),
            PlacedClipGroup clip => Shapes(clip.Items),
            PlacedScaledGroup scaled => Shapes(scaled.Items),
            _ => Enumerable.Empty<PlacedItem>()
        });

    // What the drawings in a line are made of, where the layout composes them.
    static IEnumerable<PlacedItem> Within(PlacedLine line) =>
        line.Images.SelectMany(_ => _.Composed ?? []);

    static void Store(ImagePart part)
    {
        using var stream = part.GetStream(FileMode.Create);
        stream.Write(picture);
    }

    static void Write(OpenXmlPart part, string xml)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }

    /// <summary>Where the text that starts here is drawn: on a whole pixel of Word's (<see cref="WordPixel"/>).</summary>
    public static float Pen(float points) =>
        (float) WordPixel.Nearest(points);
}
