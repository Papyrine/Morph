using WPS = OfficeOpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// How a line goes round its corners (<c>a:round</c>, <c>a:bevel</c>, <c>a:miter</c>). What is expected is what Word
/// 16, PowerPoint 16 and, where it was asked, Excel 16 draw (2026-12-28): the joins of the lines in Word's XPS, and the
/// corners of PowerPoint's pictures of its slides.
/// </summary>
public class LineJoinTests
{
    const string none = "";
    const string round = "<a:round/>";
    const string bevel = "<a:bevel/>";
    const string miter = """<a:miter lim="800000"/>""";
    const string longMiter = """<a:miter lim="2000000"/>""";
    const string bareMiter = "<a:miter/>";
    const string cutMiter = """<a:miter lim="100000"/>""";

    static string Line(string join, int points = 20, string dash = "") =>
        $"""<a:ln w="{points * 12700}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>{dash}{join}</a:ln>""";

    static string Preset(string name) =>
        $"""<a:prstGeom prst="{name}"><a:avLst/></a:prstGeom>""";

    static string Name(StrokeJoin? join) =>
        join switch
        {
            null => "none",
            {Kind: StrokeJoinKind.Miter} mitre => string.Create(CultureInfo.InvariantCulture, $"miter {mitre.Limit}"),
            var other => other.Value.Kind.ToString().ToLowerInvariant()
        };

    [Test]
    [Arguments("rect", none, "round")]
    [Arguments("rect", round, "round")]
    [Arguments("rect", bevel, "bevel")]
    [Arguments("rect", miter, "miter 8")]
    [Arguments("rect", longMiter, "miter 20")]
    [Arguments("rect", bareMiter, "miter 8")]
    [Arguments("triangle", none, "round")]
    // These run to their points where another shape's corners would be round, whatever the line says but a bevel
    [Arguments("star5", none, "miter 8")]
    [Arguments("star5", round, "miter 8")]
    [Arguments("star5", bevel, "bevel")]
    [Arguments("star5", longMiter, "miter 20")]
    [Arguments("rightArrow", none, "miter 8")]
    [Arguments("leftArrow", none, "round")]
    public async Task AShapesLine(string preset, string join, string expected)
    {
        string[] programs = [ShapeFiles.Word, ShapeFiles.PowerPoint, ShapeFiles.Excel];
        foreach (var program in programs)
        {
            var properties = Preset(preset) + ShapeFiles.Solid("FFFFFF") + Line(join);

            await Assert.That(Name(ShapeFiles.Shape(program, properties).LineJoin)).IsEqualTo(expected).Because(program);
            await Assert.That(Name(ShapeFiles.TextBox(program, properties).LineJoin)).IsEqualTo(expected).Because($"{program}'s text box");
        }
    }

    // Its own join, or that of the theme's line its style names, or a round one
    [Test]
    [Arguments(none, 0, "round")]
    [Arguments(none, 1, "round")]
    [Arguments(none, 2, "bevel")]
    [Arguments(none, 3, "miter 4")]
    [Arguments(none, 4, "round")]
    [Arguments(round, 2, "round")]
    [Arguments(bevel, 3, "bevel")]
    [Arguments(miter, 2, "miter 8")]
    public async Task AStylesLine(string join, int index, string expected)
    {
        var theme = new ThemeColors
        {
            LineStyleJoins = [null, null, StrokeJoin.Bevel, StrokeJoin.MiterTo(4)]
        };

        await Assert.That(Name(Styled(join, index, theme))).IsEqualTo(expected);
    }

    // Office's own theme, which mitres every line of its styles, is what a file without one has
    [Test]
    [Arguments(0, "round")]
    [Arguments(1, "miter 8")]
    [Arguments(3, "miter 8")]
    public async Task AStylesLine_WithoutATheme(int index, string expected) =>
        await Assert.That(Name(Styled(none, index, null))).IsEqualTo(expected);

    static StrokeJoin Styled(string join, int index, ThemeColors? theme)
    {
        const string namespaces = """xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" """;
        var properties = new WPS.ShapeProperties($"<wps:spPr {namespaces}>{Line(join)}</wps:spPr>");
        var style = new WPS.ShapeStyle($"""<wps:style {namespaces}><a:lnRef idx="{index}"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></wps:style>""");
        return StrokeJoinReader.Read(properties, style, theme);
    }

    [Test]
    [Arguments(none, "round")]
    [Arguments(bevel, "bevel")]
    [Arguments(miter, "miter 8")]
    public async Task APicturesLine(string join, string expected)
    {
        var picture = PicturePainters.Png(2, 2, (_, _) => new(255, 255, 255));
        List<(string Name, IEnumerable<DocumentElement> Elements)> places =
        [
            ("Word, floating", PictureFiles.Floating(picture, properties: Line(join)).Elements),
            ("Word, in a group", PictureFiles.InGroup(picture, properties: Line(join)).Elements),
            ("PowerPoint", PictureFiles.Slide(picture, properties: Line(join))),
            ("Excel", PictureFiles.SheetPicture(picture, properties: Line(join)))
        ];
        foreach (var (name, elements) in places)
        {
            await Assert.That(Name(elements.OfType<FloatingImageElement>().Single().Outline?.Join)).IsEqualTo(expected).Because(name);
        }

        var run = PictureFiles.Inline(picture, properties: Line(join)).Elements.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Single(_ => _.InlineImageData != null);
        await Assert.That(Name(run.InlineImageOutline?.Join)).IsEqualTo(expected);
    }

    // Unlike a shape's, a line round letters that names no join is bevelled
    [Test]
    [Arguments(none, "bevel")]
    [Arguments("<w14:round/>", "round")]
    [Arguments("<w14:bevel/>", "bevel")]
    [Arguments("""<w14:miter w14:lim="400000"/>""", "miter 4")]
    public async Task TheLineRoundLetters(string join, string expected)
    {
        var body = $"""
                    <w:p><w:r><w:rPr><w14:textOutline w14:w="50800" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill><w14:srgbClr w14:val="000000"/></w14:solidFill><w14:prstDash w14:val="solid"/>{join}</w14:textOutline></w:rPr><w:t>E</w:t></w:r></w:p>
                    """;
        using var stream = new MemoryStream(RawDocx.Build(body));
        var run = new DocumentParser().Parse(stream).Elements.OfType<ParagraphElement>().First().Runs.Single();

        await Assert.That(Name(run.Properties.Outline?.Join)).IsEqualTo(expected);
    }

    // Word minds joinstyle on a VML WordArt alone
    [Test]
    [Arguments("", false, "miter 8")]
    [Arguments("""joinstyle="round" """, false, "miter 8")]
    [Arguments("""joinstyle="bevel" """, false, "miter 8")]
    [Arguments("""joinstyle="miter" miterlimit="4" """, false, "miter 4")]
    [Arguments("", true, "round")]
    [Arguments("""joinstyle="bevel" """, true, "bevel")]
    [Arguments("""joinstyle="miter" """, true, "miter 8")]
    public async Task AVmlLine(string attributes, bool isText, string expected)
    {
        var stroke = new OfficeOpenXml.Vml.Stroke($"""<v:stroke xmlns:v="urn:schemas-microsoft-com:vml" {attributes}/>""");

        await Assert.That(Name(StrokeJoinReader.Vml(stroke, isText))).IsEqualTo(expected);
    }

    [Test]
    [Arguments(none, "round")]
    [Arguments(bevel, "bevel")]
    [Arguments(miter, "miter 8")]
    public async Task AChartsLines(string join, string expected)
    {
        var bars = ChartXml.Series(0, "1 3", properties: ChartXml.Solid("FFFFFF") + Line(join, 4));
        var drawn = ChartXml.Draw(ChartXml.Space(ChartXml.Bars(bars))).Shapes.Where(_ => _.Shape.LineColorHex == "000000").ToList();

        await Assert.That(drawn.Count).IsEqualTo(2);
        await Assert.That(drawn.Select(_ => Name(_.Shape.LineJoin)).Distinct()).IsEquivalentTo([expected]);
    }

    // The top left corner of a line of 20 points turns at a point of the page, from which its outer corner is 14.1
    // points away. Where a round one is dark 10 of them out and a bevel 7.1, these are 12, 7.8 and 4.2 out, and dark
    // as the letters say.
    static readonly (double Out, string Joins)[] corner = [(8.5, "m"), (5.5, "mr"), (3, "mrb")];

    static async Task AssertCorner(ParsedDocument document, double x, double y, char join, string name)
    {
        foreach (var (painter, page) in PicturePainters.Draw(document, 144))
        {
            foreach (var (distance, joins) in corner)
            {
                var pixel = page[(int) Math.Round((x - distance) * 2), (int) Math.Round((y - distance) * 2)];
                await Assert.That(pixel.R < 128).IsEqualTo(joins.Contains(join)).Because($"{name} by {painter}, {distance} out");
            }
        }
    }

    [Test]
    [Arguments(none, 'r')]
    [Arguments(round, 'r')]
    [Arguments(bevel, 'b')]
    [Arguments(miter, 'm')]
    // A square corner is 1.41 of the line's width long, which this limit is short of
    [Arguments(cutMiter, 'b')]
    public async Task EveryPainter_DrawsIt(string join, char expected)
    {
        var picture = PicturePainters.Png(2, 2, (_, _) => new(255, 255, 255));
        var properties = ShapeFiles.Solid("FFFFFF") + Line(join);

        await AssertCorner(PictureFiles.Shape(properties), 50, 50, expected, "a shape");
        await AssertCorner(PictureFiles.Shape(properties, "E"), 50, 50, expected, "a text box");
        await AssertCorner(PictureFiles.ShapeInline(properties), 20, 20, expected, "a shape in the line");
        await AssertCorner(PictureFiles.ShapeInInlineGroup(properties), 20, 20, expected, "a shape of a group in the line");
        await AssertCorner(PicturePainters.Document([.. PictureFiles.SlideShape(PictureFiles.Frame, properties)]), 50, 70, expected, "a slide's shape");

        // A picture's lies outside it, so the corner turns 10 points out
        await AssertCorner(PictureFiles.Floating(picture, properties: Line(join)), 40, 40, expected, "a picture");
    }

    // The line round a picture cut to an outline turns half its width out as well, and not at the cut
    [Test]
    [Arguments(none, 'r')]
    [Arguments(bevel, 'b')]
    [Arguments(miter, 'm')]
    public async Task EveryPainter_DrawsItRoundACutPicture(string join, char expected)
    {
        var picture = PicturePainters.Png(2, 2, (_, _) => new(255, 255, 255));

        // One cut at its top right corner alone
        var document = PictureFiles.Floating(picture, properties: Line(join), frame: PictureFiles.Box(0, 0, 100, 60, "snip1Rect"));
        await Assert.That(document.Elements.OfType<FloatingImageElement>().Single().ClipSubpaths).IsNotNull();

        await AssertCorner(document, 40, 40, expected, "a cut picture");
    }

    // A line with no corner has none at its ends
    [Test]
    [Arguments("""<a:prstGeom prst="line"><a:avLst/></a:prstGeom>""")]
    [Arguments("""<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""")]
    public async Task EveryPainter_EndsAStraightLineFlat(string geometry)
    {
        var frame = $"""<a:xfrm><a:off x="{50 * 12700}" y="{50 * 12700}"/><a:ext cx="{100 * 12700}" cy="0"/></a:xfrm>{geometry}""";
        var document = PicturePainters.Document([.. PictureFiles.SlideShape(frame, Line(round))]);
        foreach (var (painter, page) in PicturePainters.Draw(document, 144))
        {
            var isDark = new[] {46, 48, 52, 148, 152, 154}.Select(_ => page[2 * _, 2 * 70].R < 128);
            await Assert.That(string.Join(' ', isDark)).IsEqualTo("False False True True False False").Because(painter);
        }
    }

    // The HTML export asks the layout where a drawing stands by the element itself, to leave out one hung past the
    // foot of its page, so a flat line has to be placed as it is and not as it is stroked
    [Test]
    public async Task AFlatLine_IsPlacedAsItself()
    {
        var line = new FloatingShapeElement
        {
            WidthPoints = 100,
            HeightPoints = 0,
            LineColorHex = "000000",
            LineWidthPoints = 2
        };
        var document = PicturePainters.Document(line);

        var pages = new Fragmenter(new(LayoutTestFonts.Resolve), document.Compatibility).Layout(document.Elements, document.PageSettings).Pages;

        await Assert.That(pages.Single().Items.OfType<PlacedShape>().Single().Shape).IsSameReferenceAs(line);
    }

    [Test]
    [Arguments(none, """ stroke-linejoin="round" """)]
    [Arguments(bevel, """ stroke-linejoin="bevel" """)]
    [Arguments(longMiter, """ stroke-miterlimit="20" """)]
    public async Task TheHtml_SaysIt(string join, string expected)
    {
        var html = Html(ShapeFiles.Parse(ShapeFiles.Word, Preset("triangle") + ShapeFiles.Solid("FFFFFF") + Line(join)));

        await Assert.That(html).Contains(expected.TrimEnd());
    }

    // The line of a box that fits its text is a CSS border, whose corners a radius of half its width rounds as a
    // round join does
    [Test]
    [Arguments("Round", 20, "border: 20pt solid #000000; border-radius: 10pt; ")]
    [Arguments("Bevel", 20, "border: 20pt solid #000000; border-radius: 10pt; corner-shape: bevel; ")]
    [Arguments("Miter", 20, "border: 20pt solid #000000; ")]
    [Arguments("Round", 1, "border: 1pt solid #000000; ")]
    public async Task TheHtmlOfATextBox_SaysIt(string join, double width, string expected)
    {
        var html = Html(PicturePainters.Document(
            new FloatingTextBoxElement
            {
                WidthPoints = 100,
                HeightPoints = 60,
                FitsText = true,
                LineColorHex = "000000",
                LineWidthPoints = width,
                LineJoin = new(Enum.Parse<StrokeJoinKind>(join), 8),
                Content =
                [
                    new ParagraphElement
                    {
                        Runs =
                        [
                            new()
                            {
                                Text = "E",
                                Properties = new()
                            }
                        ],
                        Properties = new()
                    }
                ]
            }));

        await Assert.That(html).Contains(expected);
        await Assert.That(Regex.Count(html, "border-radius|corner-shape")).IsEqualTo(Regex.Count(expected, "border-radius|corner-shape"));
    }

    static string Html(ParsedDocument document) =>
        HtmlExporter.Export(document, new()
        {
            EmitDocument = false
        });

    // Word moved the corners of a triangle and of its hole by half an 8pt line to where these are
    [Test]
    public async Task TheLineOfACut_IsMovedOutOfThePicture()
    {
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> cut =
        [
            [(0, 0), (1, 0), (1, 1), (0, 1), (0, 0)],
            // Wound as the outer one is, and a hole all the same
            [(0.25, 0.25), (0.75, 0.25), (0.75, 0.75), (0.25, 0.75)]
        ];
        var (contours, thickness) = CutPictureLine.Of(cut, 100, 200, new(8.5, "000000", 1));

        await Assert.That(thickness).IsEqualTo(9);
        await Assert.That(Points(contours![0])).IsEqualTo("-4 -4, 104 -4, 104 204, -4 204");
        await Assert.That(Points(contours[1])).IsEqualTo("29 146, 71 146, 71 54, 29 54");

        // A mitre comes to the same drawn on the cut
        var (same, twice) = CutPictureLine.Of(cut, 100, 200, new(8.5, "000000", 1, Join: StrokeJoin.Miter));
        await Assert.That(ReferenceEquals(same, cut)).IsTrue();
        await Assert.That(twice).IsEqualTo(17);

        static string Points(IReadOnlyList<(double X, double Y)> contour) =>
            string.Join(", ", contour.Select(_ => string.Create(CultureInfo.InvariantCulture, $"{_.X * 100:0.##} {_.Y * 200:0.##}")));
    }
}
