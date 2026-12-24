using SkiaSharp;

/// <summary>
/// Text filled by <c>w14:textFill</c>: which declaration wins, the box a gradient runs over, and the colours
/// each painter gives it. The numbers are the brushes of Word 16's XPS (2026-12-24), the same in
/// compatibility modes 12, 14 and 15.
/// </summary>
public class TextFillTests
{
    const string redYellowBlue = """<w14:gsLst><w14:gs w14:pos="0"><w14:srgbClr w14:val="FF0000"/></w14:gs><w14:gs w14:pos="50000"><w14:srgbClr w14:val="FFFF00"/></w14:gs><w14:gs w14:pos="100000"><w14:srgbClr w14:val="0000FF"/></w14:gs></w14:gsLst>""";

    static string Fill(string content) =>
        $"<w14:textFill>{content}</w14:textFill>";

    static string Solid(string colorHex, int clear = 0) =>
        Fill($"""<w14:solidFill><w14:srgbClr w14:val="{colorHex}"><w14:alpha w14:val="{clear}"/></w14:srgbClr></w14:solidFill>""");

    static string Linear(int degrees, int scaled = 0) =>
        Fill($"""<w14:gradFill>{redYellowBlue}<w14:lin w14:ang="{degrees * 60000}" w14:scaled="{scaled}"/></w14:gradFill>""");

    static string Path(string kind, int left, int top, int right, int bottom) =>
        Fill($"""<w14:gradFill>{redYellowBlue}<w14:path w14:path="{kind}"><w14:fillToRect w14:l="{left}000" w14:t="{top}000" w14:r="{right}000" w14:b="{bottom}000"/></w14:path></w14:gradFill>""");

    static RunProperties Properties(string runProperties, string paragraphProperties = "", string styles = "") =>
        TextEffectDocument.Runs(TextEffectDocument.Build(
            TextEffectDocument.Paragraph(TextEffectDocument.Run("H", runProperties), paragraphProperties),
            styles))[0].Properties;

    // Red at w14:alpha 60000 is #66FF0000 in Word's XPS: the alpha says how clear a colour is
    [Test]
    [Arguments(0, "FF0000")]
    [Arguments(60000, "66FF0000")]
    [Arguments(100000, "00FF0000")]
    public async Task AlphaIsHowClearTheTextIs(int alpha, string colorHex) =>
        await Assert.That(Properties(Solid("FF0000", alpha)).ColorHex).IsEqualTo(colorHex);

    [Test]
    public async Task NoFillIsWhollyClear() =>
        await Assert.That(Properties(Fill("<w14:noFill/>")).ColorHex).IsEqualTo("00000000");

    // The fill of a style outranks a colour declared nearer: the two are properties of their own
    [Test]
    public async Task TheFillOutranksTheColorWhereverEachIsDeclared()
    {
        var styles =
            TextEffectDocument.Style("paragraph", "Filled", Linear(0)) +
            TextEffectDocument.Style("character", "Cyan", Solid("00B0F0")) +
            TextEffectDocument.Style("character", "Green", """<w:color w:val="00B050"/>""");
        const string filled = """<w:pStyle w:val="Filled"/>""";

        await Assert.That(Properties("""<w:color w:val="00B050"/>""", filled, styles).Gradient).IsNotNull();
        await Assert.That(Properties("""<w:rStyle w:val="Green"/>""", filled, styles).Gradient).IsNotNull();

        var cyan = Properties("""<w:rStyle w:val="Cyan"/>""", filled, styles);
        await Assert.That(cyan.Gradient).IsNull();
        await Assert.That(cyan.ColorHex).IsEqualTo("00B0F0");

        var own = Properties(Solid("7030A0") + """<w:color w:val="00B050"/>""", filled, styles);
        await Assert.That(own.Gradient).IsNull();
        await Assert.That(own.ColorHex).IsEqualTo("7030A0");
    }

    // A run with no properties of its own takes the style's as they stand
    [Test]
    public async Task ABareRunTakesItsStylesFill()
    {
        var runs = TextEffectDocument.Runs(TextEffectDocument.Build(
            """<w:p><w:pPr><w:pStyle w:val="Filled"/></w:pPr><w:r><w:t>H</w:t></w:r></w:p>""",
            TextEffectDocument.Style("paragraph", "Filled", Linear(90))));
        await Assert.That(runs[0].Properties.Gradient!.DirectionDegrees).IsEqualTo(90);
    }

    [Test]
    public async Task AFillThatSaysNothingLeavesTheColor()
    {
        const string green = """<w:color w:val="00B050"/>""";
        foreach (var nothing in (string[]) ["<w14:textFill/>", Fill("<w14:gradFill/>"), Fill("""<w14:gradFill><w14:gsLst><w14:gs w14:pos="0"><w14:srgbClr w14:val="FF0000"/></w14:gs></w14:gsLst></w14:gradFill>""")])
        {
            var properties = Properties(green + nothing);
            await Assert.That(properties.ColorHex).IsEqualTo("00B050");
            await Assert.That(properties.Gradient).IsNull();
        }
    }

    [Test]
    public async Task ColoursWithoutAPainterOfTheirOwnTakeTheAverage()
    {
        var properties = Properties(Linear(0));
        await Assert.That(properties.ColorHex).IsEqualTo("BF8040");
    }

    // Eight 72pt H's run over the 417.6pt their pens span and the font's 82.8pt line box, 66.8 of it over
    // the baseline; at 36pt over 41.4 and 33.6
    [Test]
    [Arguments(72, 417.6, 82.8, 66.8)]
    [Arguments(36, 206.4, 41.4, 33.6)]
    public async Task TheBoxIsTheTextsPenAndTheFontsLine(double size, double width, double height, double above)
    {
        var line = TextEffectDocument.Lines(TextEffectDocument.Build(
            TextEffectDocument.Paragraph(TextEffectDocument.Run("HHHHHHHH", Linear(0))),
            size: size))[0];
        var box = line.Runs.Single().FillBox!.Value;
        await Assert.That((double) box.Left).IsEqualTo(0).Within(0.01);
        await Assert.That((double) box.Width).IsEqualTo(width).Within(0.61);
        await Assert.That((double) box.Height).IsEqualTo(height).Within(0.31);

        // Word's box stands up to two pixels of its grid off the line it is as tall as
        await Assert.That((double) box.Above).IsEqualTo(above).Within(1.21);
        await Assert.That((double) (line.Baseline - box.Above)).IsEqualTo(TextEffectDocument.Top).Within(0.01);
    }

    // Two runs of one look share a box; a bold one has its own, and so does each line
    [Test]
    public async Task EachLineAndEachLookStartsAfresh()
    {
        var gradient = Linear(0);
        var line = TextEffectDocument.Lines(TextEffectDocument.Build(TextEffectDocument.Paragraph(
            TextEffectDocument.Run("HH", gradient) +
            TextEffectDocument.Run("HH", gradient) +
            TextEffectDocument.Run("HH", "<w:b/>" + gradient) +
            TextEffectDocument.Run("H"))))[0];
        var plain = line.Runs.Where(_ => _.Properties is {Bold: false, Gradient: not null}).ToList();
        var bold = line.Runs.Single(_ => _.Properties.Bold);
        await Assert.That(plain.Sum(_ => _.Width)).IsEqualTo(plain[0].FillBox!.Value.Width).Within(0.01f);
        foreach (var run in plain)
        {
            await Assert.That(run.X + run.FillBox!.Value.Left).IsEqualTo(line.Runs[0].X).Within(0.01f);
        }

        await Assert.That(bold.FillBox!.Value.Left).IsEqualTo(0);
        await Assert.That(bold.FillBox!.Value.Width).IsEqualTo(bold.Width).Within(0.01f);
        await Assert.That(line.Runs[^1].FillBox).IsNull();

        var wrapped = TextEffectDocument.Lines(TextEffectDocument.Build(TextEffectDocument.Paragraph(
            TextEffectDocument.Run("HHHHHHH HHH", gradient))));
        await Assert.That(wrapped.Count).IsEqualTo(2);
        await Assert.That(wrapped[1].Runs[0].FillBox!.Value.Left).IsEqualTo(0);
        await Assert.That((double) wrapped[1].Runs[0].FillBox!.Value.Width).IsEqualTo(156.6).Within(0.61);
    }

    // The pieces small capitals are set in are one run of text, as tall as its large ones
    [Test]
    public async Task SmallCapitalsShareABox()
    {
        var line = TextEffectDocument.Lines(TextEffectDocument.Build(TextEffectDocument.Paragraph(
            TextEffectDocument.Run("Hh", "<w:smallCaps/>" + Linear(0)))))[0];
        await Assert.That(line.Runs.Count).IsGreaterThan(1);
        foreach (var run in line.Runs)
        {
            await Assert.That(run.X + run.FillBox!.Value.Left).IsEqualTo(line.Runs[0].X).Within(0.01f);
            await Assert.That((double) run.FillBox!.Value.Height).IsEqualTo(82.8).Within(0.31);
        }
    }

    // 36pt Arial raised or lowered by w:position: how far the box reaches over and under the run's own baseline
    [Test]
    [Arguments(6, 39.7, 1.7)]
    [Arguments(12, 45.9, 0)]
    [Arguments(-6, 27.7, 13.7)]
    [Arguments(-18, 15.8, 25.6)]
    public async Task ARaiseIsCountedInTheBoxASecondTime(int raise, double above, double below)
    {
        var line = TextEffectDocument.Lines(TextEffectDocument.Build(
            TextEffectDocument.Paragraph(TextEffectDocument.Run("HH", $"""<w:position w:val="{raise * 2}"/>""" + Linear(90))),
            size: 36))[0];
        var box = line.Runs[0].FillBox!.Value;
        await Assert.That((double) box.Above).IsEqualTo(above).Within(0.35);
        await Assert.That((double) (box.Height - box.Above)).IsEqualTo(below).Within(0.35);
    }

    // The circles Word drew over a box of 278.4 by 55.2pt at (0, 0), a picture each in its XPS: centre,
    // radius and, where the first colour stands somewhere else, the focus
    [Test]
    [Arguments(25, 50, 75, 50, 69.6, 27.6, 210.6, 69.6, 27.6)]
    [Arguments(0, 50, 100, 50, 0, 27.6, 279.8, 0, 27.6)]
    [Arguments(30, 30, 30, 30, 139.2, 27.6, 141.9, 139.2, 27.6)]
    [Arguments(100, 100, 0, 0, 278.4, 55.2, 283.8, 278.4, 55.2)]
    [Arguments(-50, -50, 150, 150, -139.2, -27.6, 425.7, -139.2, -27.6)]
    [Arguments(10, 10, 40, 60, 97.4, 13.8, 185.6, 57.2, 8)]
    public async Task ACircleReachesTheFurthestCorner(int left, int top, int right, int bottom, double x, double y, double radius, double focusX, double focusY)
    {
        var gradient = Properties(Path("circle", left, top, right, bottom)).Gradient!;
        var circle = (PlacedRadialGradient) GradientPlacement.Of(gradient, 0, 0, 278.4, 55.2);
        await Assert.That(circle.Centre.X).IsEqualTo(x).Within(0.1);
        await Assert.That(circle.Centre.Y).IsEqualTo(y).Within(0.1);
        await Assert.That(circle.Radius).IsEqualTo(radius).Within(0.1);
        await Assert.That(circle.Focus.X).IsEqualTo(focusX).Within(1.6);
        await Assert.That(circle.Focus.Y).IsEqualTo(focusY).Within(0.2);
    }

    // Text of 208.8 by 82.8pt at the page's margins, and where along the gradient a point of it is
    const double boxWidth = 208.8;
    const double boxHeight = 82.8;

    static Func<double, double, double> Along(string kind) =>
        kind switch
        {
            "across" => (x, _) => x / boxWidth,
            "down" => (_, y) => y / boxHeight,
            "diagonal" => (x, y) => (x + y) / (boxWidth + boxHeight),
            "circle" => (x, y) => Math.Sqrt((x - boxWidth / 4) * (x - boxWidth / 4) + (y - boxHeight / 2) * (y - boxHeight / 2)) /
                                  Math.Sqrt(boxWidth * boxWidth * 9 / 16 + boxHeight * boxHeight / 4),
            _ => (x, y) => Math.Max(Math.Abs(x - boxWidth / 2) / (boxWidth / 2), Math.Abs(y - boxHeight / 2) / (boxHeight / 2))
        };

    static string Markup(string kind) =>
        kind switch
        {
            "across" => Linear(0),
            "down" => Linear(90),
            "diagonal" => Linear(45),
            "circle" => Path("circle", 25, 50, 75, 50),
            "rect" => Path("rect", 50, 50, 50, 50),
            _ => Path("shape", 50, 50, 50, 50)
        };

    [Test]
    [Arguments("across", "")]
    [Arguments("down", "")]
    [Arguments("diagonal", "")]
    [Arguments("circle", "")]
    [Arguments("rect", "")]
    [Arguments("shape", "")]

    // Letters stretched to twice their width run over the stretched box
    [Arguments("across", """<w:w w:val="200"/>""")]
    [Arguments("diagonal", """<w:w w:val="200"/>""")]
    [Arguments("circle", """<w:w w:val="200"/>""")]
    [Arguments("rect", """<w:w w:val="200"/>""")]
    public async Task EveryPainterFillsTheLetters(string kind, string more)
    {
        var text = more == "" ? "HHHH" : "HH";
        var filled = TextEffectDocument.Parse(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(text, more + Markup(kind)))));
        var black = TextEffectDocument.Parse(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(text, more))));
        var along = Along(kind);
        foreach (var ((painter, page), (_, letters)) in ShapePainters.Draw(filled, 72).Zip(ShapePainters.Draw(black, 72)))
        {
            using (page)
            using (letters)
            {
                var (inked, worst) = (0, 0d);
                for (var y = (int) TextEffectDocument.Top; y < TextEffectDocument.Top + boxHeight; y++)
                {
                    for (var x = (int) TextEffectDocument.Left; x < TextEffectDocument.Left + boxWidth; x++)
                    {
                        if (!IsInside(letters, x, y))
                        {
                            continue;
                        }

                        inked++;
                        worst = Math.Max(worst, Off(page.GetPixel(x, y), x + 0.5 - TextEffectDocument.Left, y + 0.5 - TextEffectDocument.Top));
                    }
                }

                await Assert.That(inked).IsGreaterThan(400).Because(painter);
                await Assert.That(worst).IsLessThan(painter == "PDF" ? 22 : 12).Because(painter);
            }
        }

        double Off(SKColor pixel, double x, double y)
        {
            var position = Math.Clamp(along(x, y), 0, 1) * 2;
            var (red, green, blue) = position < 1
                ? (255, position * 255, 0d)
                : ((2 - position) * 255, (2 - position) * 255, (position - 1) * 255);
            return Math.Max(Math.Abs(pixel.Red - red), Math.Max(Math.Abs(pixel.Green - green), Math.Abs(pixel.Blue - blue)));
        }
    }

    // Wholly inside a letter, clear of its smoothed edges
    static bool IsInside(SKBitmap letters, int x, int y)
    {
        for (var down = -1; down < 2; down++)
        {
            for (var across = -1; across < 2; across++)
            {
                if (letters.GetPixel(x + across, y + down).Red > 2)
                {
                    return false;
                }
            }
        }

        return true;
    }

    // Neither the letters, nor the rule under them, nor their shadow
    [Test]
    public async Task TextWithNoFillIsNotDrawn()
    {
        var docx = TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(
            "HHHH",
            """<w:strike/><w:u w:val="single"/><w14:shadow w14:blurRad="0" w14:dist="50800" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="808080"/></w14:shadow>""" + Fill("<w14:noFill/>"))));
        foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), 72))
        {
            using (page)
            {
                var drawn = page.Pixels.Count(_ => _ != SKColors.White);
                await Assert.That(drawn).IsEqualTo(0).Because(painter);
            }
        }

        var width = TextEffectDocument.Lines(docx)[0].Runs.Sum(_ => _.Width);
        await Assert.That((double) width).IsEqualTo(boxWidth).Within(0.61);
    }

    // A rule takes the gradient over its own length, and its own colour where it has one
    [Test]
    public async Task TheUnderlineTakesTheGradient()
    {
        foreach (var (painter, page) in ShapePainters.Draw(Underlined(""), 72))
        {
            using (page)
            {
                var ends = (Under(page, 74), Under(page, TextEffectDocument.Left + boxWidth - 3));
                await Assert.That((int) ends.Item1.Red - ends.Item1.Blue).IsGreaterThan(150).Because(painter);
                await Assert.That((int) ends.Item2.Blue - ends.Item2.Red).IsGreaterThan(150).Because(painter);
            }
        }

        foreach (var (painter, page) in ShapePainters.Draw(Underlined(""" w:color="00B050" """), 72))
        {
            using (page)
            {
                var start = Under(page, 74);
                await Assert.That((int) start.Green - start.Red).IsGreaterThan(100).Because(painter);
            }
        }

        static ParsedDocument Underlined(string color) =>
            TextEffectDocument.Parse(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run("HHHH", $"""<w:u w:val="single"{color}/>""" + Linear(0)))));

        // The darkest pixel under the letters
        static SKColor Under(SKBitmap page, double x) =>
            Enumerable.Range(141, 15)
                .Select(_ => page.GetPixel((int) x, _))
                .MinBy(_ => Math.Min(_.Red, Math.Min(_.Green, _.Blue)));
    }

    [Test]
    public async Task SvgWritesTheGradientOverTheBox()
    {
        var svg = ShapePainters.Svg(TextEffectDocument.Parse(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run("HHHH", Linear(0))))));
        await Assert.That(svg).Contains("""<linearGradient""");
        await Assert.That(svg).Contains("""x1="72" y1="113.4" x2="280.8" y2="113.4" """.TrimEnd());
        await Assert.That(svg).Contains("""fill="url(#""");

        // What stands in a pattern is measured from the pattern's corner unless it has a view box
        var fan = ShapePainters.Svg(TextEffectDocument.Parse(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run("HHHH", Path("rect", 50, 50, 50, 50))))));
        await Assert.That(fan).Contains("<pattern");
        await Assert.That(fan).Contains("viewBox=\"-");
    }

    [Test]
    [Arguments("across", "", "background-image: linear-gradient(90deg, #ff0000 0%, #ffff00 50%, #0000ff 100%); -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent;")]
    [Arguments("down", "", "background-image: linear-gradient(180deg, #ff0000 0%")]
    [Arguments("circle", "", "background-image: radial-gradient(circle farthest-corner at 25% 50%, #ff0000 0%")]
    [Arguments("rect", "", "background-image: radial-gradient(ellipse farthest-side at 50% 50%, #ff0000 0%")]
    [Arguments("across", """<w:highlight w:val="yellow"/>""", "background-color: #ffff00; background-image: linear-gradient(90deg, #ff0000 0%, #ffff00 50%, #0000ff 100%), none; -webkit-background-clip: text, border-box; background-clip: text, border-box;")]
    public async Task HtmlCutsABackgroundToTheLetters(string kind, string more, string css)
    {
        using var stream = new MemoryStream(TextEffectDocument.Build(TextEffectDocument.Paragraph(
            TextEffectDocument.Run("One", more + Markup(kind)) +
            TextEffectDocument.Run("Two", more))));
        var html = DocumentConverter.ConvertToHtml(stream);
        await Assert.That(html).Contains(css);
        await Assert.That(html).Contains(">One</span>");
    }

    [Test]
    [Arguments(45, 0, "135deg")]
    [Arguments(45, 1, "to bottom right")]
    [Arguments(315, 1, "to top right")]
    [Arguments(270, 1, "0deg")]
    public async Task HtmlTurnsTheGradientAsWordDoes(int degrees, int scaled, string direction)
    {
        using var stream = new MemoryStream(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run("One", Linear(degrees, scaled)))));
        await Assert.That(DocumentConverter.ConvertToHtml(stream)).Contains($"linear-gradient({direction}, #ff0000 0%");
    }

    // Two colours are mixed as light and eased, as a shape's are
    [Test]
    public async Task TwoColoursBlendAsAShapes()
    {
        var gradient = Properties(Fill("""<w14:gradFill><w14:gsLst><w14:gs w14:pos="100000"><w14:srgbClr w14:val="FF0000"/></w14:gs><w14:gs w14:pos="0"><w14:srgbClr w14:val="0000FF"/></w14:gs></w14:gsLst><w14:lin w14:ang="0" w14:scaled="0"/></w14:gradFill>""")).Gradient!;
        await Assert.That(gradient.StartColorHex).IsEqualTo("0000FF");
        await Assert.That(gradient.AllStops.Single(_ => _.Position == 0.5).ColorHex).IsEqualTo("BA00BA");
    }

    [Test]
    public async Task AGradientOfManyStopsIsCut()
    {
        var stops = string.Concat(Enumerable.Range(0, 5000).Select(_ => $"""<w14:gs w14:pos="{_ * 20}"><w14:srgbClr w14:val="FF0000"/></w14:gs>"""));
        var gradient = Properties(Fill($"""<w14:gradFill><w14:gsLst>{stops}</w14:gsLst><w14:lin w14:ang="0"/></w14:gradFill>""")).Gradient!;
        await Assert.That(gradient.AllStops.Count).IsLessThan(300);
    }
}
