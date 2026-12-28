using SkiaSharp;

/// <summary>
/// The marks <c>w:em</c> gives the characters of a run (<see cref="EmphasisMarks"/>): which characters have
/// one, where each is drawn and at what size, what it takes of the run's look, how much deeper it makes the
/// line, and that every painter and the HTML export show it. The numbers are Word 16's (2026-12-24, read off
/// its XPS, in pixels of its 120-dpi grid: 0.6pt), of the bundled faces.
/// </summary>
public class EmphasisMarkTests
{
    const double pixel = 0.6;

    static string Em(string mark) =>
        $"""<w:em w:val="{mark}"/>""";

    static string Font(string font) =>
        $"""<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}"/>""";

    static byte[] Build(string text, string properties, double size = 24, int mode = 15, string paragraph = "") =>
        TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(text, properties), paragraph), size: size, mode: mode);

    static List<PlacedRun> Marks(PlacedLine line) =>
        line.Runs.Where(_ => _ is {InkOnly: true, Properties.FontFamily: SymbolFonts.Fallback}).ToList();

    // Where the marks of a line are, in pixels from the margin
    static List<double> Pixels(PlacedLine line) =>
        Marks(line)
            .SelectMany(_ => _.GlyphX!.Select(x => (_.X + x * _.Properties.CharacterScalePercent / 100 - TextEffectDocument.Left) / pixel))
            .ToList();

    static string Listed(IEnumerable<double> pixels) =>
        string.Join(' ', pixels.Select(_ => Math.Round(_).ToString(CultureInfo.InvariantCulture)));

    [Test]
    [Arguments("dot", "Dot")]
    [Arguments("comma", "Comma")]
    [Arguments("circle", "Circle")]
    [Arguments("underDot", "UnderDot")]
    [Arguments("none", "None")]
    [Arguments("square", "None")]
    public async Task ARunNamesItsMark(string value, string mark) =>
        await Assert.That(TextEffectDocument.Runs(Build("Hg", Em(value)))[0].Properties.EmphasisMark.ToString()).IsEqualTo(mark);

    // The nearest rung that says anything decides, and "none" is something said
    [Test]
    [Arguments("", "", "", "", "None")]
    [Arguments("dot", "", "", "", "Dot")]
    [Arguments("dot", "circle", "", "", "Circle")]
    [Arguments("dot", "circle", "comma", "", "Comma")]
    [Arguments("dot", "circle", "comma", "underDot", "UnderDot")]
    [Arguments("dot", "circle", "comma", "none", "None")]
    [Arguments("dot", "none", "", "", "None")]
    public async Task TheMarkComesDownTheStyleLadder(string defaults, string paragraph, string character, string direct, string mark)
    {
        var docx = TextEffectDocument.Build(
            TextEffectDocument.Paragraph(TextEffectDocument.Run("Hg", """<w:rStyle w:val="Character"/>""" + Said(direct)), """<w:pStyle w:val="Derived"/>""") +
            TextEffectDocument.Paragraph("<w:r><w:t>Hg</w:t></w:r>", """<w:pStyle w:val="Derived"/>"""),
            TextEffectDocument.Style("paragraph", "Based", Said(paragraph)) +
            TextEffectDocument.Style("paragraph", "Derived", "<w:b/>", "Based") +
            TextEffectDocument.Style("character", "Character", Said(character)),
            defaults: Said(defaults));
        await Assert.That(TextEffectDocument.Runs(docx)[0].Properties.EmphasisMark.ToString()).IsEqualTo(mark);

        var plain = TextEffectDocument.Parse(docx).Elements.OfType<ParagraphElement>().ElementAt(1).Runs[0].Properties.EmphasisMark;
        await Assert.That(plain).IsEqualTo(
            paragraph switch
            {
                "circle" => EmphasisMark.Circle,
                "" when defaults == "dot" => EmphasisMark.Dot,
                _ => EmphasisMark.None
            });

        static string Said(string mark) => mark == "" ? "" : Em(mark);
    }

    // Rise in pixels over the text's baseline, less for under it: to the pixel, a mark being drawn on Word's
    [Test]
    [Arguments("dot", 24d, "7 33", 40)]
    [Arguments("comma", 24d, "7 33", 40)]
    [Arguments("circle", 24d, "8 33", 12)]
    [Arguments("underDot", 24d, "6 32", -15)]
    [Arguments("dot", 12d, "3 16", 20)]
    [Arguments("circle", 12d, "4 16", 6)]
    [Arguments("underDot", 12d, "3 15", -8)]
    [Arguments("dot", 36d, "11 49", 60)]
    [Arguments("circle", 8d, "2 11", 4)]
    [Arguments("comma", 8d, "2 10", 13)]
    [Arguments("underDot", 48d, "13 64", -31)]
    public async Task AMarkIsCentredOnItsCharacter(string mark, double size, string x, double rise)
    {
        foreach (var mode in new[] {12, 14, 15})
        {
            var line = TextEffectDocument.Lines(Build("Hg", Em(mark), size, mode))[0];
            var marks = Marks(line).Single();
            await Assert.That(Listed(Pixels(line))).IsEqualTo(x);
            await Assert.That(marks.BaselineShift / pixel).IsEqualTo(rise).Within(0.6);
            await Assert.That(marks.Properties.FontSizePoints).IsEqualTo(size).Within(0.001);
        }
    }

    // One for each character that shows, a letter with its accents, a ligature or an emoji being one; an
    // ideographic space, a no-break one and a tab have none, nor the signs Word shows such by
    [Test]
    [Arguments("a.b,c-d&#160;e&#8211;f(g)", "", "4 21 37 54 69 86 103 137 159 176 188 205 223")]
    [Arguments("e&#769;a&#776;x", "", "4 26 47")]
    [Arguments("&#8226;&#169;&#8230;&#8212;&#8217;&#183;", "", "0 22 57 97 122")]
    [Arguments("&#164;&#172;&#176;&#182;&#183;&#167;", "", "99")]
    [Arguments("a</w:t><w:tab/><w:t>b", "", "4 64")]
    [Arguments("AVAV", """<w:kern w:val="2"/>""", "5 29 53 78")]
    [Arguments("office fi", """<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w14:ligatures w14:val="standard"/>""", "3 30 54 73 102")]
    [Arguments("&#26085;&#12288;&#12289;&#12290;&#12300;", """<w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/>""", "13 93 133 173")]
    [Arguments("HgHg", """<w:spacing w:val="120"/>""", "12 48 83 119")]
    [Arguments("hghg", "<w:caps/>", "7 37 67 97")]
    [Arguments("HgHg", "<w:b/>", "7 34 60 87")]
    public async Task EveryCharacterThatShowsHasOne(string text, string properties, string x)
    {
        var line = TextEffectDocument.Lines(Build(text, properties + Em("dot")))[0];
        var pixels = Pixels(line);
        var expected = x.Split(' ').Select(double.Parse).ToList();
        await Assert.That(pixels.Count).IsEqualTo(expected.Count).Because(Listed(pixels));
        for (var index = 0; index < expected.Count; index++)
        {
            await Assert.That(pixels[index]).IsEqualTo(expected[index]).Within(1.1).Because(Listed(pixels));
        }
    }

    // A small capital's is the small capital's size, and a raised or lowered figure's 0.6 of the size
    // written, over its own baseline
    [Test]
    [Arguments("<w:smallCaps/>", "Hg", 19.225, 33)]
    [Arguments("""<w:vertAlign w:val="superscript"/>""", "Hg", 14.4, 25)]
    [Arguments("""<w:vertAlign w:val="subscript"/>""", "Hg", 14.4, 25)]
    public async Task TheMarkIsAsLargeAsTheTextIsDrawn(string properties, string text, double size, double rise)
    {
        var line = TextEffectDocument.Lines(Build(text, properties + Em("dot")))[0];
        var marks = Marks(line)[^1];
        var letters = line.Runs.Last(_ => !_.InkOnly);
        await Assert.That(CanonicalTextMeasurer.DrawnEmPoints(marks.Properties.FontSizePoints)).IsEqualTo(size).Within(0.001);
        await Assert.That((marks.BaselineShift - letters.BaselineShift) / pixel).IsEqualTo(rise).Within(1.1);
    }

    [Test]
    public async Task TheMarksOfALineDrawnByAdvancesFollowItsLetters()
    {
        // Justified, so its words stand apart: Word's, to the pixel or two its own widening of the spaces puts
        var words = string.Join(' ', Enumerable.Repeat("Hg", 17));
        var pixels = Pixels(TextEffectDocument.Lines(Build(words, Em("dot"), paragraph: """<w:jc w:val="both"/>"""))[0]);
        double[] expected = [7, 33, 68, 94, 128, 154, 189, 215, 250, 276, 311, 337, 371, 397];
        for (var index = 0; index < expected.Length; index++)
        {
            await Assert.That(pixels[index]).IsEqualTo(expected[index]).Within(2).Because(Listed(pixels));
        }
    }

    // The mark is stretched with its letter, and stands in the middle of it as drawn
    [Test]
    [Arguments(200, "15 66 117 168")]
    [Arguments(50, "4 17 30 43")]
    public async Task TheMarksOfStretchedTextStretch(int percent, string x)
    {
        var line = TextEffectDocument.Lines(Build("HgHg", $"""<w:w w:val="{percent}"/>""" + Em("dot")))[0];
        var pixels = Pixels(line);
        var expected = x.Split(' ').Select(double.Parse).ToList();
        await Assert.That(Marks(line).Single().Properties.CharacterScalePercent).IsEqualTo(percent);
        for (var index = 0; index < expected.Count; index++)
        {
            await Assert.That(pixels[index]).IsEqualTo(expected[index]).Within(0.6).Because(Listed(pixels));
        }
    }

    [Test]
    public async Task AMarkHasTheRunsColourAndNoneOfItsRules()
    {
        var line = TextEffectDocument.Lines(Build("Hg", """<w:b/><w:i/><w:strike/><w:color w:val="FF0000"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:bdr w:val="single" w:sz="8" w:space="0" w:color="0000FF"/>""" + Em("dot")))[0];
        var letters = line.Runs[0].Properties;
        await Assert.That(letters is {Bold: true, Italic: true, Strikethrough: true, Underline: true, Border: not null}).IsTrue();
        await Assert.That(Marks(line).Single().Properties is
        {
            ColorHex: "FF0000",
            Bold: false,
            Italic: false,
            Strikethrough: false,
            Underline: false,
            BackgroundColorHex: null,
            Border: null,
            EmphasisMark: EmphasisMark.None
        }).IsTrue();
    }

    // Embossed text is drawn three times over, its marks too
    [Test]
    public async Task EmbossedTextHasEmbossedMarks()
    {
        var line = TextEffectDocument.Lines(Build("Hg", "<w:emboss/>" + Em("dot")))[0];
        var marks = Marks(line);
        await Assert.That(string.Join(' ', marks.Select(_ => _.Properties.ColorHex ?? "text"))).IsEqualTo("999999 000000 text");
        await Assert.That(marks[1].X - marks[0].X).IsEqualTo(-2.4f).Within(0.001f);
        await Assert.That(marks[1].BaselineShift - marks[0].BaselineShift).IsEqualTo(2.4f).Within(0.001f);
    }

    const string single = """<w:spacing w:line="240" w:lineRule="auto"/>""";
    const string half = """<w:spacing w:line="360" w:lineRule="auto"/>""";
    const string least30 = """<w:spacing w:line="600" w:lineRule="atLeast"/>""";
    const string least45 = """<w:spacing w:line="900" w:lineRule="atLeast"/>""";
    const string exact40 = """<w:spacing w:line="800" w:lineRule="exact"/>""";

    static byte[] Spaced(string runs, string spacing, double size, int grid, string mark = "") =>
        TextEffectDocument.Build(
            TextEffectDocument.Paragraph(runs, spacing + (mark == "" ? "" : $"<w:rPr>{mark}</w:rPr>")),
            size: size,
            section: grid == 0 ? "" : $"""<w:docGrid w:type="lines" w:linePitch="{grid}"/>""");

    static async Task AssertLine(byte[] marked, byte[] plain, double height, double baseline)
    {
        var line = TextEffectDocument.Lines(marked)[0];
        var before = TextEffectDocument.Lines(plain)[0];
        await Assert.That(line.Height / pixel).IsEqualTo(height).Within(1.1);
        await Assert.That((line.Baseline - line.Y - before.Baseline + before.Y) / pixel).IsEqualTo(baseline).Within(1.1);
    }

    // Arial, in points: the line's height in pixels and how much lower than without the marks its text stands
    [Test]
    [Arguments("dot", 24d, single, 0, 57, 11)]
    [Arguments("underDot", 24d, single, 0, 58, 0)]
    [Arguments("both", 24d, single, 0, 69, 11)]
    [Arguments("dot", 36d, single, 0, 86, 17)]
    [Arguments("dot", 24d, half, 0, 69, 12)]
    [Arguments("underDot", 24d, half, 0, 69, 0)]
    [Arguments("both", 24d, half, 0, 69, 11)]
    [Arguments("dot", 24d, least30, 0, 62, 11)]
    [Arguments("underDot", 24d, least30, 0, 61, -1)]
    [Arguments("dot", 24d, least45, 0, 75, 0)]
    [Arguments("underDot", 24d, least45, 0, 75, -12)]
    [Arguments("dot", 24d, exact40, 0, 67, 0)]
    [Arguments("dot", 10.5, single, 312, 26, 2)]
    [Arguments("underDot", 10.5, single, 312, 26, -3)]
    [Arguments("both", 10.5, single, 312, 36, 5)]
    [Arguments("dot", 10.5, half, 312, 39, 0)]
    [Arguments("underDot", 10.5, half, 312, 39, -5)]
    [Arguments("dot", 24d, single, 312, 63, 11)]
    [Arguments("dot", 24d, single, 360, 60, 4)]
    [Arguments("underDot", 24d, single, 360, 60, -7)]
    [Arguments("both", 24d, single, 360, 83, 11)]
    [Arguments("dot", 24d, single, 600, 61, 11)]
    [Arguments("dot", 24d, half, 600, 75, -1)]
    [Arguments("underDot", 24d, half, 600, 75, -12)]
    [Arguments("both", 24d, half, 600, 75, -4)]
    public async Task TheLineMakesRoomForItsMarks(string mark, double size, string spacing, int grid, double height, double baseline)
    {
        var runs = mark == "both"
            ? TextEffectDocument.Run("Hg", Em("dot")) + TextEffectDocument.Run("Hg", Em("underDot"))
            : TextEffectDocument.Run("Hg", Em(mark));
        await AssertLine(Spaced(runs, spacing, size, grid), Spaced(TextEffectDocument.Run("Hg"), spacing, size, grid), height, baseline);
    }

    // By the line's height and not the marked text's; and a multiple under one takes its share of them
    [Test]
    public async Task TheRoomIsAQuarterOfTheLine()
    {
        var mixed = TextEffectDocument.Lines(Spaced(TextEffectDocument.Run("Hx", """<w:sz w:val="96"/>""") + TextEffectDocument.Run("Hg", Em("dot")), single, 24, 0))[0];
        await Assert.That(mixed.Height / pixel).IsEqualTo(115).Within(1.1);
        var tight = TextEffectDocument.Lines(Spaced(TextEffectDocument.Run("Hg", Em("dot")), """<w:spacing w:line="200" w:lineRule="auto"/>""", 24, 0))[0];
        await Assert.That(tight.Height / pixel).IsEqualTo(48).Within(1.1);
    }

    // Spaces have no marks and make room for them all the same, as does a marked paragraph mark on the last
    // line, an empty paragraph's included
    [Test]
    public async Task WhatHasNoMarksOfItsOwnMakesRoom()
    {
        var spaces = TextEffectDocument.Lines(Spaced(TextEffectDocument.Run("Hg") + TextEffectDocument.Run("  ", Em("dot")) + TextEffectDocument.Run("Hg"), single, 24, 0))[0];
        await Assert.That(spaces.Height / pixel).IsEqualTo(57).Within(1.1);
        await Assert.That(Marks(spaces)).IsEmpty();

        var text = TextEffectDocument.Run(string.Join(' ', Enumerable.Repeat("Hg", 17)));
        var lines = TextEffectDocument.Lines(Spaced(text, single, 24, 0, Em("dot")));
        await Assert.That(lines[0].Height / pixel).IsEqualTo(46).Within(0.1);
        await Assert.That(lines[1].Height / pixel).IsEqualTo(57).Within(1.1);

        await AssertLine(Spaced("", single, 24, 0, Em("dot")), Spaced("", single, 24, 0), 58, 11);
        await AssertLine(Spaced("", single, 24, 0, Em("underDot")), Spaced("", single, 24, 0), 57, 0);
    }

    // What the fragmenter asks for a cell's height is what it places
    [Test]
    [Arguments(single, 0)]
    [Arguments(half, 0)]
    [Arguments(least30, 0)]
    [Arguments(least45, 0)]
    [Arguments(exact40, 0)]
    [Arguments(single, 312)]
    [Arguments(half, 600)]
    public async Task TheLineIsMeasuredAsItIsLaid(string spacing, int grid)
    {
        foreach (var mark in new[] {"dot", "underDot"})
        {
            var document = TextEffectDocument.Parse(Spaced(TextEffectDocument.Run("Hg", Em(mark)), spacing, 24, grid));
            var paragraph = document.Elements.OfType<ParagraphElement>().First();
            var measurer = new CanonicalParagraphMeasurer(LayoutTestFonts.Resolve, compatibility: document.Compatibility);
            await Assert.That(measurer.LayoutLines(paragraph, 400)[0].Height)
                .IsEqualTo(measurer.LayoutLineContents(paragraph, 400)[0].Height)
                .Within(0.001f);
        }
    }

    // The dot of 72pt Arial's H: 6.5 to 14.9pt right of where its glyph stands, and 0.3 to 8.7 over the mark's
    // baseline, which is 72pt over the letter's. The one under it, 9.7 to 19.2 and as much up from 27.9 below.
    [Test]
    [Arguments("dot", 13.8 + 11.5, 72 + 4.5)]
    [Arguments("underDot", 11.4 + 14.4, -27.9 + 5.5)]
    public async Task EveryPainterDrawsTheMark(string mark, double x, double above)
    {
        var docx = Build("H", """<w:color w:val="C00000"/>""" + Em(mark), 72);
        var baseline = TextEffectDocument.Lines(docx)[0].Baseline;
        foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), 72))
        {
            using (page)
            {
                var middle = page.GetPixel((int) (TextEffectDocument.Left + x), (int) (baseline - above));
                await Assert.That(middle).IsEqualTo(new SKColor(0xC0, 0, 0)).Because(painter);

                // White all round it
                foreach (var (across, down) in new[] {(-9, 0), (9, 0), (0, -9), (0, 9)})
                {
                    var beside = page.GetPixel((int) (TextEffectDocument.Left + x + across), (int) (baseline - above + down));
                    await Assert.That(beside).IsEqualTo(SKColors.White).Because($"{painter} {across} {down}");
                }
            }
        }
    }

    // A browser could make none of these glyphs of a character, so they are outlines; and no text of the page's
    [Test]
    public async Task ThePagesSvgHasTheMarksAsOutlines()
    {
        var svg = ShapePainters.Svg(TextEffectDocument.Parse(Build("H", Em("circle"), 72)));
        await Assert.That(svg).Contains("<path d=\"M");
        await Assert.That(svg).DoesNotContain("\u02DA");
    }

    [Test]
    [Arguments("dot", "text-emphasis: filled dot; text-emphasis-position: over right")]
    [Arguments("comma", "text-emphasis: filled sesame; text-emphasis-position: over right")]
    [Arguments("circle", "text-emphasis: open circle; text-emphasis-position: over right")]
    [Arguments("underDot", "text-emphasis: filled dot; text-emphasis-position: under right")]
    public async Task HtmlSaysTheMark(string mark, string css)
    {
        using var stream = new MemoryStream(TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run("one") + TextEffectDocument.Run("two", Em(mark)))));
        var html = DocumentConverter.ConvertToHtml(stream);
        await Assert.That(html).Contains(css);
        await Assert.That(html.Split("text-emphasis:").Length).IsEqualTo(2);
    }
}
