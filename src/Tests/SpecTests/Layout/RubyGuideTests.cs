using SkiaSharp;

/// <summary>
/// The phonetic guide of a <c>w:ruby</c> over its base (<see cref="RubyGuide"/>,
/// <c>CanonicalParagraphMeasurer.LayRuby</c>): where each character of the two stands, how large the guide is
/// and how high, how wide and how deep the two make their line, where that line breaks, what is kept of each
/// one's look, and that every painter draws the guide. The numbers are Word 16's (2026-12-24, read off its
/// XPS, in pixels of its 120-dpi grid: 0.6pt), of 24pt text in the bundled Arial and MS Gothic. What HTML and
/// Markdown say of one is <see cref="RubyExportTests"/>.
/// </summary>
public class RubyGuideTests
{
    const double pixel = 0.6;
    const string gothic = "MS Gothic";
    const string arial = "Arial";

    static string Ruby(string text, string guide, string alignment = "distributeSpace", string size = "24", string raise = "44", string look = "", string guideLook = "", string holder = "") =>
        $"""<w:r><w:rPr>{holder}</w:rPr><w:ruby><w:rubyPr>{(alignment == "" ? "" : $"<w:rubyAlign w:val=\"{alignment}\"/>")}{(size == "" ? "" : $"<w:hps w:val=\"{size}\"/>")}{(raise == "" ? "" : $"<w:hpsRaise w:val=\"{raise}\"/>")}<w:hpsBaseText w:val="48"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt>{TextEffectDocument.Run(guide, guideLook)}</w:rt><w:rubyBase>{TextEffectDocument.Run(text, look)}</w:rubyBase></w:ruby></w:r>""";

    static byte[] Build(string runs, string font = arial, string paragraph = "", int mode = 15, string section = "") =>
        TextEffectDocument.Build(TextEffectDocument.Paragraph(runs, paragraph), font: font, size: 24, mode: mode, section: section);

    // With an H of the paragraph's own at either end, as Word was asked
    static PlacedLine Between(string ruby, string font = arial, string paragraph = "", int mode = 15) =>
        TextEffectDocument.Lines(Build(TextEffectDocument.Run("H") + ruby + TextEffectDocument.Run("H"), font, paragraph, mode))[0];

    static List<PlacedRun> Guides(PlacedLine line) =>
        line.Runs.Where(_ => _.InkOnly).ToList();

    static List<PlacedRun> Bases(PlacedLine line) =>
        line.Runs.Where(_ => !_.InkOnly && _.Text != "H").ToList();

    // Where the characters of some runs are, in pixels from the margin, one for a letter with its accents
    static List<double> Pixels(IEnumerable<PlacedRun> runs) =>
        runs
            .SelectMany(run => run.GlyphX!
                .Where((_, index) => run.Text[index] != ' ' && (index == 0 || _ > run.GlyphX![index - 1]))
                .Select(_ => (run.X + _ * run.Properties.CharacterScalePercent / 100 - TextEffectDocument.Left) / pixel))
            .ToList();

    static async Task AssertPixels(IEnumerable<PlacedRun> runs, string expected, double within = 1.1)
    {
        var pixels = Pixels(runs);
        var listed = string.Join(' ', pixels.Select(_ => Math.Round(_).ToString(CultureInfo.InvariantCulture)));
        var numbers = expected.Split(' ').Select(double.Parse).ToList();
        await Assert.That(pixels.Count).IsEqualTo(numbers.Count).Because(listed);
        for (var index = 0; index < numbers.Count; index++)
        {
            await Assert.That(pixels[index]).IsEqualTo(numbers[index]).Within(within).Because(listed);
        }
    }

    static double End(PlacedLine line) =>
        (line.Runs.Last(_ => _.Text == "H").X - TextEffectDocument.Left) / pixel;

    static double Rise(PlacedRun run) =>
        run.BaselineShift / pixel;

    // How much taller than the same line without the guide, and how much further down its text stands
    static async Task AssertDeeper(PlacedLine line, PlacedLine plain, double height, double baseline)
    {
        await Assert.That((line.Height - plain.Height) / pixel).IsEqualTo(height).Within(1.3);
        await Assert.That((line.Baseline - line.Y - plain.Baseline + plain.Y) / pixel).IsEqualTo(baseline).Within(1.3);
    }

    // The base's characters, the guide's, and the letter after them: the box is the wider of the two
    [Test]
    [Arguments(gothic, "center", "\u6F22\u5B57", "\u304B", "20 60", "50", 100)]
    [Arguments(gothic, "center", "\u6F22\u5B57\u8A9E\u6587", "\u304B\u3093\u3058", "20 60 100 140", "70 90 110", 180)]
    [Arguments(gothic, "center", "\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", "50 90", "20 40 60 80 100 120 140", 160)]
    [Arguments(gothic, "distributeLetter", "\u6F22\u5B57", "\u304B", "20 60", "50", 100)]
    [Arguments(gothic, "distributeLetter", "\u6F22\u5B57\u8A9E\u6587", "\u304B\u3093\u3058", "20 60 100 140", "20 90 160", 180)]
    [Arguments(gothic, "distributeLetter", "\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", "20 120", "20 40 60 80 100 120 140", 160)]
    [Arguments(gothic, "distributeLetter", "\u6F22\u5B57", "abc", "20 60", "20 55 90", 100)]
    [Arguments(gothic, "distributeSpace", "\u6F22\u5B57", "\u304B\u3093", "20 60", "30 70", 100)]
    [Arguments(gothic, "distributeSpace", "\u6F22\u5B57\u8A9E\u6587", "\u304B\u3093\u3058", "20 60 100 140", "36 89 142", 180)]
    [Arguments(gothic, "distributeSpace", "\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", "35 105", "20 40 60 80 100 120 140", 160)]
    [Arguments(gothic, "distributeSpace", "\u6F22\u5B57", "abc", "20 60", "28 55 82", 100)]
    [Arguments(gothic, "left", "\u6F22\u5B57\u8A9E\u6587", "\u304B\u3093\u3058", "20 60 100 140", "20 40 60", 180)]
    [Arguments(gothic, "left", "\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", "20 60", "20 40 60 80 100 120 140", 160)]
    [Arguments(gothic, "right", "\u6F22\u5B57\u8A9E\u6587", "\u304B\u3093\u3058", "20 60 100 140", "120 140 160", 180)]
    [Arguments(gothic, "right", "\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", "80 120", "20 40 60 80 100 120 140", 160)]
    [Arguments(gothic, "", "\u6F22\u5B57", "\u304B\u3093", "20 60", "40 60", 100)]
    [Arguments(arial, "distributeSpace", "base", "gui", "29 51 73 93", "39 70 101", 116)]
    [Arguments(arial, "distributeSpace", "b a", "guideguide", "36 97", "29 40 51 55 66 77 88 100 104 115", 127)]
    [Arguments(arial, "distributeSpace", "basebase", "gu i", "29 51 73 93 115 137 159 179", "46 92 179", 202)]
    [Arguments(arial, "distributeSpace", "basebase", "ge\u0301e", "29 51 73 93 115 137 159 179", "52 110 168", 202)]
    public async Task TheNarrowerStandsInTheWiderAsItsAlignmentSays(string font, string alignment, string text, string guide, string letters, string guides, double end)
    {
        foreach (var mode in new[] {14, 15})
        {
            var line = Between(Ruby(text, guide, alignment), font, mode: mode);
            await AssertPixels(Bases(line), letters);
            await AssertPixels(Guides(line), guides);
            await Assert.That(End(line)).IsEqualTo(end).Within(1.1);
            await Assert.That(Guides(line).All(_ => Math.Abs(Rise(_) - 36) < 0.01)).IsTrue();
        }
    }

    // A guide's own font size counts for nothing where w:hps has one, and its raise is cut to the pixel
    [Test]
    [Arguments("24", "44", "", 12d, 36)]
    [Arguments("24", "44", "72", 12d, 36)]
    [Arguments("12", "44", "24", 6d, 36)]
    [Arguments("36", "44", "", 18d, 36)]
    [Arguments("", "44", "32", 16d, 36)]
    [Arguments("0", "44", "", 1d, 36)]
    [Arguments("24", "0", "", 12d, 0)]
    [Arguments("24", "10", "", 12d, 8)]
    [Arguments("24", "22", "", 12d, 18)]
    [Arguments("24", "36", "", 12d, 30)]
    [Arguments("24", "60", "", 12d, 50)]
    [Arguments("24", "100", "", 12d, 83)]
    [Arguments("24", "-20", "", 12d, -16)]
    [Arguments("24", "", "", 12d, 38)]
    [Arguments("96", "", "", 48d, 38)]
    public async Task TheGuideIsAsLargeAndAsHighAsItsRubySays(string size, string raise, string own, double points, double rise)
    {
        var line = Between(Ruby("base", "gui", size: size, raise: raise, guideLook: own == "" ? "" : $"""<w:sz w:val="{own}"/>"""));
        var guide = Guides(line).Single();
        await Assert.That(guide.Properties.FontSizePoints).IsEqualTo(points).Within(0.001);
        await Assert.That(Rise(guide)).IsEqualTo(rise).Within(0.01);
        await Assert.That(Bases(line).Single().BaselineShift).IsEqualTo(0);
    }

    [Test]
    [Arguments(gothic, "24", "0", 0)]
    [Arguments(gothic, "24", "22", 0)]
    [Arguments(gothic, "24", "36", 10)]
    [Arguments(gothic, "24", "44", 17)]
    [Arguments(gothic, "24", "60", 30)]
    [Arguments(gothic, "24", "100", 63)]
    [Arguments(gothic, "12", "44", 7)]
    [Arguments(gothic, "36", "44", 27)]
    [Arguments(gothic, "48", "44", 37)]
    [Arguments(arial, "24", "44", 18)]
    [Arguments(arial, "24", "100", 65)]
    [Arguments(arial, "24", "-20", 0)]
    public async Task TheLineReachesOverTheGuide(string font, string size, string raise, double deeper)
    {
        var line = Between(Ruby(font == arial ? "base" : "\u6F22\u5B57", font == arial ? "gui" : "\u304B\u3093", size: size, raise: raise), font);
        await AssertDeeper(line, Between("", font), deeper, deeper);
    }

    // The spacing rule goes by the box the guide is in: MS Gothic's 51.9px, 68.6 under the guide
    [Test]
    [Arguments("auto", 240, 68, 17)]
    [Arguments("auto", 360, 102, 17)]
    [Arguments("auto", 480, 137, 17)]
    [Arguments("auto", 200, 57, 7)]
    [Arguments("exact", 800, 67, 14)]
    [Arguments("atLeast", 600, 68, 17)]
    [Arguments("atLeast", 1000, 83, 31)]
    public async Task TheSpacingRuleGoesByTheDeeperLine(string rule, int amount, double height, double baseline)
    {
        var plain = Between("", gothic);
        var line = Between(Ruby("\u6F22\u5B57", "\u304B\u3093"), gothic, $"""<w:spacing w:line="{amount}" w:lineRule="{rule}"/>""");
        await Assert.That(line.Height / pixel).IsEqualTo(height).Within(1.3);
        await Assert.That((line.Baseline - line.Y - plain.Baseline + plain.Y) / pixel).IsEqualTo(baseline).Within(1.3);
    }

    // The grid's lines are 26 and 30px: a 10.5pt line of one takes two under a 5pt guide raised 9pt (asked of
    // MS Mincho, whose line is MS Gothic's)
    [Test]
    [Arguments(312, 21, 10, 18, 52)]
    [Arguments(360, 21, 10, 18, 30)]
    [Arguments(360, 24, 12, 22, 60)]
    public async Task TheGridGoesByTheDeeperLine(int grid, int text, int guide, int raise, double height)
    {
        const string face = """<w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/>""";
        var look = $"""{face}<w:sz w:val="{text}"/>""";
        var docx = Build(
            TextEffectDocument.Run("\u3042", look) + Ruby("\u6F22", "\u304B\u3093", "center", $"{guide}", $"{raise}", look, face) + TextEffectDocument.Run("\u3042", look),
            section: $"""<w:docGrid w:type="lines" w:linePitch="{grid}"/>""");
        await Assert.That(TextEffectDocument.Lines(docx)[0].Height / pixel).IsEqualTo(height).Within(0.1);
    }

    // What the fragmenter asks for a cell's height is what it places
    [Test]
    [Arguments("distributeSpace")]
    [Arguments("rightVertical")]
    public async Task TheLineIsMeasuredAsItIsLaid(string alignment)
    {
        foreach (var spacing in new[] {"", """<w:spacing w:line="360" w:lineRule="auto"/>""", """<w:spacing w:line="800" w:lineRule="exact"/>""", """<w:spacing w:line="1200" w:lineRule="atLeast"/>"""})
        {
            var document = TextEffectDocument.Parse(Build(TextEffectDocument.Run("H") + Ruby("\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046", alignment), gothic, spacing));
            var paragraph = document.Elements.OfType<ParagraphElement>().First();
            var measurer = new CanonicalParagraphMeasurer(LayoutTestFonts.Resolve, compatibility: document.Compatibility);
            await Assert.That(measurer.LayoutLines(paragraph, 400)[0].Height)
                .IsEqualTo(measurer.LayoutLineContents(paragraph, 400)[0].Height)
                .Within(0.001f);
        }
    }

    // Beside its base: one under another, 1em apart, about the middle of the base's box, whatever the raise
    [Test]
    [Arguments("\u6F22\u5B57", "\u304B", "44", "20 56", 95, "7", 119, 0, 0)]
    [Arguments("\u6F22\u5B57", "\u304B\u3093\u3058", "44", "20 56", 95, "27 7 -13", 119, 8, 0)]
    [Arguments("\u6F22\u5B57", "\u304B\u3093\u3058", "0", "20 56", 95, "27 7 -13", 119, 8, 0)]
    [Arguments("\u6F22", "\u304B\u3093\u3058\u3087", "44", "20", 59, "37 17 -3 -23", 83, 28, 0)]
    [Arguments("\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", "44", "20 56", 95, "67 47 27 7 -13 -33 -53", 119, 88, 30)]
    public async Task AVerticalGuideStandsAtTheRight(string text, string guide, string raise, string letters, double x, string rises, double end, double height, double baseline)
    {
        var line = Between(Ruby(text, guide, "rightVertical", raise: raise), gothic);
        await AssertPixels(Bases(line), letters);
        await Assert.That(string.Concat(Guides(line).Select(_ => _.Text))).IsEqualTo(guide);
        await AssertPixels(Guides(line), string.Join(' ', Enumerable.Repeat(x, guide.Length)));
        var expected = rises.Split(' ').Select(double.Parse).ToList();
        for (var index = 0; index < expected.Count; index++)
        {
            await Assert.That(Rise(Guides(line)[index])).IsEqualTo(expected[index]).Within(1.1);
        }

        await Assert.That(End(line)).IsEqualTo(end).Within(1.1);
        await AssertDeeper(line, Between("", gothic), height, baseline);
    }

    static List<string> Broken(string runs, int width)
    {
        // The document's page is 468pt across between its margins
        var docx = Build(runs, paragraph: $"""<w:ind w:right="{9360 - width * 20}"/>""");
        return TextEffectDocument.Lines(docx)
            .Select(line => string.Concat(line.Runs.Where(_ => !_.InkOnly).Select(_ => _.Text)).Trim())
            .Where(_ => _.Length > 0)
            .ToList();
    }

    // A line breaks at either side of the two, though Latin letters stand there, and never inside
    [Test]
    [Arguments("H", "base", "H", 60, "H|base|H")]
    [Arguments("H", "base", "H", 75, "Hbase|H")]
    [Arguments("H", "base", "H", 90, "HbaseH")]
    [Arguments("H ", "ba se", " H", 75, "H|ba se|H")]
    [Arguments("H ", "ba se", " H", 90, "H ba se|H")]
    [Arguments("H ", "ba se", " H", 110, "H ba se H")]
    public async Task ALineBreaksBesideIt(string before, string text, string after, int width, string lines) =>
        await Assert.That(string.Join('|', Broken(TextEffectDocument.Run(before) + Ruby(text, "gui") + TextEffectDocument.Run(after), width))).IsEqualTo(lines);

    // But a mark that closes stays with it, and it stays with one that opens
    [Test]
    [Arguments(", b", 40, "H|\u6F22,|b")]
    [Arguments(", b", 52, "H\u6F22,|b")]
    [Arguments("b b", 40, "H\u6F22|b b")]
    [Arguments("b b", 52, "H\u6F22b|b")]
    public async Task PunctuationStaysWithIt(string after, int width, string lines)
    {
        const string face = """<w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/>""";
        var ruby = Ruby("\u6F22", "\u304B", look: face, guideLook: face);
        await Assert.That(string.Join('|', Broken(TextEffectDocument.Run("H", face) + ruby + TextEffectDocument.Run(after), width))).IsEqualTo(lines);
        await Assert.That(string.Join('|', Broken(TextEffectDocument.Run("H \u300C", face) + ruby, 52))).IsEqualTo("H|\u300C\u6F22");
        await Assert.That(string.Join('|', Broken(TextEffectDocument.Run("H", face) + ruby + ruby + TextEffectDocument.Run("H", face), 52))).IsEqualTo("H\u6F22|\u6F22H");
    }

    // Word's: the words after stand 8 to 60px further on than at their own widths, and "b c" as it was
    [Test]
    public async Task AJustifiedLineLeavesItAsItIs()
    {
        var line = TextEffectDocument.Lines(Build(
            TextEffectDocument.Run("aa ") + Ruby("b c", "gui") + TextEffectDocument.Run(" dd ee ff gg hh ii"),
            paragraph: """<w:jc w:val="both"/><w:ind w:right="4820"/>"""))[0];
        await AssertPixels(line.Runs.Where(_ => _ is {InkOnly: false, Text: "b c"}), "58 91");
        await AssertPixels(Guides(line), "62 82 102");
        await Assert.That((line.Runs.Single(_ => _.Text.Trim() == "hh").X - TextEffectDocument.Left) / pixel).IsEqualTo(333).Within(2);
    }

    // Of the guide's look: not its weight, slant, rules, marks, tracking or raise, but its face, colour and case
    [Test]
    public async Task TheGuideKeepsPartOfItsLook()
    {
        const string look = """<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:i/><w:strike/><w:color w:val="0000FF"/><w:spacing w:val="60"/><w:position w:val="24"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:em w:val="dot"/>""";
        var line = Between(Ruby("base", "gui", look: """<w:color w:val="FF0000"/>""", guideLook: look));
        await Assert.That(Bases(line).Single().Properties.ColorHex).IsEqualTo("FF0000");
        var guide = Guides(line).Single();
        await Assert.That(guide.Properties is
        {
            FontFamily: "Times New Roman",
            ColorHex: "0000FF",
            Bold: false,
            Italic: false,
            Underline: false,
            Strikethrough: false,
            BackgroundColorHex: null,
            CharacterSpacingPoints: 0,
            BaselineShiftPoints: 0,
            EmphasisMark: EmphasisMark.None
        }).IsTrue();
        await Assert.That(Rise(guide)).IsEqualTo(36).Within(0.01);
    }

    [Test]
    [Arguments("<w:caps/>", "GUI", "37 70 101", 36)]
    [Arguments("<w:smallCaps/>", "GUI", "39 71 103", 36)]
    [Arguments("""<w:vertAlign w:val="superscript"/>""", "gui", "40 71 101", 43)]
    [Arguments("""<w:w w:val="200"/>""", "gui", "34 67 101", 36)]
    public async Task TheGuidesCaseAndHeightAreItsOwn(string look, string drawn, string guides, double rise)
    {
        var line = Between(Ruby("base", "gui", guideLook: look));
        await Assert.That(string.Concat(Guides(line).Select(_ => _.Text))).IsEqualTo(drawn);
        await AssertPixels(Guides(line), guides);
        await Assert.That(Rise(Guides(line)[0])).IsEqualTo(rise).Within(1.1);
        await AssertPixels(Bases(line), "29 51 73 93");
        await AssertDeeper(line, Between(""), 18, 18);
    }

    [Test]
    [Arguments("<w:b/>", "29 53 75 97", "39 71 104", 120)]
    [Arguments("<w:caps/>", "29 56 83 110", "42 80 118", 136)]
    [Arguments("<w:smallCaps/>", "29 50 71 92", "38 68 98", 113)]
    [Arguments("""<w:vertAlign w:val="superscript"/>""", "29 43 57 70", "34 55 76", 85)]
    [Arguments("""<w:w w:val="200"/>""", "29 73 117 157", "53 113 173", 202)]
    [Arguments("""<w:position w:val="24"/>""", "29 51 73 93", "39 70 101", 116)]
    [Arguments("""<w:em w:val="dot"/>""", "29 51 73 93", "39 70 101", 116)]
    public async Task TheBaseIsSetInItsOwnLook(string look, string letters, string guides, double end)
    {
        var line = Between(Ruby("base", "gui", look: look));
        await AssertPixels(Bases(line), letters);
        await AssertPixels(Guides(line), guides);
        await Assert.That(End(line)).IsEqualTo(end).Within(1.1);
        await Assert.That(Rise(Guides(line)[0])).IsEqualTo(36).Within(0.01);
        await AssertDeeper(line, Between(""), 18, 18);
    }

    // The run that holds them gives neither its size, weight, case or tracking, but raises the two together
    [Test]
    public async Task TheRunThatHoldsThemRaisesBoth()
    {
        var line = Between(Ruby("base", "gui", holder: """<w:b/><w:caps/><w:color w:val="FF0000"/><w:spacing w:val="120"/><w:position w:val="24"/><w:sz w:val="96"/>"""));
        await AssertPixels(Bases(line), "29 51 73 93");
        await AssertPixels(Guides(line), "39 70 101");
        await Assert.That(Bases(line).Single() is {Text: "base", Properties: {Bold: false, ColorHex: null}}).IsTrue();
        await Assert.That(Rise(Bases(line).Single())).IsEqualTo(20).Within(0.01);
        await Assert.That(Rise(Guides(line).Single())).IsEqualTo(56).Within(0.01);
        await AssertDeeper(line, Between(""), 18, 18);
    }

    // Its emphasis marks are not drawn, and make their room: a quarter of the 64px
    [Test]
    public async Task TheRunThatHoldsThemMakesRoomForMarks()
    {
        var line = Between(Ruby("base", "gui", holder: """<w:em w:val="dot"/>"""));
        await Assert.That(Guides(line).Single().Text).IsEqualTo("gui");
        await AssertDeeper(line, Between(""), 34, 34);
    }

    // Its rules, highlight and border run the width of the two, 160px less the 20 of the H before; the base's
    // own underline is not drawn
    [Test]
    [Arguments("""<w:u w:val="single"/>""")]
    [Arguments("<w:strike/>")]
    [Arguments("""<w:highlight w:val="yellow"/>""")]
    [Arguments("")]
    public async Task ItsRulesRunTheWidthOfTheBox(string holder)
    {
        var line = Between(Ruby("\u6F22\u5B57", "\u304B\u3093\u3058\u3087\u3046\u3068\u304D", holder: holder, look: """<w:u w:val="single"/>"""), gothic);
        var text = Bases(line).Single();
        await AssertPixels([text], "35 105");
        await Assert.That((text.X - TextEffectDocument.Left) / pixel).IsEqualTo(holder == "" ? 35 : 20).Within(1.1);
        await Assert.That(text.Width / pixel).IsEqualTo(holder == "" ? 110 : 140).Within(1.1);
        await Assert.That(text.Properties.Underline).IsEqualTo(holder.Contains("w:u "));
        await AssertPixels(Guides(line), "20 40 60 80 100 120 140");
    }

    // A guide with nothing to show is none
    [Test]
    [Arguments("", "")]
    [Arguments("gui", "<w:vanish/>")]
    public async Task WithoutAGuideTheBaseIsPlainText(string guide, string look)
    {
        var line = Between(Ruby("base", guide, guideLook: look));
        await Assert.That(Guides(line)).IsEmpty();
        await Assert.That(string.Concat(line.Runs.Select(_ => _.Text))).IsEqualTo("HbaseH");
        await Assert.That(line.Height).IsEqualTo(Between("").Height).Within(0.001f);
    }

    // The left stem of a 36pt Arial H, 2.9 to 6.4pt right of where its glyph stands, 13pt over its baseline:
    // centred over 72pt "HH", 104pt wide, and raised 60pt
    [Test]
    public async Task EveryPainterDrawsTheGuide()
    {
        var docx = TextEffectDocument.Build(TextEffectDocument.Paragraph(Ruby("HH", "H", "center", "72", "120", guideLook: """<w:color w:val="C00000"/>""")));
        var baseline = TextEffectDocument.Lines(docx)[0].Baseline;
        foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), 72))
        {
            using (page)
            {
                var stem = page.GetPixel((int) (TextEffectDocument.Left + 39 + 4.6), (int) (baseline - 60 - 13));
                await Assert.That(stem).IsEqualTo(new SKColor(0xC0, 0, 0)).Because(painter);
                var beside = page.GetPixel((int) (TextEffectDocument.Left + 39 - 4), (int) (baseline - 60 - 13));
                await Assert.That(beside).IsEqualTo(SKColors.White).Because(painter);
            }
        }

        await Assert.That(ShapePainters.Svg(TextEffectDocument.Parse(docx))).Contains("""fill="#c00000">H</text>""");
    }
}
