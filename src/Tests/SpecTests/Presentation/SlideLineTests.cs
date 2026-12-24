/// <summary>
/// Where a slide's text stands in its line, and where its body ends, as PowerPoint 16 has them (probed
/// 2026-12-24: "HH" at 72pt with no insets, the line heights over COM and the baselines off the exported
/// pictures at 2px a point). Every value is in ems of the first run's size.
/// </summary>
public class SlideLineTests
{
    static readonly CompatibilitySettings slide = new()
    {
        UsesSlideLinePitch = true
    };

    // PowerPoint's reading of each face, as (ascent, descent) in ems: enough to set a line by, so that
    // a face the repository does not carry is still tested.
    static readonly Dictionary<string, (double Ascent, double Descent)> faces = new()
    {
        ["Arial"] = (0.9053, 0.2119),
        ["Calibri"] = (0.9521, 0.2686),
        ["Batang"] = (0.8584, 0.1416),
        ["Yu Gothic"] = (0.9849, 0.3022),
        ["Meiryo"] = (1.0601, 0.4399)
    };

    static readonly CanonicalParagraphMeasurer measurer = new(Resolve, compatibility: slide);

    static FontMetrics? Resolve(string family, bool bold, bool italic)
    {
        var arial = LayoutTestFonts.Resolve("Arial", bold, italic)!;
        if (!faces.TryGetValue(family, out var face))
        {
            return LayoutTestFonts.Resolve(family, bold, italic);
        }

        return arial with
        {
            WinAscent = (int) Math.Round(face.Ascent * arial.UnitsPerEm),
            WinDescent = (int) Math.Round(face.Descent * arial.UnitsPerEm),
            EastAsian = family is "Batang" or "Yu Gothic" or "Meiryo"
        };
    }

    static Run Text(string face, double size) =>
        new()
        {
            Text = "HH",
            Properties = new()
            {
                FontFamily = face,
                FontSizePoints = size
            }
        };

    static ParagraphElement Paragraph(LineSpacingRule rule, double spacing, params Run[] runs) =>
        new()
        {
            Runs = runs,
            Properties = new()
            {
                LineSpacingRule = rule,
                LineSpacingMultiplier = rule == LineSpacingRule.Auto ? spacing : 1,
                LineSpacingPoints = rule == LineSpacingRule.Auto ? 0 : spacing
            }
        };

    static async Task Stands(ParagraphElement paragraph, double depth, double baseline, double last)
    {
        var line = measurer.LayoutLineContents(paragraph, 1000).Single();
        await Assert.That(line.Height / 72).IsEqualTo((float) depth).Within(0.0005f);
        await Assert.That(line.Ascent / 72).IsEqualTo((float) baseline).Within(0.012f);
        await Assert.That((line.Height - measurer.BodyEndTrim(paragraph, 1000)) / 72).IsEqualTo((float) last).Within(0.0005f);
    }

    // The line is 1.2 em in every face, and the baseline stands in it by the face's own descent up to
    // single spacing, and at three quarters of it above.
    [Test]
    [Arguments("Arial", 0.5, 0.4486, 0.6776)]
    [Arguments("Arial", 0.7, 0.6319, 0.8576)]
    [Arguments("Arial", 0.8, 0.7292, 0.96)]
    [Arguments("Arial", 0.9, 0.8542, 1.08)]
    [Arguments("Arial", 1, 0.9722, 1.2)]
    [Arguments("Arial", 1.01, 0.9097, 1.1367)]
    [Arguments("Arial", 1.1, 0.9931, 1.2176)]
    [Arguments("Arial", 1.5, 1.3472, 1.5776)]
    [Arguments("Arial", 2, 1.7986, 2.0276)]
    [Arguments("Calibri", 0.8, 0.7292, 0.984)]
    [Arguments("Calibri", 1, 0.9444, 1.2)]
    [Arguments("Calibri", 1.5, 1.3542, 1.614)]
    [Arguments("Batang", 0.7, 0.6667, 0.84)]
    [Arguments("Batang", 0.9, 0.9097, 1.08)]
    [Arguments("Batang", 1, 1.0278, 1.2)]
    [Arguments("Batang", 1.1, 0.9931, 1.1599)]
    [Arguments("Batang", 1.5, 1.3472, 1.5199)]
    // Its H stands 0.022 em over the baseline.
    [Arguments("Yu Gothic", 0.8, 0.7234, 1.0018)]
    [Arguments("Yu Gothic", 1, 0.9178, 1.2)]
    [Arguments("Yu Gothic", 1.5, 1.3484, 1.6318)]
    // More than a quarter of its line is descent.
    [Arguments("Meiryo", 0.5, 0.4, 0.75)]
    [Arguments("Meiryo", 0.8, 0.6667, 1.02)]
    [Arguments("Meiryo", 1, 0.8472, 1.2)]
    [Arguments("Meiryo", 1.05, 0.9097, 1.26)]
    [Arguments("Meiryo", 1.1, 0.9653, 1.32)]
    [Arguments("Meiryo", 1.2, 1.0278, 1.38)]
    [Arguments("Meiryo", 1.5, 1.2986, 1.65)]
    public Task ALine_StandsByItsFacesDescent(string face, double multiple, double baseline, double last) =>
        Stands(Paragraph(LineSpacingRule.Auto, multiple, Text(face, 72)), 1.2 * multiple, baseline, last);

    // Exact spacing is a line of that depth, divided the same way.
    [Test]
    [Arguments("Arial", 40, 0.4166, 0.6443)]
    [Arguments("Arial", 72, 0.7708, 1)]
    [Arguments("Arial", 120, 1.25, 1.4776)]
    [Arguments("Batang", 40, 0.4166, 0.5866)]
    [Arguments("Batang", 72, 0.8333, 1)]
    [Arguments("Batang", 120, 1.25, 1.4199)]
    [Arguments("Meiryo", 40, 0.368, 0.7167)]
    [Arguments("Meiryo", 72, 0.7014, 1.05)]
    [Arguments("Meiryo", 120, 1.2014, 1.55)]
    public Task AnExactLine_IsDividedTheSameWay(string face, double points, double baseline, double last) =>
        Stands(Paragraph(LineSpacingRule.Exactly, points, Text(face, 72)), points / 72, baseline, last);

    // Runs of several faces and sizes: the tallest ascent and the deepest descent, scaled to the line.
    [Test]
    [Arguments("Arial", "Batang", 72, 1, 0.9861, 1.2)]
    [Arguments("Batang", "Arial", 72, 1.5, 1.3472, 1.5672)]
    [Arguments("Arial", "Meiryo", 72, 0.8, 0.7014, 1.02)]
    [Arguments("Arial", "Meiryo", 72, 1, 0.8819, 1.2)]
    [Arguments("Arial", "Meiryo", 72, 1.5, 1.3333, 1.65)]
    [Arguments("Meiryo", "Batang", 72, 1, 0.8958, 1.2)]
    [Arguments("Arial", "Arial", 36, 1, 0.9722, 1.2)]
    [Arguments("Arial", "Batang", 36, 1.5, 1.3472, 1.5776)]
    [Arguments("Batang", "Meiryo", 36, 1.5, 1.3472, 1.5251)]
    [Arguments("Arial", "Arial", 144, 1, 1.9444, 2.4)]
    [Arguments("Arial", "Batang", 144, 1, 2.0625, 2.4)]
    [Arguments("Batang", "Meiryo", 144, 1, 1.6944, 2.4)]
    public Task ALineOfSeveralFaces_IsDividedByThemTogether(string face, string other, double otherSize, double multiple, double baseline, double last) =>
        Stands(
            Paragraph(LineSpacingRule.Auto, multiple, Text(face, 72), Text(other, otherSize)),
            1.2 * multiple * Math.Max(72, otherSize) / 72,
            baseline,
            last);

    // A face that asks for its typographic metrics has its line gap counted as ascent, and Cambria Math,
    // whose own box is five times its em, takes Cambria's.
    [Test]
    [Arguments("Aptos", 1.6269)]
    [Arguments("Tenorite", 1.597)]
    [Arguments("Cambria Math", 1.5774)]
    [Arguments("Century Gothic", 1.5718)]
    [Arguments("Franklin Gothic Book", 1.58)]
    public async Task ABundledFace_EndsWherePowerPointEndsIt(string face, double last)
    {
        var paragraph = Paragraph(LineSpacingRule.Auto, 1.5, Text(face, 72));
        var line = measurer.LayoutLineContents(paragraph, 1000).Single();
        await Assert.That((line.Height - measurer.BodyEndTrim(paragraph, 1000)) / 72).IsEqualTo((float) last).Within(0.001f);
    }

    [Test]
    public async Task ABullet_MovesNoLine()
    {
        var plain = Paragraph(LineSpacingRule.Auto, 1, Text("Arial", 36));
        var bulleted = Paragraph(LineSpacingRule.Auto, 1, Text("Arial", 36));
        bulleted = new()
        {
            Runs = bulleted.Runs,
            Properties = bulleted.Properties with
            {
                Numbering = new()
                {
                    Text = "H",
                    FontFamily = "Meiryo",
                    FontSizePoints = 144
                }
            }
        };

        var expected = measurer.LayoutLineContents(plain, 1000).Single();
        var line = measurer.LayoutLineContents(bulleted, 1000).Single();
        await Assert.That(line.Height).IsEqualTo(expected.Height);
        await Assert.That(line.Ascent).IsEqualTo(expected.Ascent);
    }

    // What is under test is the engine's own doing: outside a slide a line and a text's end are Word's.
    [Test]
    public async Task OutsideASlide_NothingComesOff() =>
        await Assert.That(new CanonicalParagraphMeasurer(Resolve).BodyEndTrim(Paragraph(LineSpacingRule.Auto, 1.5, Text("Arial", 72)), 1000)).IsEqualTo(0);

    // A shape 300pt high: its text ends at the descent of its last line, whose baseline then stands at
    // the same place at the foot whatever the spacing.
    [Test]
    [Arguments("ctr", 1, 80, 2.3333)]
    [Arguments("ctr", 2, 80, 2.8194)]
    [Arguments("ctr", 1, 100, 2.4583)]
    [Arguments("ctr", 2, 100, 3.0556)]
    [Arguments("ctr", 1, 150, 2.6458)]
    [Arguments("ctr", 2, 150, 3.5486)]
    [Arguments("b", 1, 80, 3.9375)]
    [Arguments("b", 2, 100, 3.9444)]
    [Arguments("b", 1, 150, 3.9375)]
    [Arguments("b", 2, 150, 3.9444)]
    public async Task ABox_EndsItsTextAtTheLastLinesDescent(string anchor, int lines, int percent, double baseline)
    {
        var paragraph = $"""<a:p><a:pPr><a:lnSpc><a:spcPct val="{percent * 1000}"/></a:lnSpc></a:pPr><a:r><a:rPr sz="7200"><a:latin typeface="Arial"/></a:rPr><a:t>HH</a:t></a:r></a:p>""";
        var shape = TestDeck
            .Shape("", textBody: $"""<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"/>""")
            .Replace("<a:p></a:p>", string.Concat(Enumerable.Repeat(paragraph, lines)))
            .Replace("cy=\"1270000\"", "cy=\"3810000\"");
        var placed = Lines(LaidOut(shape)).ToList();

        await Assert.That(placed.Count).IsEqualTo(lines);
        await Assert.That(placed[^1].Baseline / 72).IsEqualTo((float) baseline).Within(0.012f);
    }

    // A row asks for its text down to the last line's descent, with 3.6pt of margin over and under it.
    [Test]
    [Arguments(80, 1, 0.96)]
    [Arguments(100, 2, 2.4)]
    [Arguments(150, 1, 1.5776)]
    [Arguments(150, 2, 3.3776)]
    public async Task ARow_EndsAtTheLastLinesDescent(int percent, int lines, double height)
    {
        var paragraph = $"""<a:p><a:pPr><a:lnSpc><a:spcPct val="{percent * 1000}"/></a:lnSpc></a:pPr><a:r><a:rPr sz="7200"><a:latin typeface="Arial"/></a:rPr><a:t>HH</a:t></a:r></a:p>""";
        var cell = $"<a:tc><a:txBody><a:bodyPr/>{string.Concat(Enumerable.Repeat(paragraph, lines))}</a:txBody><a:tcPr/></a:tc>";
        var row = LaidOut(TestDeck.Table("", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", [300], cell)).OfType<PlacedTableRow>().Single();

        await Assert.That((row.Height - 7.2f) / 72).IsEqualTo((float) height).Within(0.001f);
    }

    static IReadOnlyList<PlacedItem> LaidOut(string shapes)
    {
        using var stream = TestDeck.Build(new TestSlide(shapes));
        var deck = PowerPointConverter.Parse(stream, null);
        return new Fragmenter(new(LayoutTestFonts.Resolve, compatibility: deck.Compatibility), deck.Compatibility)
            .Layout(deck.Elements, deck.PageSettings)
            .Pages[0]
            .Items;
    }

    static IEnumerable<PlacedLine> Lines(IEnumerable<PlacedItem> items) =>
        items.OfType<PlacedLine>().Where(_ => _.Runs.Count > 0);
}
