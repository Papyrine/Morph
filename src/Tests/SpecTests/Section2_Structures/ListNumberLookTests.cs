/// <summary>
/// What a list's number is drawn in: the look of its paragraph's mark with what its level states over it
/// (<c>w:lvl/w:rPr</c>), the text beside it having no part in it. Read off Word 16's XPS of an item for each
/// property on the level, the mark, the paragraph's style and the run (<c>_probe_marks</c> and
/// <c>_probe_numkern</c>, 2026-12-27). Morph drew it as the paragraph's first run, with the level's size and
/// colour alone, so that a level's bold never reached it.
/// </summary>
public class ListNumberLookTests
{
    static ParsedDocument Parse(string level = "", string mark = "", string run = "", string style = "", string text = "%1.", string format = "decimal", string suffix = "") =>
        RawDocx.Parse(RawDocx.Build(
            $"""
             <w:p><w:pPr><w:pStyle w:val="Item"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>{mark}</w:rPr></w:pPr><w:r><w:rPr>{run}</w:rPr><w:t>Item</w:t></w:r></w:p>
             """,
            styles:
            $"""
             <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="40"/></w:rPr></w:rPrDefault></w:docDefaults>
             <w:style w:type="paragraph" w:styleId="Item"><w:name w:val="Item"/><w:rPr>{style}</w:rPr></w:style>
             <w:style w:type="character" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/><w:color w:val="00AA00"/></w:rPr></w:style>
             """,
            numbering:
            $"""
             <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{format}"/>{suffix}<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2000" w:hanging="2000"/></w:pPr><w:rPr>{level}</w:rPr></w:lvl></w:abstractNum>
             <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
             """));

    static NumberingInfo Number(ParsedDocument document) =>
        document.Elements.OfType<ParagraphElement>().Single().Properties.Numbering!;

    static string Describe(RunProperties look)
    {
        var words = new List<string>
        {
            FormattableString.Invariant($"{look.FontFamily} {look.FontSizePoints}")
        };
        Add(look.Bold, "bold");
        Add(look.Italic, "italic");
        Add(look.Underline, "underlined");
        Add(look.Strikethrough, "struck");
        Add(look.SmallCaps, "small capitals");
        Add(look.OutlineOnly, "hollow");
        Add(look.ColorHex != null, look.ColorHex!);
        Add(look.BackgroundColorHex != null, $"on {look.BackgroundColorHex}");
        Add(look.VerticalAlignment != VerticalRunAlignment.Baseline, look.VerticalAlignment.ToString());
        return string.Join(", ", words);

        void Add(bool has, string word)
        {
            if (has)
            {
                words.Add(word);
            }
        }
    }

    [Test]
    [Arguments("", "Arial 20")]
    [Arguments("<w:b/>", "Arial 20, bold")]
    [Arguments("<w:i/>", "Arial 20, italic")]
    [Arguments("<w:strike/>", "Arial 20, struck")]
    [Arguments("<w:outline/>", "Arial 20, hollow")]
    [Arguments("""<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>""", "Georgia 20")]
    [Arguments("""<w:sz w:val="60"/>""", "Arial 30")]
    [Arguments("""<w:color w:val="FF0000"/>""", "Arial 20, FF0000")]
    [Arguments("""<w:vertAlign w:val="superscript"/>""", "Arial 20, Superscript")]
    public async Task WhatTheLevelAndTheMarkSay_IsTheNumbers(string properties, string expected)
    {
        await Assert.That(Describe(Number(Parse(level: properties)).Look!)).IsEqualTo(expected);
        await Assert.That(Describe(Number(Parse(mark: properties)).Look!)).IsEqualTo(expected);
        await Assert.That(Describe(Number(Parse(style: properties)).Look!)).IsEqualTo(expected);

        // The text's own look is not the number's
        await Assert.That(Describe(Number(Parse(run: properties)).Look!)).IsEqualTo("Arial 20");
    }

    /// <summary>An underline and shading are the number's from its level alone, and small capitals never are.</summary>
    [Test]
    [Arguments("""<w:u w:val="single"/>""", "Arial 20, underlined", "Arial 20")]
    [Arguments("""<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>""", "Arial 20, on FFFF00", "Arial 20")]
    [Arguments("<w:smallCaps/>", "Arial 20", "Arial 20")]
    public async Task SomeOfTheMarksLook_IsNotTheNumbers(string properties, string fromLevel, string fromMark)
    {
        await Assert.That(Describe(Number(Parse(level: properties)).Look!)).IsEqualTo(fromLevel);
        await Assert.That(Describe(Number(Parse(mark: properties)).Look!)).IsEqualTo(fromMark);
        await Assert.That(Describe(Number(Parse(style: properties)).Look!)).IsEqualTo(fromMark);
    }

    [Test]
    [Arguments("<w:highlight w:val=\"yellow\"/>")]
    public async Task AHighlightIsTheNumbers_FromTheLevelAndTheMark(string properties)
    {
        await Assert.That(Describe(Number(Parse(level: properties)).Look!)).IsEqualTo("Arial 20, on FFFF00");
        await Assert.That(Describe(Number(Parse(mark: properties)).Look!)).IsEqualTo("Arial 20, on FFFF00");
    }

    /// <summary>What the level says stands over the mark, switched off as well as on.</summary>
    [Test]
    [Arguments("""<w:b w:val="0"/>""", "<w:b/>", "Arial 20")]
    [Arguments("""<w:color w:val="0000FF"/>""", """<w:color w:val="FF0000"/>""", "Arial 20, 0000FF")]
    [Arguments("""<w:sz w:val="24"/>""", """<w:sz w:val="60"/><w:b/>""", "Arial 12, bold")]
    // A level's character style does nothing, and a mark's does what it would for text
    [Arguments("""<w:rStyle w:val="Loud"/>""", "", "Arial 20")]
    [Arguments("", """<w:rStyle w:val="Loud"/>""", "Arial 20, bold, 00AA00")]
    [Arguments("""<w:rFonts w:hint="default"/>""", """<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>""", "Georgia 20")]
    public async Task TheLevelStandsOverTheMark(string level, string mark, string expected) =>
        await Assert.That(Describe(Number(Parse(level, mark)).Look!)).IsEqualTo(expected);

    /// <summary>Word kerns no list number: "AVAVA1." was as wide whether or not anything asked for it.</summary>
    [Test]
    public async Task ANumberIsNotKerned()
    {
        const string kern = """<w:kern w:val="2"/>""";
        var plain = Width(Parse(text: "AVAVA%1."));

        await Assert.That(Width(Parse(level: kern, text: "AVAVA%1."))).IsEqualTo(plain);
        await Assert.That(Width(Parse(mark: kern, text: "AVAVA%1."))).IsEqualTo(plain);
        await Assert.That(Width(Parse(style: kern, text: "AVAVA%1."))).IsEqualTo(plain);

        // As text is
        var kerned = Parse(run: kern).Elements.OfType<ParagraphElement>().Single().Runs[0].Properties;
        await Assert.That(LayoutTestFonts.Measurer.MeasureRunWidth("AVAVA1.", kerned)).IsLessThan(plain);

        static float Width(ParsedDocument document) =>
            LayoutTestFonts.Measurer.MeasureRunWidth("AVAVA1.", Number(document).Look!);
    }

    /// <summary>
    /// A hidden mark's number is shown; a hidden level's is not, and what stands after it keeps its room.
    /// </summary>
    [Test]
    public async Task AHiddenLevelsNumberIsNotShown()
    {
        var hidden = Number(Parse(level: "<w:vanish/>"));

        await Assert.That(Number(Parse(mark: "<w:vanish/>")).Text).IsEqualTo("1.");
        await Assert.That(hidden.Text).IsEqualTo("");
        await Assert.That(hidden.TakesRoom).IsTrue();
        await Assert.That(Lines(Parse(level: "<w:vanish/>")).Single().Runs.Single().X).IsEqualTo(50 + 100f).Within(0.6f);
    }

    [Test]
    [Arguments("lowerLetter", "a.", "A.")]
    [Arguments("lowerRoman", "i.", "I.")]
    public async Task CapitalsAreTheNumbersToo(string format, string plain, string capitals)
    {
        await Assert.That(Number(Parse(format: format)).Text).IsEqualTo(plain);
        await Assert.That(Number(Parse(level: "<w:caps/>", format: format)).Text).IsEqualTo(capitals);
        await Assert.That(Number(Parse(mark: "<w:caps/>", format: format)).Text).IsEqualTo(capitals);
    }

    /// <summary>The number of an inserted item is marked as its text is, and so is a deleted one's.</summary>
    [Test]
    [Arguments("ins", true, false)]
    [Arguments("del", false, true)]
    public async Task AChangedMarksNumber_IsMarked(string change, bool underlined, bool struck)
    {
        var document = Parse(mark: $"""<w:{change} w:id="1" w:author="Reader" w:date="2026-01-01T00:00:00Z"/>""");
        var look = Number(document).Look!;

        await Assert.That((look.Underline, look.Strikethrough)).IsEqualTo((underlined, struck));
        await Assert.That(look.Revision).IsEqualTo(change == "ins" ? TrackedRevision.Inserted : TrackedRevision.Deleted);
    }

    static List<PlacedLine> Lines(ParsedDocument document) =>
    [
        .. new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(
                document.Elements,
                new()
                {
                    WidthPoints = 400,
                    HeightPoints = 400,
                    MarginTop = 50,
                    MarginBottom = 50,
                    MarginLeft = 50,
                    MarginRight = 50
                })
            .Pages
            .SelectMany(_ => _.Items.OfType<PlacedLine>())
            .Where(_ => _.Runs.Count > 0)
    ];

    /// <summary>
    /// A number's highlight and shading run on under the tab after it, to the text, and so does the line that
    /// marks a changed one; its own underline stops at its end.
    /// </summary>
    [Test]
    public async Task TheFillRunsOnToTheText()
    {
        var filled = Lines(Parse(level: """<w:highlight w:val="yellow"/><w:u w:val="single"/>""")).Single().Runs;
        var text = filled.Single(_ => _.Text == "Item");
        var tab = filled[1];

        await Assert.That(tab.InkOnly).IsTrue();
        await Assert.That(tab.X).IsEqualTo(filled[0].X + filled[0].Width).Within(0.01f);
        await Assert.That(tab.X + tab.Width).IsEqualTo(text.X).Within(0.01f);
        await Assert.That(tab.Properties.BackgroundColorHex).IsEqualTo("FFFF00");
        await Assert.That(tab.Properties.Underline).IsFalse();
        await Assert.That(filled[0].Properties.Underline).IsTrue();

        var inserted = Lines(Parse(mark: """<w:ins w:id="1" w:author="Reader" w:date="2026-01-01T00:00:00Z"/>""")).Single().Runs;
        await Assert.That(inserted[1].Properties.Underline).IsTrue();

        await Assert.That(Lines(Parse(level: "<w:b/>")).Single().Runs.Count).IsEqualTo(2);
        await Assert.That(Lines(Parse(level: """<w:highlight w:val="yellow"/>""", suffix: """<w:suff w:val="space"/>""")).Single().Runs.Count).IsEqualTo(2);
    }

    /// <summary>A raised number stands over its line's baseline, and a larger one makes its line taller.</summary>
    [Test]
    public async Task ARaisedNumber_IsDrawnRaised()
    {
        await Assert.That(Marker("""<w:position w:val="20"/>""")).IsEqualTo(10).Within(0.01f);
        await Assert.That(Marker("""<w:vertAlign w:val="superscript"/>""")).IsGreaterThan(3);
        await Assert.That(Marker("""<w:vertAlign w:val="subscript"/>""")).IsLessThan(0);
        await Assert.That(Marker("")).IsEqualTo(0);

        await Assert.That(Lines(Parse(level: """<w:sz w:val="80"/>""")).Single().Height).IsGreaterThan(Lines(Parse()).Single().Height * 1.5f);

        static float Marker(string level) =>
            Lines(Parse(level: level)).Single().Runs[0].BaselineShift;
    }

    static string Html(ParsedDocument document) =>
        HtmlExporter.Export(
            document,
            new()
            {
                EmitDocument = false
            });

    /// <summary>
    /// A browser draws a list's number in its item's own look, so the item is slanted for a slanted number and its
    /// text says that it stands upright.
    /// </summary>
    [Test]
    public async Task InHtml_TheItemHasTheNumbersLook()
    {
        var html = Html(Parse(level: "<w:b/><w:i/>"));

        await Assert.That(html).Contains("font-weight: bold");
        await Assert.That(html).Contains("font-style: italic");
        await Assert.That(html).Contains("font-style: normal");
        await Assert.That(Html(Parse(mark: "<w:i/>", run: "<w:i/>"))).DoesNotContain("<em>");
        await Assert.That(Html(Parse(run: "<w:i/>"))).Contains("<em>");
    }
}
