/// <summary>
/// Where a line of East Asian text breaks, what stands between it and Latin beside it, and how a justified
/// line of it is spread (<c>EastAsianText</c>). Every expected line was read off Word 16's XPS of the same text
/// (<c>_probe_eastlines</c> and <c>_probe_eastdefaults</c>, 2026-12-27; the rules came of
/// <c>_probe_ideographs</c>, <c>_probe_kinsoku</c> in five languages, <c>_probe_beside</c> and
/// <c>_probe_justify</c>). A run of it with no space in it was one word, broken only where it was a line long.
/// </summary>
public class EastAsianLineBreakTests
{
    const string japanese = """<w:lang w:eastAsia="ja-JP"/>""";
    const double size = 20;

    // A test's own, as a conversion's is (BorrowedGlyphLayoutTests): one that can borrow a letter its font lacks
    readonly CanonicalParagraphMeasurer measurer = LayoutFonts.Measurer(LayoutFonts.CreateResolver(ProjectFonts.Directory, null));

    // The text at 20pt in a column so many points wide
    static ParsedDocument Parse(string text, double column, string language = japanese, string properties = "", string? styles = null) =>
        RawDocx.Parse(RawDocx.Build(
            $"""
             <w:p><w:pPr>{properties}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Gothic" w:hint="eastAsia"/><w:sz w:val="{size * 2}"/>{language}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r></w:p>
             <w:sectPr><w:pgSz w:w="{(column + 100) * 20}" w:h="15840"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>
             """,
            styles: styles));

    List<PlacedLine> Lines(ParsedDocument document) =>
    [
        .. new Fragmenter(measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages
            .SelectMany(_ => _.Items.OfType<PlacedLine>())
            .Where(_ => _.Runs.Count > 0)
    ];

    string Texts(ParsedDocument document) =>
        string.Join('|', Lines(document).Select(line => string.Concat(line.Runs.Select(_ => _.Text)).TrimEnd()));

    [Test]
    [Arguments("漢字仮名文章日本語中国語", "漢字仮名文|章日本語中|国語")]
    [Arguments("漢字仮 word word文章 word日本語", "漢字仮 word|word文章|word日本語")]
    [Arguments("カタカナひらがな", "カタカナひ|らがな")]
    // Hangul is broken at its spaces, as Latin is
    [Arguments("漢字 한국어말 글자", "漢字|한국어말|글자")]
    public async Task ALineBreaksBesideAnIdeograph(string text, string expected) =>
        await Assert.That(Texts(Parse(text, 110))).IsEqualTo(expected);

    /// <summary>
    /// A comma goes with the letter before it, and an opening bracket with the one after, in Japanese and
    /// Chinese; in a run of another language Word parts them.
    /// </summary>
    [Test]
    [Arguments("漢漢漢漢漢、字字", "ja-JP", "漢漢漢漢|漢、字字")]
    [Arguments("漢漢漢漢漢、字字", "zh-CN", "漢漢漢漢|漢、字字")]
    [Arguments("漢漢漢漢漢、字字", "zh-TW", "漢漢漢漢|漢、字字")]
    [Arguments("漢漢漢漢漢、字字", "en-US", "漢漢漢漢漢|、字字")]
    [Arguments("漢漢漢漢「字字", "ja-JP", "漢漢漢漢|「字字")]
    [Arguments("漢漢漢漢「字字", "en-US", "漢漢漢漢「|字字")]
    // Each language has a list of its own
    [Arguments("漢漢漢漢漢々字", "ja-JP", "漢漢漢漢|漢々字")]
    [Arguments("漢漢漢漢漢々字", "zh-CN", "漢漢漢漢漢|々字")]
    [Arguments("漢漢漢漢漢〃字", "zh-CN", "漢漢漢漢|漢〃字")]
    [Arguments("漢漢漢漢漢〃字", "zh-TW", "漢漢漢漢漢|〃字")]
    // A Korean run breaks at spaces alone
    [Arguments("漢漢 漢漢漢漢 字字", "ko-KR", "漢漢|漢漢漢漢|字字")]
    public async Task AMarkIsKeptWithItsLetter_ByTheLanguage(string text, string language, string expected) =>
        await Assert.That(Texts(Parse(text, 110, $"""<w:lang w:eastAsia="{language}"/>"""))).IsEqualTo(expected);

    /// <summary>
    /// What the Asian Typography page of the Paragraph dialog switches off, by the paragraph, its style and the
    /// document's defaults, the nearest first.
    /// </summary>
    [Test]
    [Arguments("<w:kinsoku w:val=\"0\"/>", null, "漢漢漢漢漢|、字字")]
    [Arguments("", "<w:kinsoku w:val=\"0\"/>", "漢漢漢漢漢|、字字")]
    [Arguments("<w:kinsoku/>", "<w:kinsoku w:val=\"0\"/>", "漢漢漢漢|漢、字字")]
    public async Task KinsokuOff_LetsAMarkStartALine(string own, string? inStyle, string expected)
    {
        const string text = "漢漢漢漢漢、字字";

        await Assert.That(Texts(Parse(text, 110, properties: own, styles: inStyle == null ? null : Normal(inStyle)))).IsEqualTo(expected);
        await Assert.That(Texts(Parse(text, 110, properties: own, styles: inStyle == null ? null : Defaults(inStyle)))).IsEqualTo(expected);
    }

    static string Normal(string paragraph) =>
        $"""<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr>{paragraph}</w:pPr></w:style>""";

    static string Defaults(string paragraph) =>
        $"<w:docDefaults><w:pPrDefault><w:pPr>{paragraph}</w:pPr></w:pPrDefault></w:docDefaults>";

    /// <summary>With <c>w:wordWrap</c> off a Latin word and a Hangul one break where the line is full.</summary>
    [Test]
    public async Task WordWrapOff_BreaksAnyWord()
    {
        const string off = """<w:wordWrap w:val="0"/>""";

        await Assert.That(Texts(Parse("가나다 라마바사", 110))).IsEqualTo("가나다|라마바사");
        await Assert.That(Texts(Parse("가나다 라마바사", 110, properties: off))).IsEqualTo("가나다 라마|바사");
        await Assert.That(Texts(Parse("mm mmmmmmmm", 110))).IsEqualTo("mm|mmmmmm|mm");
        await Assert.That(Texts(Parse("mm mmmmmmmm", 110, properties: off))).IsEqualTo("mm mmmm|mmmm");
    }

    /// <summary>
    /// The list a run goes by is of its own East Asian language, or of the one its document's defaults name.
    /// </summary>
    [Test]
    public async Task TheDocumentsLanguage_StandsForARunsThatHasNone()
    {
        const string defaults = """<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault></w:docDefaults>""";
        const string text = "漢漢漢漢漢、字字";

        await Assert.That(Texts(Parse(text, 110, language: ""))).IsEqualTo("漢漢漢漢漢|、字字");
        await Assert.That(Texts(Parse(text, 110, language: "", styles: defaults))).IsEqualTo("漢漢漢漢|漢、字字");
        await Assert.That(Texts(Parse(text, 110, language: """<w:lang w:eastAsia="en-US"/>""", styles: defaults))).IsEqualTo("漢漢漢漢漢|、字字");
    }

    /// <summary>
    /// A character style that names no language leaves the paragraph's: it took the defaults', which stood over the
    /// paragraph style's (brochures/01, whose line was broken into pieces by it).
    /// </summary>
    [Test]
    public async Task ACharacterStyleWithNoLanguage_LeavesTheParagraphs()
    {
        const string styles =
            """
            <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-AU" w:eastAsia="en-US"/></w:rPr></w:rPrDefault></w:docDefaults>
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr></w:style>
            <w:style w:type="character" w:styleId="Red"><w:name w:val="Red"/><w:rPr><w:color w:val="FF0000"/></w:rPr></w:style>
            <w:style w:type="character" w:styleId="Plain"><w:name w:val="Plain"/></w:style>
            """;

        foreach (var style in new[] {"Red", "Plain"})
        {
            var document = Parse("漢漢漢漢漢、字字", 110, language: $"""<w:rStyle w:val="{style}"/>""", styles: styles);
            var languages = document.Elements.OfType<ParagraphElement>().Single().Runs.Single().Properties.Languages;

            await Assert.That(languages).IsEqualTo(new("en-US", "ja-JP", null));
            await Assert.That(Texts(document)).IsEqualTo("漢漢漢漢|漢、字字");
        }
    }

    /// <summary>
    /// A quarter of an em stands between an ideograph and a Latin letter or a digit, and none beside a mark or
    /// where the paragraph switches it off. Word drew the "a" of 40pt text 10pt after the ideograph's end.
    /// </summary>
    [Test]
    [Arguments("漢a", "", 5)]
    [Arguments("漢1", "", 5)]
    [Arguments("한a", "", 5)]
    [Arguments("漢(", "", 0)]
    [Arguments("漢a", """<w:autoSpaceDE w:val="0"/>""", 0)]
    [Arguments("漢1", """<w:autoSpaceDE w:val="0"/>""", 5)]
    [Arguments("漢a", """<w:autoSpaceDN w:val="0"/>""", 5)]
    [Arguments("漢1", """<w:autoSpaceDN w:val="0"/>""", 0)]
    public async Task AGapStandsBetweenItAndLatin(string text, string properties, double gap)
    {
        var line = Lines(Parse(text, 300, properties: properties)).Single();

        await Assert.That(string.Concat(line.Runs.Select(_ => _.Text))).IsEqualTo(text);
        await Assert.That((double) line.Runs[^1].X).IsEqualTo(line.Runs[0].X + size + gap).Within(0.7);
    }

    /// <summary>
    /// A justified line is spread at its ideographs as at its spaces: five letters of 20pt reach the end of a
    /// line of 110, 2.5pt between each two of them.
    /// </summary>
    [Test]
    public async Task AJustifiedLineIsSpreadAtItsIdeographs()
    {
        var lines = Lines(Parse("漢字仮名文章日本語中国語", 110, properties: """<w:jc w:val="both"/>"""));
        var first = lines[0].Runs;
        var last = lines[^1].Runs;

        await Assert.That((double) (first[^1].X + first[^1].Width - first[0].X)).IsEqualTo(110).Within(0.7);
        await Assert.That((double) (first[1].X - first[0].X)).IsEqualTo(size + 2.5).Within(0.7);

        // The paragraph's last line is as wide as its text
        await Assert.That((double) (last[^1].X + last[^1].Width - last[0].X)).IsEqualTo(2 * size).Within(0.7);
    }

    [Test]
    [Arguments("漢", "字", true)]
    [Arguments("漢", "a", true)]
    [Arguments("a", "ア", true)]
    [Arguments("a", "b", false)]
    [Arguments("한", "국", false)]
    [Arguments("漢", "국", true)]
    // The no-break space and the word joiner hold what is beside them, and an accent goes with its letter
    [Arguments("漢", "\u00A0", false)]
    [Arguments("\u2060", "漢", false)]
    [Arguments("か", "\u3099", false)]
    public async Task WhereALineMayBreak(string before, string after, bool expected) =>
        await Assert.That(EastAsianText.Breaks(before[0], after[0], null, EastAsianLayout.None)).IsEqualTo(expected);

    /// <summary>A letter outside the basic plane is one letter, and what is drawn with a letter stays with it.</summary>
    [Test]
    [Arguments("漢字abc仮", "漢|字|abc|仮")]
    [Arguments("한국ab", "한국|ab")]
    [Arguments("𠮷野か\u3099家", "𠮷|野|か\u3099|家")]
    [Arguments("plain text", "plain text")]
    public async Task TheTextIsTakenALetterAtATime(string text, string expected) =>
        await Assert.That(string.Join('|', EastAsianText.Split(text, EastAsianLayout.None))).IsEqualTo(expected);
}
