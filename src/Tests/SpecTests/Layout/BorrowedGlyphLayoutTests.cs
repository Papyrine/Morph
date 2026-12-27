/// <summary>
/// A character its run's font lacks, from the document to the placed line: the font named for East Asian
/// text down the styles and the theme, and what the borrowed font does to the line. Which font it is comes
/// from <see cref="GlyphLenders"/>, narrowed here to what <c>src/Fonts</c> holds: MS Gothic, Batang,
/// Microsoft YaHei, Sylfaen and Cambria Math, and neither of the Segoe UI symbol fonts.
/// </summary>
public class BorrowedGlyphLayoutTests
{
    const string wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    // A test's own, as a conversion's is: tests run side by side, and one resolver answers one thread
    // (FontResolver). Shared, it gave a test the default font in place of the one asked for now and then.
    readonly CanonicalParagraphMeasurer measurer = LayoutFonts.Measurer(LayoutFonts.CreateResolver(ProjectFonts.Directory, null));

    static string Fonts(string family, string? eastAsian = null) =>
        $"""<w:rFonts w:ascii="{family}" w:hAnsi="{family}" w:cs="{family}"{(eastAsian == null ? "" : $" w:eastAsia=\"{eastAsian}\"")}/>""";

    static string Paragraph(string text, string runProperties, string paragraphProperties = "") =>
        $"""<w:p><w:pPr>{paragraphProperties}</w:pPr><w:r><w:rPr>{runProperties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r></w:p>""";

    static ParsedDocument Parse(string body, string? styles = null, string? themeFonts = null, string? themeLanguage = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            Write(main, $"""<w:document xmlns:w="{wordNamespace}"><w:body>{body}</w:body></w:document>""");
            if (styles != null)
            {
                Write(main.AddNewPart<StyleDefinitionsPart>(), $"""<w:styles xmlns:w="{wordNamespace}">{styles}</w:styles>""");
            }

            if (themeFonts != null)
            {
                Write(
                    main.AddNewPart<ThemePart>(),
                    $"""
                     <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements>
                     <a:fontScheme name="Test">
                     <a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
                     <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Batang"/><a:cs typeface=""/>{themeFonts}</a:minorFont>
                     </a:fontScheme></a:themeElements></a:theme>
                     """);
            }

            if (themeLanguage != null)
            {
                Write(
                    main.AddNewPart<DocumentSettingsPart>(),
                    $"""<w:settings xmlns:w="{wordNamespace}"><w:themeFontLang w:val="en-US" w:eastAsia="{themeLanguage}"/></w:settings>""");
            }
        }

        stream.Position = 0;
        return DocumentConverter.Parse(stream, null);
    }

    static void Write(OpenXmlPart part, string xml)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }

    List<PlacedLine> Lines(ParsedDocument document) =>
        new Fragmenter(measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages
            .SelectMany(_ => _.Items.OfType<PlacedLine>())
            .Where(_ => _.Runs.Count > 0)
            .ToList();

    // The line's pieces as font:text.
    static string Describe(PlacedLine line) =>
        string.Join(' ', line.Runs.Select(_ => $"{_.Properties.FontFamily}:{_.Text}"));

    [Test]
    [Arguments("Calibri", "A⇒B", "Calibri:A Cambria Math:⇒ Calibri:B")]
    [Arguments("Gill Sans MT", "aЖ", "Gill Sans MT:a Calibri:Ж")]
    [Arguments("Rockwell", "a╬", "Rockwell:a Times New Roman:╬")]
    [Arguments("Gill Sans MT", "Ա", "Sylfaen:Ա")]
    // Segoe UI Symbol has them in Word, and Morph's own few symbols stand in for it.
    [Arguments("Calibri", "☒ no", "Morph Bullets:☒ Calibri: no")]
    // Nothing here has it, and the browser that draws a page has fonts of its own.
    [Arguments("Calibri", "a😀", "Calibri:a😀")]
    public async Task A_piece_of_the_line_is_in_the_font_it_is_borrowed_from(string family, string text, string expected)
    {
        var line = Lines(Parse(Paragraph(text, Fonts(family)))).Single();

        await Assert.That(Describe(line)).IsEqualTo(expected);
        for (var index = 1; index < line.Runs.Count; index++)
        {
            var before = line.Runs[index - 1];
            await Assert.That(line.Runs[index].X).IsEqualTo(before.X + before.Width).Within(0.01f);
        }
    }

    [Test]
    [Arguments(null, "MS Gothic")]
    [Arguments("Microsoft YaHei", "Microsoft YaHei")]
    [Arguments("Batang", "Batang")]
    // By the name the document's language gives it.
    [Arguments("微软雅黑", "微软雅黑")]
    [Arguments("ＭＳ ゴシック", "ＭＳ ゴシック")]
    public async Task East_Asian_text_is_in_the_font_its_run_names_for_it(string? eastAsian, string expected)
    {
        var line = Lines(Parse(Paragraph("ab 中文 cd", Fonts("Calibri", eastAsian)))).Single();

        await Assert.That(string.Concat(line.Runs.Where(_ => _.Properties.FontFamily == expected).Select(_ => _.Text))).IsEqualTo("中文");
        await Assert.That(string.Concat(line.Runs.Where(_ => _.Properties.FontFamily == "Calibri").Select(_ => _.Text)).Replace(" ", "")).IsEqualTo("abcd");
    }

    // A run's own font that has the characters does not get them where another is named, and a run without
    // such characters is not marked: it would no longer be one stretch with the runs formatted like it.
    [Test]
    public async Task Only_East_Asian_characters_go_to_the_font_named_for_them()
    {
        var document = Parse(
            Paragraph("a中", Fonts("Microsoft YaHei", "Batang")) +
            Paragraph("abc", Fonts("Microsoft YaHei", "Batang")));
        var lines = Lines(document);

        await Assert.That(Describe(lines[0])).IsEqualTo("Microsoft YaHei:a Batang:中");
        await Assert.That(Describe(lines[1])).IsEqualTo("Microsoft YaHei:abc");
        await Assert.That(document.Elements.Paragraphs().ElementAt(1).Runs.Single().Properties.EastAsiaFontFamily).IsNull();
    }

    [Test]
    // The run's own setting, then its character style, its paragraph's style and what that is based on,
    // and the defaults.
    [Arguments("<w:rFonts w:eastAsia=\"Batang\"/><w:rStyle w:val=\"Characters\"/>", "<w:pStyle w:val=\"Child\"/>", "Batang")]
    [Arguments("<w:rStyle w:val=\"Characters\"/>", "<w:pStyle w:val=\"Child\"/>", "MS Gothic")]
    [Arguments("", "<w:pStyle w:val=\"Child\"/>", "Microsoft YaHei")]
    [Arguments("", "<w:pStyle w:val=\"Other\"/>", "Microsoft GothicNeo")]
    [Arguments("", "", "Microsoft GothicNeo")]
    public async Task The_font_for_East_Asian_text_comes_down_the_styles(string runProperties, string paragraphProperties, string expected)
    {
        const string styles =
            """
            <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft GothicNeo"/></w:rPr></w:rPrDefault></w:docDefaults>
            <w:style w:type="paragraph" w:styleId="Parent"><w:name w:val="Parent"/><w:rPr><w:rFonts w:eastAsia="Microsoft YaHei"/></w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Child"><w:name w:val="Child"/><w:basedOn w:val="Parent"/></w:style>
            <w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/></w:style>
            <w:style w:type="character" w:styleId="Characters"><w:name w:val="Characters"/><w:rPr><w:rFonts w:eastAsia="MS Gothic"/></w:rPr></w:style>
            """;
        var document = Parse(Paragraph("中", runProperties, paragraphProperties), styles);

        await Assert.That(document.Elements.FirstParagraph().Runs.Single().Properties.EastAsiaFontFamily).IsEqualTo(expected);
    }

    // The theme lists a font per script, and the document says which is its own. The one the theme has for
    // all of them (a:ea, Batang here) Word does not take.
    [Test]
    [Arguments("ja-JP", "ＭＳ ゴシック")]
    [Arguments("zh-CN", "微软雅黑")]
    [Arguments("zh-TW", "Aharoni")]
    [Arguments("ko-KR", "Calibri")]
    [Arguments(null, "Calibri")]
    public async Task The_themes_font_for_East_Asian_text_goes_by_the_documents_language(string? language, string expected)
    {
        const string styles = """<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/></w:rPr></w:rPrDefault></w:docDefaults>""";
        const string themeFonts = """<a:font script="Jpan" typeface="ＭＳ ゴシック"/><a:font script="Hans" typeface="微软雅黑"/><a:font script="Hant" typeface="Aharoni"/>""";
        var document = Parse(Paragraph("中", ""), styles, themeFonts, language);

        await Assert.That(document.Elements.FirstParagraph().Runs.Single().Properties.EastAsiaFontFamily).IsEqualTo(expected);
    }

    // Word 16, 2026-12-22: without a word about it anywhere the characters go to the lenders, and beside
    // defaults that name other fonts they are Times New Roman's.
    [Test]
    [Arguments(null, "")]
    [Arguments("""<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>""", "Times New Roman")]
    public async Task A_document_that_names_no_font_for_them_says_so(string? styles, string expected)
    {
        var document = Parse(Paragraph("中", Fonts("Calibri")), styles);

        await Assert.That(document.Elements.FirstParagraph().Runs.Single().Properties.EastAsiaFontFamily).IsEqualTo(expected);
    }

    float Height(string family, string text) =>
        Lines(Parse(Paragraph(text, Fonts(family) + "<w:sz w:val=\"48\"/>"))).Single().Height;

    // Word 16, 2026-12-23: the line takes the box of the font it borrows from, but for Cambria Math, whose
    // own is five times its em.
    [Test]
    public async Task A_line_is_as_deep_as_the_font_it_borrows_from()
    {
        await Assert.That(Height("Calibri", "a中")).IsEqualTo(Height("MS Gothic", "a")).Within(0.01f);
        await Assert.That(Height("Calibri", "a中")).IsGreaterThan(Height("Calibri", "a"));

        await Assert.That(Height("Calibri", "a⇒")).IsEqualTo(Math.Max(Height("Calibri", "a"), Height("Cambria", "a"))).Within(0.01f);
    }

    [Test]
    public async Task Bold_mathematical_symbols_are_Cambria_Maths_own()
    {
        var run = Lines(Parse(Paragraph("⇒", Fonts("Calibri") + "<w:b/>"))).Single().Runs.Single();

        await Assert.That(run.Properties.FontFamily).IsEqualTo("Cambria Math");
        await Assert.That(run.Properties.Bold).IsFalse();
        await Assert.That(run.Properties.SyntheticBold).IsEqualTo(SyntheticBold.Simulated);
    }

    // A word wider than the line is broken where it is full, whatever fonts it is in, and none of it is lost.
    [Test]
    public async Task A_word_of_several_fonts_wider_than_the_line_fills_each()
    {
        var text = string.Concat(Enumerable.Repeat("中文字符a⇒", 100));
        var document = Parse(Paragraph(text, Fonts("Calibri")));
        var lines = Lines(document);
        var measure = document.PageSettings.WidthPoints - document.PageSettings.MarginLeft - document.PageSettings.MarginRight;

        await Assert.That(string.Concat(lines.SelectMany(_ => _.Runs).Select(_ => _.Text))).IsEqualTo(text);
        foreach (var line in lines.SkipLast(1))
        {
            // From end to end, with the gaps between the ideographs and the Latin
            var width = line.Runs[^1].X + line.Runs[^1].Width - line.Runs[0].X;
            await Assert.That((double) width).IsLessThanOrEqualTo(measure + 1);
            // Not one more ideograph would fit, at 11pt each.
            await Assert.That((double) width).IsGreaterThan(measure - 12);
        }
    }

    [Test]
    public async Task A_list_marker_borrows_too()
    {
        var item = new ParagraphElement
        {
            Runs =
            [
                new()
                {
                    Text = "Item",
                    Properties = new()
                    {
                        FontFamily = "Calibri"
                    }
                }
            ],
            Properties = new()
            {
                LeftIndentPoints = 36,
                HangingIndentPoints = 36,
                Numbering = new()
                {
                    Text = "⇒1)",
                    Suffix = ListMarkerSuffix.Tab
                }
            }
        };
        var line = new Fragmenter(measurer).Layout([item], new()).Pages[0].Items.OfType<PlacedLine>().Single();

        await Assert.That(Describe(line)).IsEqualTo("Cambria Math:⇒ Calibri:1) Calibri:Item");
        await Assert.That(line.Runs[1].X).IsEqualTo(line.Runs[0].X + line.Runs[0].Width).Within(0.01f);
    }

    // One box around the run, not one around each font it is in.
    [Test]
    public async Task A_run_border_goes_around_every_font_of_the_run()
    {
        var bordered = Fonts("Calibri") + """<w:bdr w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>""";
        var line = Lines(Parse(Paragraph("a⇒b", bordered))).Single();
        await Assert.That(line.Runs.Count).IsEqualTo(3);

        await Assert.That(BorderStroke.RunBorderSpan(line.Runs, 0)).IsNull();
        await Assert.That(BorderStroke.RunBorderSpan(line.Runs, 1)).IsNull();
        var (x, width) = BorderStroke.RunBorderSpan(line.Runs, 2)!.Value;
        await Assert.That(x).IsEqualTo(line.Runs[0].X);
        await Assert.That(width).IsEqualTo(line.Runs.Sum(_ => _.Width)).Within(0.01f);
    }

    [Test]
    public async Task A_run_in_one_font_has_a_border_of_its_own()
    {
        var bordered = Fonts("Calibri") + """<w:bdr w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>""";
        var line = Lines(Parse(Paragraph("ab", bordered))).Single();

        await Assert.That(BorderStroke.RunBorderSpan(line.Runs, 0)).IsEqualTo((line.Runs[0].X, line.Runs[0].Width));
    }
}
