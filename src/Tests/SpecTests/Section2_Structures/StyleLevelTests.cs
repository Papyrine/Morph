// How a run's look comes of the levels above it: the document's defaults, a table's style, its paragraph's
// style and its character style, each with the styles it is based on. Every expectation is Word 16's,
// read over COM off a document of the same markup (2026-12-24).
public class StyleLevelTests
{
    static readonly string[] paragraphs = ["None", "POn", "POff", "PDerived", "PDerivedOn", "PDerivedOff"];
    static readonly string[] runs = ["plain", "COn", "COff", "CDerived", "CDerivedOn", "CDerivedOff", "direct on", "direct off"];

    // A row for each of the paragraph styles, a column for each of the runs
    const string toggled =
        """
        .1.11.1.
        1.1..11.
        .1.11.1.
        1.1..11.
        1.1..11.
        .1.11.1.
        """;

    const string nearest =
        """
        .1.11.1.
        11.11.1.
        .1.11.1.
        11.11.1.
        11.11.1.
        .1.11.1.
        """;

    // Within a level the nearest style that says anything decides. Across two levels a toggle that is on in
    // both is off (ECMA-376 17.7.3), and one that is off in a style changes nothing. w:dstrike is no toggle:
    // the character style decides.
    [Test]
    [Arguments("b", toggled)]
    [Arguments("i", toggled)]
    [Arguments("strike", toggled)]
    [Arguments("caps", toggled)]
    [Arguments("smallCaps", toggled)]
    [Arguments("emboss", toggled)]
    [Arguments("imprint", toggled)]
    [Arguments("outline", toggled)]
    [Arguments("vanish", toggled)]
    [Arguments("dstrike", nearest)]
    public async Task A_toggle_across_the_levels(string toggle, string expected)
    {
        var on = $"<w:{toggle}/>";
        var off = $"<w:{toggle} w:val=\"0\"/>";
        var styles =
            Style("paragraph", "POn", on) +
            Style("paragraph", "POff", off) +
            Style("paragraph", "PDerived", "", "POn") +
            Style("paragraph", "PDerivedOn", on, "POn") +
            Style("paragraph", "PDerivedOff", off, "POn") +
            Style("character", "COn", on) +
            Style("character", "COff", off) +
            Style("character", "CDerived", "", "COn") +
            Style("character", "CDerivedOn", on, "COn") +
            Style("character", "CDerivedOff", off, "COn");
        var body = string.Concat(paragraphs.Select(paragraph => Paragraph(
            paragraph,
            string.Concat(runs.Select(_ => _ switch
            {
                "plain" => Run(_, ""),
                "direct on" => Run(_, """<w:rStyle w:val="COn"/>""" + on),
                "direct off" => Run(_, """<w:rStyle w:val="COn"/>""" + off),
                _ => Run(_, $"""<w:rStyle w:val="{_}"/>""")
            })))));

        var document = RawDocx.Parse(RawDocx.Build(body, styles));

        var read = new StringBuilder();
        foreach (var paragraph in document.Elements.OfType<ParagraphElement>())
        {
            if (read.Length > 0)
            {
                read.Append('\n');
            }

            foreach (var name in runs)
            {
                // Hidden text is left out as it is parsed
                var run = paragraph.Runs.SingleOrDefault(_ => _.Text == name);
                read.Append(run == null || IsOn(run.Properties, toggle) ? '1' : '.');
            }
        }

        await Assert.That(read.ToString()).IsEqualTo(expected.ReplaceLineEndings("\n"));
    }

    // The document's defaults are the state a style that says otherwise turns over
    [Test]
    [Arguments(false, false, "Normal: 1 1 . POn: 1 1 . POff: . . 1")]
    [Arguments(true, false, "Normal: 1 1 . POn: 1 1 . POff: . . 1")]
    [Arguments(false, true, "Normal: . 1 . POn: 1 . 1 POff: . 1 .")]
    [Arguments(true, true, "Normal: 1 . 1 POn: . 1 . POff: 1 . 1")]
    public async Task Bold_defaults_and_a_bold_table_style(bool inTable, bool plainDefaults, string expected)
    {
        var defaults = plainDefaults ? "" : "<w:b/>";
        var styles =
            $"""<w:docDefaults><w:rPrDefault><w:rPr>{defaults}<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>""" +
            """<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>""" +
            Style("paragraph", "POn", "<w:b/>", "Normal") +
            Style("paragraph", "POff", """<w:b w:val="0"/>""", "Normal") +
            Style("character", "COn", "<w:b/>") +
            Style("character", "COff", """<w:b w:val="0"/>""") +
            Style("table", "TOn", "<w:b/>");
        var body = string.Concat(new[] {"Normal", "POn", "POff"}.Select(_ => Paragraph(_, Run("plain", "") + Run("COn", """<w:rStyle w:val="COn"/>""") + Run("COff", """<w:rStyle w:val="COff"/>"""))));
        if (inTable)
        {
            body = $"""<w:tbl><w:tblPr><w:tblStyle w:val="TOn"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>{body}</w:tc></w:tr></w:tbl><w:p/>""";
        }

        var document = RawDocx.Parse(RawDocx.Build(body, styles));
        var read = (inTable ? document.Elements.OfType<TableElement>().Single().Rows[0].Cells[0].Content : document.Elements)
            .OfType<ParagraphElement>()
            .Select(_ => $"{_.Properties.StyleId}: {string.Join(' ', _.Runs.Select(run => run.Properties.Bold ? '1' : '.'))}");

        await Assert.That(string.Join(' ', read)).IsEqualTo(expected);
    }

    const string rich =
        """
        <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="FF0000"/><w:spacing w:val="40"/><w:w w:val="150"/><w:position w:val="12"/><w:sz w:val="40"/><w:u w:val="double" w:color="0000FF"/><w:bdr w:val="single" w:sz="12" w:space="0" w:color="00FF00"/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:vertAlign w:val="superscript"/>
        """;

    [Test]
    [Arguments("character")]
    [Arguments("paragraph")]
    public async Task A_style_has_what_the_one_it_is_based_on_declares(string kind)
    {
        var styles =
            Style(kind, "Rich", rich) +
            Style(kind, "Child", "", "Rich") +
            Style(kind, "Grandchild", "<w:b/>", "Child");
        foreach (var style in new[] {"Rich", "Child", "Grandchild"})
        {
            var body = kind == "character"
                ? Paragraph("None", Run("Text", $"""<w:rStyle w:val="{style}"/>"""))
                : Paragraph(style, Run("Text", ""));
            var look = RawDocx.Parse(RawDocx.Build(body, styles)).Elements.OfType<ParagraphElement>().First().Runs.Single().Properties;

            await Assert.That(look.FontFamily).IsEqualTo("Arial");
            await Assert.That(look.ColorHex).IsEqualTo("FF0000");
            await Assert.That(look.CharacterSpacingPoints).IsEqualTo(2);
            await Assert.That(look.CharacterScalePercent).IsEqualTo(150);
            await Assert.That(look.BaselineShiftPoints).IsEqualTo(6);
            await Assert.That(look.FontSizePoints).IsEqualTo(20);
            await Assert.That(look.UnderlineStyle).IsEqualTo(UnderlineStyle.Double);
            await Assert.That(look.UnderlineColorHex).IsEqualTo("0000FF");
            await Assert.That(look.Border?.ColorHex).IsEqualTo("00FF00");
            await Assert.That(look.BackgroundColorHex).IsEqualTo("FFFF00");
            await Assert.That(look.VerticalAlignment).IsEqualTo(VerticalRunAlignment.Superscript);
            await Assert.That(look.Bold).IsEqualTo(style == "Grandchild");
        }
    }

    [Test]
    public async Task A_character_style_takes_nothing_from_a_paragraph_style()
    {
        var styles =
            Style("paragraph", "Big", """<w:b/><w:sz w:val="60"/>""") +
            Style("character", "OnBig", "<w:i/>", "Big");
        var look = RawDocx.Parse(RawDocx.Build(Paragraph("None", Run("Text", """<w:rStyle w:val="OnBig"/>""")), styles)).Elements.OfType<ParagraphElement>().First().Runs.Single().Properties;

        await Assert.That(look.Bold).IsFalse();
        await Assert.That(look.Italic).IsTrue();
        await Assert.That(look.FontSizePoints).IsNotEqualTo(30);
    }

    // An automatic colour in a style is one it declares
    [Test]
    public async Task A_style_takes_an_inherited_colour_back()
    {
        var styles =
            Style("character", "Red", """<w:color w:val="FF0000"/>""") +
            Style("character", "Automatic", """<w:color w:val="auto"/>""", "Red") +
            Style("character", "Child", "", "Automatic");
        var look = RawDocx.Parse(RawDocx.Build(Paragraph("None", Run("Text", """<w:rStyle w:val="Child"/>""")), styles)).Elements.OfType<ParagraphElement>().First().Runs.Single().Properties;

        await Assert.That(look.ColorHex).IsNull();
    }

    [Test]
    public async Task A_highlight_stands_over_the_styles_shading()
    {
        var styles = Style("character", "Shaded", """<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/>""");
        var look = RawDocx.Parse(RawDocx.Build(Paragraph("None", Run("Text", """<w:rStyle w:val="Shaded"/><w:highlight w:val="yellow"/>""")), styles)).Elements.OfType<ParagraphElement>().First().Runs.Single().Properties;

        await Assert.That(look.BackgroundColorHex).IsEqualTo("FFFF00");
    }

    static bool IsOn(RunProperties properties, string toggle) =>
        toggle switch
        {
            "b" => properties.Bold,
            "i" => properties.Italic,
            "strike" => properties.Strikethrough,
            "dstrike" => properties.DoubleStrikethrough,
            "caps" => properties.AllCaps,
            "smallCaps" => properties.SmallCaps,
            "emboss" => properties.Emboss,
            "imprint" => properties.Imprint,
            "outline" => properties.OutlineOnly,
            "vanish" => properties.Hidden,
            _ => throw new ArgumentOutOfRangeException(nameof(toggle))
        };

    static string Style(string type, string name, string look, string? basedOn = null) =>
        $"""<w:style w:type="{type}" w:styleId="{name}"><w:name w:val="{name}"/>{(basedOn == null ? "" : $"""<w:basedOn w:val="{basedOn}"/>""")}<w:rPr>{look}</w:rPr></w:style>""";

    static string Paragraph(string style, string content) =>
        $"""<w:p>{(style == "None" ? "" : $"""<w:pPr><w:pStyle w:val="{style}"/></w:pPr>""")}{content}</w:p>""";

    static string Run(string text, string look) =>
        $"""<w:r><w:rPr>{look}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";
}
