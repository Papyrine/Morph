/// <summary>
/// Which runs Word sets with standard ligatures (<see cref="RunProperties.Ligatures"/>): in compatibility
/// mode 15 those that <c>w14:ligatures</c> reaches down the style ladder, from the document defaults to the
/// run itself, and no run that nothing says anything about. The cases are the probe's own, twenty
/// <c>f</c>s of 24pt Calibri each: 139.8pt from first to last as ten <c>ff</c> ligatures and 146.4 as
/// letters, or 138.0 and 142.2 where they kern (Range.Information, Word 16, 2026-12-24).
/// </summary>
public class LigatureLadderTests
{
    const string namespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\"";
    const string text = "ffffffffffffffffffff";
    const string figures = """<w14:numForm w14:val="oldStyle"/>""";

    static readonly string styles =
        """<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>""" +
        Style("paragraph", "Liga", "Normal", Ligatures("standard")) +
        Style("paragraph", "LigaChild", "Liga", "") +
        Style("paragraph", "LigaNone", "Normal", Ligatures("none")) +
        Style("paragraph", "Contextual", "Normal", Ligatures("contextual")) +
        Style("paragraph", "Figures", "Normal", figures) +
        Style("character", "LigaChar", null, Ligatures("standard")) +
        Style("character", "NoneChar", null, Ligatures("none")) +
        Style("table", "LigaTable", null, Ligatures("standard")) +
        Style("table", "NoneTable", null, Ligatures("none"));

    static string Ligatures(string value) =>
        $"""<w14:ligatures w14:val="{value}"/>""";

    static string Style(string kind, string id, string? basedOn, string runProperties)
    {
        var based = basedOn == null ? "" : $"""<w:basedOn w:val="{basedOn}"/>""";
        return $"""<w:style w:type="{kind}" w:customStyle="1" w:styleId="{id}"><w:name w:val="{id}"/>{based}<w:rPr>{runProperties}</w:rPr></w:style>""";
    }

    static string Paragraph(string style = "Normal", string runProperties = "") =>
        $"""<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr><w:r><w:rPr>{runProperties}</w:rPr><w:t>{text}</w:t></w:r></w:p>""";

    // The same with no w:rPr on the run, which takes its style's properties as they stand.
    static string Bare(string? style = null)
    {
        var properties = style == null ? "" : $"""<w:pPr><w:pStyle w:val="{style}"/></w:pPr>""";
        return $"<w:p>{properties}<w:r><w:t>{text}</w:t></w:r></w:p>";
    }

    static string Table(string style, string paragraph) =>
        $"""<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>{paragraph}</w:tc></w:tr></w:tbl>""";

    static RunProperties Parse(string body, string? defaults = "", int mode = 15, int kern = 0)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {namespaces}><w:body>{body}</w:body></w:document>")];
            if (defaults != null)
            {
                main.AddNewPart<StyleDefinitionsPart>().Styles =
                [
                    with($"""<w:styles {namespaces}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:kern w:val="{kern}"/><w:sz w:val="48"/>{defaults}</w:rPr></w:rPrDefault></w:docDefaults>{styles}</w:styles>""")
                ];
            }

            main.AddNewPart<DocumentSettingsPart>().Settings =
            [
                with($"""<w:settings {namespaces}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>""")
            ];
        }

        stream.Position = 0;
        var paragraph = new DocumentParser().Parse(stream).Elements[0] switch
        {
            TableElement table => table.Rows[0].Cells[0].Content.Paragraph(),
            var element => (ParagraphElement) element
        };
        return paragraph.Runs.Single(_ => _.Text == text).Properties;
    }

    // Asked of the measurer: Morph's own widths stand within a pixel of Word's.
    static async Task AssertWidth(RunProperties properties, double word)
    {
        const double pointsPerPixel = 72 / 120d;
        await Assert.That((double) LayoutTestFonts.Measurer.MeasureRunWidth(text, properties)).IsEqualTo(word).Within(pointsPerPixel);
    }

    // Whether each is set with ligatures under document defaults that do not name them, that ask for
    // standardContextual as Word's own template does, and that say none.
    public static IEnumerable<(string Body, bool Unsaid, bool Asked, bool None)> Ladder() =>
    [
        (Bare(), false, true, false),
        (Paragraph(), false, true, false),
        (Paragraph(runProperties: """<w:color w:val="FF0000"/>"""), false, true, false),
        (Paragraph(runProperties: Ligatures("standard")), true, true, true),
        (Paragraph(runProperties: Ligatures("none")), false, false, false),
        (Paragraph(runProperties: Ligatures("contextual")), false, false, false),
        (Paragraph(runProperties: Ligatures("historical")), false, false, false),
        (Paragraph(runProperties: Ligatures("discretional")), false, false, false),
        (Paragraph(runProperties: Ligatures("all")), true, true, true),
        (Paragraph(runProperties: figures), false, true, false),
        (Bare("Liga"), true, true, true),
        (Paragraph("Liga"), true, true, true),
        (Bare("LigaChild"), true, true, true),
        (Bare("LigaNone"), false, false, false),
        (Paragraph("LigaNone"), false, false, false),
        (Paragraph("LigaNone", Ligatures("standard")), true, true, true),
        (Paragraph("Liga", Ligatures("none")), false, false, false),
        (Bare("Contextual"), false, false, false),
        (Bare("Figures"), false, true, false),
        (Paragraph(runProperties: """<w:rStyle w:val="LigaChar"/>"""), true, true, true),
        (Paragraph(runProperties: """<w:rStyle w:val="NoneChar"/>"""), false, false, false),
        (Paragraph("Liga", """<w:rStyle w:val="NoneChar"/>"""), false, false, false),
        (Paragraph("LigaNone", """<w:rStyle w:val="LigaChar"/>"""), true, true, true),
        (Table("LigaTable", Bare()), true, true, true),
        (Table("NoneTable", Bare()), false, false, false),
        (Table("LigaTable", Bare("LigaNone")), false, false, false)
    ];

    [Test]
    [MethodDataSource(nameof(Ladder))]
    public async Task Ligatures_come_down_the_style_ladder(string body, bool unsaid, bool asked, bool none)
    {
        foreach (var (defaults, ligatures) in new[]
                 {
                     ("", unsaid),
                     (Ligatures("standardContextual"), asked),
                     (Ligatures("none"), none)
                 })
        {
            await AssertWidth(Parse(body, defaults), ligatures ? 139.8 : 146.4);
            await AssertWidth(Parse(body, defaults, kern: 2), ligatures ? 138 : 142.2);
            await AssertWidth(Parse(body, defaults, mode: 14), 146.4);
            await AssertWidth(Parse(body, defaults, mode: 14, kern: 2), 142.2);
        }
    }

    [Test]
    public async Task A_document_with_no_styles_has_none()
    {
        await Assert.That(Parse(Bare(), null).Ligatures).IsEqualTo(LigatureMode.None);
        await Assert.That(Parse($"<w:p><w:r><w:rPr/><w:t>{text}</w:t></w:r></w:p>", null).Ligatures).IsEqualTo(LigatureMode.None);
    }

    public static IEnumerable<string> Kinds() =>
    [
        "standard",
        "contextual",
        "historical",
        "discretional",
        "standardContextual",
        "standardHistorical",
        "contextualHistorical",
        "standardDiscretional",
        "contextualDiscretional",
        "historicalDiscretional",
        "standardContextualHistorical",
        "standardContextualDiscretional",
        "standardHistoricalDiscretional",
        "contextualHistoricalDiscretional"
    ];

    // The value is the kinds it switches on, one after another.
    [Test]
    [MethodDataSource(nameof(Kinds))]
    public async Task Each_value_names_its_kinds(string value)
    {
        var mode = Parse(Paragraph(runProperties: Ligatures(value))).Ligatures;
        foreach (var kind in new[]
                 {
                     LigatureMode.Standard,
                     LigatureMode.Contextual,
                     LigatureMode.Historical,
                     LigatureMode.Discretional
                 })
        {
            await Assert.That(mode.HasFlag(kind)).IsEqualTo(value.Contains(kind.ToString(), StringComparison.OrdinalIgnoreCase));
        }
    }
}
