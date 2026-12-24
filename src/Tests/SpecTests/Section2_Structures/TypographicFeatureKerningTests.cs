/// <summary>
/// The runs that Word does not kern by a font's old <c>kern</c> table: those that ask for a typographic
/// feature in compatibility mode 15 (<see cref="RunProperties.HasTypographicFeatures"/>). The cases are the
/// probe's own, eight <c>AV</c> of 24pt Garamond each, whose ends stand 221.4pt from their starts in Word 16
/// where the table is used and 259.8pt where it is not (Range.Information, 2026-12-24).
/// </summary>
public class TypographicFeatureKerningTests
{
    const string namespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\"";
    const string text = "AVAVAVAVAVAVAVAV";
    const string ligatures = """<w14:ligatures w14:val="standard"/>""";
    const string noLigatures = """<w14:ligatures w14:val="none"/>""";
    const string figures = """<w14:numForm w14:val="oldStyle"/>""";
    const string set = """<w14:stylisticSets><w14:styleSet w14:id="1"/></w14:stylisticSets>""";

    static readonly string styles =
        """<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>""" +
        Style("paragraph", "Liga", "Normal", ligatures) +
        Style("paragraph", "LigaChild", "Liga", "") +
        Style("paragraph", "LigaNone", "Normal", noLigatures) +
        Style("paragraph", "Figures", "Normal", figures) +
        Style("paragraph", "Set", "Normal", set) +
        Style("paragraph", "Alternates", "Normal", "<w14:cntxtAlts/>") +
        Style("character", "LigaChar", null, ligatures) +
        Style("character", "LigaCharChild", "LigaChar", "") +
        Style("character", "NoneChar", null, noLigatures) +
        Style("table", "LigaTable", null, ligatures);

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

    static RunProperties Parse(string body, string defaults = "", int mode = 15, string font = "Garamond")
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {namespaces}><w:body>{body}</w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles =
            [
                with($"""<w:styles {namespaces}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}"/><w:kern w:val="2"/><w:sz w:val="48"/>{defaults}</w:rPr></w:rPrDefault></w:docDefaults>{styles}</w:styles>""")
            ];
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

    static Task AssertKerned(RunProperties properties, bool kerned) =>
        AssertWidth(properties, kerned ? 221.4 : 259.8);

    // Whether each is kerned under document defaults that name no feature, ligatures, and old-style figures.
    public static IEnumerable<(string Body, bool Plain, bool Ligatures, bool Figures)> Cascade() =>
    [
        (Paragraph(), true, false, false),
        (Bare(), true, false, false),
        (Paragraph(runProperties: noLigatures), true, true, false),
        (Paragraph(runProperties: ligatures), false, false, false),
        // What says "default", or switches a feature off, asks for nothing, and takes back only its own.
        (Paragraph(runProperties: """<w14:numForm w14:val="default"/>"""), true, false, true),
        (Paragraph(runProperties: """<w14:numSpacing w14:val="default"/>"""), true, false, false),
        (Paragraph(runProperties: """<w14:cntxtAlts w14:val="0"/>"""), true, false, false),
        (Paragraph(runProperties: "<w14:stylisticSets/>"), true, false, false),
        (Paragraph(runProperties: """<w14:stylisticSets><w14:styleSet w14:id="1" w14:val="0"/></w14:stylisticSets>"""), true, false, false),
        (Paragraph("Liga"), false, false, false),
        (Bare("Liga"), false, false, false),
        (Paragraph("Liga", noLigatures), true, true, false),
        (Paragraph("LigaChild"), false, false, false),
        (Paragraph("LigaNone"), true, true, false),
        (Bare("LigaNone"), true, true, false),
        (Paragraph("Figures"), false, false, false),
        (Paragraph("Figures", """<w14:numForm w14:val="default"/>"""), true, false, true),
        (Paragraph("Figures", noLigatures), false, false, false),
        (Paragraph("Set", "<w14:stylisticSets/>"), true, false, false),
        (Paragraph("Alternates", """<w14:cntxtAlts w14:val="0"/>"""), true, false, false),
        (Paragraph(runProperties: """<w:rStyle w:val="LigaChar"/>"""), false, false, false),
        (Paragraph(runProperties: """<w:rStyle w:val="LigaCharChild"/>"""), false, false, false),
        (Paragraph("Liga", """<w:rStyle w:val="NoneChar"/>"""), true, true, false),
        (Paragraph(runProperties: $"""<w:rStyle w:val="LigaChar"/>{noLigatures}"""), true, true, false),
        ($"""<w:tbl><w:tblPr><w:tblStyle w:val="LigaTable"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>{Paragraph()}</w:tc></w:tr></w:tbl>""", false, false, false)
    ];

    [Test]
    [MethodDataSource(nameof(Cascade))]
    public async Task Each_feature_comes_down_the_style_ladder_by_itself(string body, bool plain, bool underLigatures, bool underFigures)
    {
        await AssertKerned(Parse(body), plain);
        await AssertKerned(Parse(body, """<w14:ligatures w14:val="standardContextual"/>"""), underLigatures);
        await AssertKerned(Parse(body, figures), underFigures);
    }

    public static IEnumerable<string> Features() =>
    [
        ligatures,
        """<w14:ligatures w14:val="historical"/>""",
        noLigatures + figures,
        figures,
        noLigatures + """<w14:numSpacing w14:val="tabular"/>""",
        noLigatures + set,
        noLigatures + "<w14:cntxtAlts/>"
    ];

    // Tracked text has no ligatures, and asking for them there asks for nothing. The tracking of the sixteen
    // letters is not in the width measured.
    [Test]
    [Arguments(ligatures, 20, 237.6)]
    [Arguments(ligatures, 1, 222.6)]
    [Arguments(ligatures, -10, 213.6)]
    [Arguments("""<w14:ligatures w14:val="all"/>""", 20, 237.6)]
    [Arguments("", 20, 237.6)]
    [Arguments(figures, 20, 276)]
    [Arguments(ligatures + figures, 20, 276)]
    public async Task A_tracked_run_that_asks_for_ligatures_alone_is_kerned_as_one_that_does_not(string feature, int twentieths, double word) =>
        await AssertWidth(Parse(Paragraph(runProperties: $"""<w:spacing w:val="{twentieths}"/>{feature}""")), word - text.Length * twentieths / 20d);

    // Any feature will do, but only in mode 15, and a font whose GPOS kerns the text goes on being kerned
    // by that.
    [Test]
    [MethodDataSource(nameof(Features))]
    public async Task A_run_with_any_feature_is_kerned_by_GPOS_alone(string feature)
    {
        await AssertWidth(Parse(Paragraph(runProperties: feature)), 259.8);
        await AssertWidth(Parse(Paragraph(runProperties: feature), font: "Franklin Gothic Book"), 205.8);
        await AssertWidth(Parse(Paragraph(runProperties: feature), font: "Calibri"), 204);
        foreach (var mode in new[]
                 {
                     12,
                     14
                 })
        {
            await AssertWidth(Parse(Paragraph(runProperties: feature), mode: mode), 221.4);
            await AssertWidth(Parse(Paragraph(runProperties: feature), mode: mode, font: "Franklin Gothic Book"), 191.4);
            await AssertWidth(Parse(Paragraph(runProperties: feature), mode: mode, font: "Calibri"), 204);
        }
    }
}
