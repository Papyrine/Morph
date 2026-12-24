/// <summary>
/// Builds the small documents Word was asked about run effects with (2026-12-24): one face and size for the
/// document, no spacing, on a Letter page with 1in margins, in a compatibility mode of choice.
/// </summary>
static class TextEffectDocument
{
    public const double Left = 72;
    public const double Top = 72;

    public static byte[] Build(string body, string styles = "", string font = "Arial", double size = 72, int mode = 15, string defaults = "", string eastAsia = "", string section = "")
    {
        var asian = eastAsia == "" ? font : eastAsia;
        return RawDocx.Build(
            $"""{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="720" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{section}</w:sectPr>""",
            $"""<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{asian}" w:cs="{font}"/><w:sz w:val="{size * 2}"/><w:szCs w:val="{size * 2}"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/>{defaults}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>{styles}""",
            $"""<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat>""");
    }

    public static string Run(string text, string properties = "") =>
        $"""<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";

    public static string Paragraph(string runs, string properties = "") =>
        $"<w:p><w:pPr>{properties}</w:pPr>{runs}</w:p>";

    public static string Style(string kind, string id, string runProperties, string basedOn = "") =>
        $"""<w:style w:type="{kind}" w:customStyle="1" w:styleId="{id}"><w:name w:val="{id}"/>{(basedOn == "" ? "" : $"<w:basedOn w:val=\"{basedOn}\"/>")}<w:rPr>{runProperties}</w:rPr></w:style>""";

    public static ParsedDocument Parse(byte[] docx)
    {
        using var stream = new MemoryStream(docx);
        return new DocumentParser().Parse(stream);
    }

    /// <summary>The runs of the document's first paragraph.</summary>
    public static IReadOnlyList<Run> Runs(byte[] docx) =>
        Parse(docx).Elements.OfType<ParagraphElement>().First().Runs;

    /// <summary>The first page's lines, top to bottom.</summary>
    public static List<PlacedLine> Lines(byte[] docx)
    {
        var document = Parse(docx);
        return new Fragmenter(new(LayoutTestFonts.Resolve, compatibility: document.Compatibility), document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages[0].Items.OfType<PlacedLine>()
            .ToList();
    }
}
