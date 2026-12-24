/// <summary>
/// Lays out documents built as the 2026-12-25 probes of text frames and of text beside floats were:
/// 10pt Arial on single lines with no spacing, on a Letter page with 1in margins and the header and
/// footer 0.5in from the edge. A line is 11.5pt, the text runs from 72 to 540, and a page has 56 lines. The
/// words of <see cref="Words"/> are 30.6pt wide and 33.4 with their space, so thirteen stand on a line.
/// Word's own numbers were read off its XPS, on whose 0.6pt grid it draws.
/// </summary>
static class WrapProbe
{
    const string namespaces =
        """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" """;

    public const float Line = 11.5f;

    /// <summary>word01 to word99.</summary>
    public static string Words { get; } = string.Join(' ', Enumerable.Range(1, 99).Select(_ => $"word{_:00}"));

    public static string Paragraph(string text, string properties = "") =>
        text.StartsWith('<')
            ? $"<w:p><w:pPr>{properties}</w:pPr>{text}</w:p>"
            : $"""<w:p><w:pPr>{properties}</w:pPr><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>""";

    public static string Lines(int count) =>
        string.Concat(Enumerable.Range(1, count).Select(_ => Paragraph($"line {_}")));

    /// <summary>A paragraph in the frame <paramref name="attributes"/> say.</summary>
    public static string Framed(string text, string attributes, string properties = "") =>
        Paragraph(text, $"<w:framePr {attributes}/>{properties}");

    public static byte[] Build(string body, int mode = 15, string? header = null, string? footer = null, string styles = "", string? footnotes = null, string? numbering = null)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            var references = "";
            if (header != null)
            {
                Write(main.AddNewPart<HeaderPart>("header"), $"<w:hdr {namespaces}>{header}</w:hdr>");
                references += """<w:headerReference w:type="default" r:id="header"/>""";
            }

            if (footer != null)
            {
                Write(main.AddNewPart<FooterPart>("footer"), $"<w:ftr {namespaces}>{footer}</w:ftr>");
                references += """<w:footerReference w:type="default" r:id="footer"/>""";
            }

            if (footnotes != null)
            {
                Write(main.AddNewPart<FootnotesPart>("footnotes"), $"""<w:footnotes {namespaces}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>{footnotes}</w:footnotes>""");
            }

            if (numbering != null)
            {
                Write(main.AddNewPart<NumberingDefinitionsPart>("numbering"), $"<w:numbering {namespaces}>{numbering}</w:numbering>");
            }

            Write(
                main.AddNewPart<StyleDefinitionsPart>("styles"),
                $"""
                 <w:styles {namespaces}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault>
                 <w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
                 <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>{styles}</w:styles>
                 """);
            Write(
                main.AddNewPart<DocumentSettingsPart>("settings"),
                $"""<w:settings {namespaces}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>""");
            Write(
                main,
                $"""
                 <w:document {namespaces}><w:body>{body}<w:sectPr>{references}<w:pgSz w:w="12240" w:h="15840"/>
                 <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>
                 """);
        }

        return stream.ToArray();
    }

    public static IReadOnlyList<LaidOutPage> Layout(string body, int mode = 15, string? header = null, string? footer = null, string styles = "", string? footnotes = null, string? numbering = null) =>
        Layout(new DocumentParser().Parse(new MemoryStream(Build(body, mode, header, footer, styles, footnotes, numbering))));

    public static IReadOnlyList<LaidOutPage> Layout(ParsedDocument document) =>
        new Fragmenter(new(LayoutTestFonts.Resolve, compatibility: document.Compatibility), document.Compatibility)
            .Layout(
                document.Elements, document.PageSettings, document.Header, document.Footer,
                document.FirstPageHeader, document.FirstPageFooter, document.EvenPageHeader, document.EvenPageFooter, DocumentNotes.From(document))
            .Pages;

    /// <summary>The lines with text of a page, down it and then across.</summary>
    public static List<PlacedLine> TextLines(LaidOutPage page) =>
    [
        .. page.Items
            .OfType<PlacedLine>()
            .Where(_ => TextOf(_).Length > 0)
            .OrderBy(_ => _.Y)
            .ThenBy(_ => _.X)
    ];

    public static string TextOf(PlacedLine line) =>
        string.Concat(line.Runs.Select(_ => _.Text)).Trim();

    /// <summary>The first line of a page that reads <paramref name="text"/> or starts with it.</summary>
    public static PlacedLine LineOf(LaidOutPage page, string text) =>
        TextLines(page).First(_ => TextOf(_).StartsWith(text, StringComparison.Ordinal));

    static void Write(OpenXmlPart part, string xml)
    {
        if (xml.Contains($"r:embed=\"{WrapDrawing.PictureId}\"", StringComparison.Ordinal))
        {
            var picture = part.AddNewPart<ImagePart>("image/png", WrapDrawing.PictureId);
            using var image = picture.GetStream(FileMode.Create);
            image.Write(WrapDrawing.Pixel);
        }

        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }
}
