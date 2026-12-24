/// <summary>
/// Every length in WordprocessingML may carry its own unit (<c>ST_UniversalMeasure</c>, ECMA-376 Part 1
/// §22.9.2.15) in place of a number of twips, and Word writes them all in points when it saves a Strict
/// file. Each measure the parser reads is checked by its page: written in points it must give the bytes
/// it gives in twips, and other bytes than without it, so that reading neither does not pass.
/// </summary>
public class MeasureWithUnitTests
{
    const string text = "<w:r><w:t>Some words long enough to run over the end of a line, so that spacing and indents show in the page.</w:t></w:r>";
    const string cell = "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>A cell of a table whose words fill lines</w:t></w:r></w:p></w:tc>";
    const string autoCell = "<w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc>";

    const string paragraph = $"<w:p>{text}</w:p>";

    public static IEnumerable<Func<(string Name, string Twips, string With, string Without, string Part)>> Measures()
    {
        // A measure of a section
        yield return () => Section("page width", "8000", "<w:pgSz w:w=\"{0}\" w:h=\"15840\"/>");
        yield return () => Section("page height", "4000", "<w:pgSz w:w=\"12240\" w:h=\"{0}\"/>");
        foreach (var side in (string[]) ["top", "right", "bottom", "left"])
        {
            yield return () => Section($"margin {side}", "3000", $"<w:pgMar {Margins(side)}/>", $"<w:pgMar {Margins()}/>");
        }

        yield return () => Section("negative top margin", "-3000", $"<w:pgMar {Margins("top")}/>", $"<w:pgMar {Margins()}/>");
        yield return () => Section("gutter", "1000", $"<w:pgMar {Margins("gutter")}/>", $"<w:pgMar {Margins()}/>");
        yield return () => Section("column space", "2000", "<w:cols w:num=\"2\" w:space=\"{0}\"/>", "<w:cols w:num=\"2\"/>");
        yield return () => Section("line number distance", "600", "<w:lnNumType w:countBy=\"1\" w:distance=\"{0}\"/>", "<w:lnNumType w:countBy=\"1\"/>");

        // Of a paragraph
        yield return () => Paragraph("spacing before", "400", "<w:spacing w:before=\"{0}\"/>");
        yield return () => Paragraph("spacing after", "400", "<w:spacing w:after=\"{0}\"/>");
        yield return () => Paragraph("line spacing", "360", "<w:spacing w:line=\"{0}\"/>");
        yield return () => Paragraph("line spacing exact", "500", "<w:spacing w:line=\"{0}\" w:lineRule=\"exact\"/>");
        yield return () => Paragraph("line spacing at least", "500", "<w:spacing w:line=\"{0}\" w:lineRule=\"atLeast\"/>");
        yield return () => Paragraph("indent left", "700", "<w:ind w:left=\"{0}\"/>");
        yield return () => Paragraph("indent right", "700", "<w:ind w:right=\"{0}\"/>");
        yield return () => Paragraph("indent start", "700", "<w:ind w:start=\"{0}\"/>");
        yield return () => Paragraph("indent end", "700", "<w:ind w:end=\"{0}\"/>");
        yield return () => Paragraph("first line", "700", "<w:ind w:firstLine=\"{0}\"/>");
        yield return () => Paragraph("hanging", "700", "<w:ind w:left=\"1000\" w:hanging=\"{0}\"/>", "<w:ind w:left=\"1000\"/>");

        // Of a run
        yield return () => Run("character spacing", "60", "<w:spacing w:val=\"{0}\"/>");

        // Of a table
        yield return () => Table("grid column", "4000", "<w:tblLayout w:type=\"fixed\"/>", "<w:gridCol w:w=\"{0}\"/><w:gridCol w:w=\"2000\"/>", withoutGrid: "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>", cells: autoCell + autoCell);
        yield return () => Table("table width", "7000", "<w:tblW w:w=\"{0}\" w:type=\"dxa\"/>", cells: autoCell + autoCell);
        yield return () => Table("table indent", "900", "<w:tblInd w:w=\"{0}\" w:type=\"dxa\"/>");
        yield return () => Table("cell spacing", "100", "<w:tblCellSpacing w:w=\"{0}\" w:type=\"dxa\"/>");
        yield return () => Table("table x", "2000", "<w:tblpPr w:tblpX=\"{0}\" w:tblpY=\"3000\" w:horzAnchor=\"page\" w:vertAnchor=\"page\"/>", without: "<w:tblpPr w:tblpY=\"3000\" w:horzAnchor=\"page\" w:vertAnchor=\"page\"/>");
        yield return () => Table("table y", "2000", "<w:tblpPr w:tblpX=\"3000\" w:tblpY=\"{0}\" w:horzAnchor=\"page\" w:vertAnchor=\"page\"/>", without: "<w:tblpPr w:tblpX=\"3000\" w:horzAnchor=\"page\" w:vertAnchor=\"page\"/>");
        foreach (var side in (string[]) ["top", "left", "bottom", "right", "start", "end"])
        {
            yield return () => Table($"cell margin {side}", "900", $"<w:tblCellMar><w:{side} w:w=\"{{0}}\" w:type=\"dxa\"/></w:tblCellMar>");
        }

        yield return () => Table("cell width", "3000", "", cells: cell.Replace("2000", "{0}") + cell, withoutCells: cell + cell);
        yield return () => Table("row height", "3000", "", row: "<w:trPr><w:trHeight w:val=\"{0}\"/></w:trPr>");

        // Of a style and of the document's defaults
        yield return () => Style("style spacing", "400", "<w:pPr><w:spacing w:before=\"{0}\" w:line=\"{0}\"/></w:pPr>");
        yield return () => Style("style line spacing exact", "500", "<w:pPr><w:spacing w:line=\"{0}\" w:lineRule=\"exact\"/></w:pPr>");
        yield return () => Style("style indent", "700", "<w:pPr><w:ind w:start=\"{0}\" w:end=\"{0}\"/></w:pPr>");
        yield return () => Style("style tab", "3000", "<w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"{0}\"/></w:tabs></w:pPr>");
        yield return () => Style("style character spacing", "60", "<w:rPr><w:spacing w:val=\"{0}\"/></w:rPr>");
        yield return () => ("default spacing", "400", Body(paragraph + paragraph), Body(paragraph + paragraph), "styles:<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after=\"{0}\" w:line=\"{0}\"/><w:ind w:start=\"{0}\"/></w:pPr></w:pPrDefault></w:docDefaults>");

        // Of the document
        yield return () => ("default tab stop", "1500", TabbedBody, TabbedBody, "settings:<w:defaultTabStop w:val=\"{0}\"/>");

        // Of a list
        yield return () => ("list indent", "1440", ListBody, ListBody, "numbering:<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:pPr><w:ind w:start=\"{0}\" w:hanging=\"{0}\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");
    }

    static string TabbedBody => Body("<w:p><w:r><w:tab/><w:t>Tabbed</w:t></w:r></w:p>");

    static string ListBody => Body($"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>{text}</w:p>");

    [Test]
    [MethodDataSource(nameof(Measures))]
    public async Task A_measure_in_points_is_the_one_in_twips(string name, string twips, string with, string without, string part)
    {
        var points = (double.Parse(twips, CultureInfo.InvariantCulture) / 20).ToString(CultureInfo.InvariantCulture) + "pt";

        var inTwips = Pdf(with, part, twips);

        await Assert.That(Pdf(with, part, points)).IsEquivalentTo(inTwips);
        await Assert.That(Pdf(without, part, null).SequenceEqual(inTwips)).IsFalse().Because($"the {name} must show in the page");
    }

    // w:tblW and w:tcW as a share of the width: fiftieths of a percent, or a percentage, which is how
    // Word writes both in a Strict file
    [Test]
    public async Task A_width_in_percent_is_the_one_in_fiftieths()
    {
        static string Document(string half, string quarter) =>
            Body(
                $"""
                 <w:tbl><w:tblPr><w:tblW w:w="{half}" w:type="pct"/>{borders}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                 <w:tr><w:tc><w:tcPr><w:tcW w:w="{quarter}" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>
                 """);

        var fiftieths = Pdf(Document("2500", "1250"), "", null);

        await Assert.That(Pdf(Document("50.0%", "25%"), "", null)).IsEquivalentTo(fiftieths);
        await Assert.That(Pdf(Document("0", "0"), "", null).SequenceEqual(fiftieths)).IsFalse();
    }

    // w:w is a percentage, with or without its sign
    [Test]
    public async Task A_character_scale_may_carry_its_percent_sign()
    {
        static string Document(string scale) => Body($"<w:p><w:r><w:rPr><w:w w:val=\"{scale}\"/></w:rPr><w:t>Wide words</w:t></w:r></w:p>");

        var plain = Pdf(Document("150"), "", null);

        await Assert.That(Pdf(Document("150%"), "", null)).IsEquivalentTo(plain);
        await Assert.That(Pdf(Document("100"), "", null).SequenceEqual(plain)).IsFalse();
    }

    // A frame's place is read off the model: one like this is set in the flow
    [Test]
    public async Task A_frame_may_carry_its_units()
    {
        static ParagraphFrame? Frame(string width, string height, string x, string y) =>
            RawDocx.Parse(RawDocx.Build(Body($"<w:p><w:pPr><w:framePr w:w=\"{width}\" w:h=\"{height}\" w:x=\"{x}\" w:y=\"{y}\"/></w:pPr>{text}</w:p>")))
                .Elements
                .FirstParagraph()
                .Properties
                .Frame;

        var frame = Frame("150pt", "50pt", "-10pt", "100pt");

        await Assert.That(frame).IsEqualTo(Frame("3000", "1000", "-200", "2000"));
        await Assert.That((frame!.WidthPoints, frame.HeightPoints, frame.XPoints, frame.YPoints)).IsEqualTo((150, 50, -10, 100));
    }

    // "start" and "end" are a Strict file's names for "left" and "right" (w:jc, w:lvlJc)
    [Test]
    [Arguments("paragraph")]
    [Arguments("style")]
    [Arguments("default")]
    [Arguments("table")]
    [Arguments("list")]
    public async Task Aligned_to_the_end_is_aligned_right(string place)
    {
        byte[] Document(string value)
        {
            var alignment = $"<w:jc w:val=\"{value}\"/>";
            return place switch
            {
                "paragraph" => Pdf(Body($"<w:p><w:pPr>{alignment}</w:pPr>{text}</w:p>"), "", null),
                "style" => Pdf(Body($"<w:p><w:pPr><w:pStyle w:val=\"Measured\"/></w:pPr>{text}</w:p>"), $"styles:<w:style w:type=\"paragraph\" w:styleId=\"Measured\"><w:name w:val=\"Measured\"/><w:pPr>{alignment}</w:pPr></w:style>", ""),
                "default" => Pdf(Body(paragraph), $"styles:<w:docDefaults><w:pPrDefault><w:pPr>{alignment}</w:pPr></w:pPrDefault></w:docDefaults>", ""),
                "table" => Pdf(Body($"<w:tbl><w:tblPr>{alignment}{borders}</w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>{cell}</w:tr></w:tbl><w:p/>"), "", null),
                _ => Pdf(ListBody, $"numbering:<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"{value}\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"720\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>", "")
            };
        }

        var right = Document("right");

        await Assert.That(Document("end")).IsEquivalentTo(right);
        await Assert.That(Document("start")).IsEquivalentTo(Document("left"));
        await Assert.That(Document("left").SequenceEqual(right)).IsFalse();
    }

    // A border's side may be named by the edge the text starts at, which is how a Strict file names a
    // table's and a cell's, and LibreOffice writes a table's in a Transitional one
    [Test]
    [Arguments("tblBorders")]
    [Arguments("tcBorders")]
    public async Task Start_and_end_borders_are_the_left_and_right_ones(string container)
    {
        string Document(string left, string right)
        {
            var sides = $"<w:{container}><w:{left} w:val=\"single\" w:sz=\"24\" w:space=\"4\" w:color=\"FF0000\"/><w:{right} w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"0000FF\"/></w:{container}>";
            var (ofTable, ofCell) = container == "tblBorders" ? (sides, "") : ("", sides);
            return Body($"<w:tbl><w:tblPr>{ofTable}</w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/>{ofCell}</w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>");
        }

        var physical = Pdf(Document("left", "right"), "", null);

        await Assert.That(Pdf(Document("start", "end"), "", null)).IsEquivalentTo(physical);
        await Assert.That(Pdf(Document("top", "bottom"), "", null).SequenceEqual(physical)).IsFalse();
    }

    const string borders = "<w:tblBorders><w:top w:val=\"single\" w:sz=\"4\"/><w:left w:val=\"single\" w:sz=\"4\"/><w:bottom w:val=\"single\" w:sz=\"4\"/><w:right w:val=\"single\" w:sz=\"4\"/><w:insideV w:val=\"single\" w:sz=\"4\"/></w:tblBorders>";

    static string Margins(string? measured = null) =>
        string.Join(
            ' ',
            ((string[]) ["top", "right", "bottom", "left", "header", "footer", "gutter"]).Select(_ =>
                $"w:{_}=\"{(_ == measured ? "{0}" : _ == "gutter" ? "0" : "1440")}\""));

    static string Body(string content) =>
        content + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr>";

    static (string, string, string, string, string) Section(string name, string twips, string with, string without = "") =>
        (name, twips, SectionBody(with), SectionBody(without), "");

    static string SectionBody(string properties) =>
        string.Concat(Enumerable.Repeat(paragraph, 40)) + $"<w:sectPr>{properties}</w:sectPr>";

    static (string, string, string, string, string) Paragraph(string name, string twips, string with, string without = "") =>
        (name, twips,
            Body($"{paragraph}<w:p><w:pPr>{with}</w:pPr>{text}</w:p>{paragraph}"),
            Body($"{paragraph}<w:p><w:pPr>{without}</w:pPr>{text}</w:p>{paragraph}"),
            "");

    static (string, string, string, string, string) Run(string name, string twips, string with) =>
        (name, twips,
            Body($"<w:p><w:r><w:rPr>{with}</w:rPr><w:t>Spaced words</w:t></w:r></w:p>"),
            Body("<w:p><w:r><w:t>Spaced words</w:t></w:r></w:p>"),
            "");

    static (string, string, string, string, string) Style(string name, string twips, string content)
    {
        var body = Body($"{paragraph}<w:p><w:pPr><w:pStyle w:val=\"Measured\"/></w:pPr><w:r><w:tab/></w:r>{text}</w:p>{paragraph}");
        return (name, twips, body, body, $"styles:<w:style w:type=\"paragraph\" w:styleId=\"Measured\"><w:name w:val=\"Measured\"/>{content}</w:style>");
    }

    static (string, string, string, string, string) Table(string name, string twips, string with, string? grid = null, string? withoutGrid = null, string? cells = null, string? withoutCells = null, string row = "", string without = "")
    {
        const string plainGrid = "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>";

        static string Content(string properties, string grid, string row, string cells) =>
            Body($"<w:tbl><w:tblPr>{properties}{borders}</w:tblPr><w:tblGrid>{grid}</w:tblGrid><w:tr>{row}{cells}</w:tr></w:tbl>{paragraph}");

        return (name, twips,
            Content(with, grid ?? plainGrid, row, cells ?? cell + cell),
            Content(without, withoutGrid ?? grid ?? plainGrid, "", withoutCells ?? cells ?? cell + cell),
            "");
    }

    // A null value leaves the named part out, which is the document without the measure
    static byte[] Pdf(string body, string part, string? value)
    {
        string? Part(string name) =>
            value != null && part.StartsWith(name + ":", StringComparison.Ordinal)
                ? part[(name.Length + 1)..].Replace("{0}", value)
                : null;

        using var input = new MemoryStream(RawDocx.Build(body.Replace("{0}", value), Part("styles"), Part("settings"), Part("numbering")));
        return PdfDocumentConverter.ConvertToPdf(
            input,
            new()
            {
                FontDirectory = ProjectFonts.Directory
            });
    }
}
