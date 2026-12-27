/// <summary>
/// Documents as the <c>_probe_cells</c> 1 to 7 probes were built (2026-12-24) and where the layout puts what
/// is in them, in pixels of Word's 120-dpi grid from the page's left, so a test reads as Word's XPS did:
/// a Letter page with 1in margins, so that the text column is pixels 120 to 900, and cells of one letter.
/// </summary>
static class PixelProbe
{
    /// <summary>A two-column table of 95.15 + 104.85pt under a border of so many eighths of a point.</summary>
    public static string Table(
        int border = 0,
        string position = "",
        string width = """<w:tblW w:w="4000" w:type="dxa"/>""",
        string place = "",
        string layout = """<w:tblLayout w:type="fixed"/>""",
        int[]? columns = null,
        (int Left, int Right)? margins = null,
        string? cellWidth = null,
        string inner = "")
    {
        columns ??= [1903, 2097];
        var (left, right) = margins ?? (108, 108);
        var cells = columns.Select((column, index) => Cell(column, cellWidth, index == 1 ? inner : ""));
        return $"""
                <w:tbl><w:tblPr>{position}{width}{place}{Borders(border)}{layout}
                <w:tblCellMar><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tblCellMar></w:tblPr>
                {Grid(columns)}<w:tr>{string.Concat(cells)}</w:tr></w:tbl>
                """;
    }

    public static string Floating(string position, string anchor = "margin") =>
        $"""<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="{anchor}" {position} w:tblpY="1"/>""";

    public static string Percent(int fiftieths) =>
        $"""<w:tblW w:w="{fiftieths}" w:type="pct"/>""";

    public static string Line(string text, string properties = "") =>
        $"""<w:p><w:pPr>{properties}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r></w:p>""";

    /// <summary>Where every line's text starts, those of the page's header first.</summary>
    public static double[] Texts(int mode, string body, int margin = 1440, string header = "") =>
        [.. Placed(mode, body, margin, header).OfType<PlacedLine>().Where(_ => _.Runs.Any(run => run.Text.Trim() != "")).Select(_ => Pixel(_.Runs[0].X))];

    /// <summary>Where every vertical rule starts, each once.</summary>
    public static double[] Rules(int mode, string body, int margin = 1440) =>
    [
        .. Rows(mode, body, margin)
            .SelectMany(row => row.Cells.SelectMany(_ => _.Borders is { } borders ? BorderStroke.CellEdgeLines(row, _, borders, onGrid: true) : []))
            .Where(_ => !_.Horizontal)
            .Select(_ => Pixel(_.At - _.Thickness / 2))
            .Distinct()
            .Order()
    ];

    /// <summary>Where each cell's shading starts and ends.</summary>
    public static (double From, double To)[] Fills(int mode, string body, int margin = 1440) =>
    [
        .. Rows(mode, body, margin)
            .SelectMany(row => row.Cells.Select(_ => BorderStroke.CellShadingSpan(row, _, onGrid: true)))
            .Select(_ => (Pixel(_.X), Pixel(_.X + _.Width)))
    ];

    public static IEnumerable<PlacedTableRow> Rows(int mode, string body, int margin = 1440) =>
        Placed(mode, body, margin).OfType<PlacedTableRow>();

    static IEnumerable<PlacedItem> Placed(int mode, string body, int margin, string header = "")
    {
        var document = Parse(mode, body, margin, header);
        return new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings, document.Header)
            .Pages
            .SelectMany(_ => Within(_.Items));
    }

    static IEnumerable<PlacedItem> Within(IEnumerable<PlacedItem> items)
    {
        foreach (var item in items)
        {
            yield return item;
            var inner = item switch
            {
                PlacedTableRow row => row.Cells.SelectMany(_ => _.Content),
                PlacedClipGroup group => group.Items,
                _ => []
            };
            foreach (var below in Within(inner))
            {
                yield return below;
            }
        }
    }

    static ParsedDocument Parse(int mode, string body, int margin, string header)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            var reference = "";
            if (header != "")
            {
                Write(main.AddNewPart<HeaderPart>("header"), $"<w:hdr {space}>{header}<w:p/></w:hdr>");
                reference = """<w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="header"/>""";
            }

            Write(
                main,
                $"""<w:document {space}><w:body>{body}<w:p/><w:sectPr>{reference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="1440" w:bottom="720" w:left="{margin}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>""");
            Write(
                main.AddNewPart<DocumentSettingsPart>(),
                $"""<w:settings {space}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>""");
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    const string space = """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" """;

    static string Cell(int column, string? stated, string inner) =>
        $"""<w:tc><w:tcPr>{stated ?? $"""<w:tcW w:w="{column}" w:type="dxa"/>"""}<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/></w:tcPr>{inner}{Line("H")}</w:tc>""";

    static string Grid(int[] columns) =>
        $"<w:tblGrid>{string.Concat(columns.Select(_ => $"""<w:gridCol w:w="{_}"/>"""))}</w:tblGrid>";

    static string Borders(int size) =>
        size == 0
            ? ""
            : $"<w:tblBorders>{string.Concat(new[] {"top", "left", "bottom", "right", "insideH", "insideV"}.Select(_ => $"""<w:{_} w:val="single" w:sz="{size}" w:space="0" w:color="000000"/>"""))}</w:tblBorders>";

    // A whole pixel reads as one: positions are floats.
    static double Pixel(double points) =>
        Math.Round(points / 0.6, 2);

    static void Write(OpenXmlPart part, string xml)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }
}
