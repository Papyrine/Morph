/// <summary>
/// The columns of an automatic table that its cells state no width for are sized to their text, and the
/// grid moves nothing. Every number is Word's own, read over COM (Word 16, 2026-12-24) from the same
/// markup: 11pt Calibri between margins of 5.4pt, on a text column of 468pt.
/// </summary>
public class TableColumnFitTests
{
    const string styles =
        """
        <w:docDefaults>
          <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
          <w:pPrDefault><w:pPr/></w:pPrDefault>
        </w:docDefaults>
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
        <w:style w:type="table" w:default="1" w:styleId="TableNormal">
          <w:name w:val="Normal Table"/>
          <w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>
        </w:style>
        <w:style w:type="table" w:customStyle="1" w:styleId="Fixed">
          <w:name w:val="Fixed"/><w:basedOn w:val="TableNormal"/>
          <w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
        </w:style>
        """;

    const string settings =
        """
        <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>
        """;

    const string sentence = "The quick brown fox jumps over the lazy dog and runs on through the field to the river bank where it rests for a while before going home again at last";

    /// <summary>
    /// "Alpha" beside "Bravo two" on a grid of 200 + 200pt, under each way a table can state its width.
    /// </summary>
    [Test]
    [Arguments("""<w:tblW w:w="0" w:type="auto"/>""", 36.55, 56.5)]
    [Arguments("", 36.55, 56.5)]
    [Arguments("""<w:tblW w:w="0" w:type="dxa"/>""", 36.55, 56.5)]
    [Arguments("""<w:tblStyle w:val="Fixed"/><w:tblW w:w="0" w:type="auto"/>""", 36.55, 56.5)]
    [Arguments("""<w:tblW w:w="5000" w:type="pct"/>""", 183.85, 284.15)]
    [Arguments("""<w:tblW w:w="2500" w:type="pct"/>""", 91.9, 142.1)]
    [Arguments("""<w:tblW w:w="6000" w:type="dxa"/>""", 117.85, 182.15)]
    [Arguments("""<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>""", 200, 200)]
    public Task NoCellStatesAWidth(string properties, double first, double second) =>
        Fits(Table(properties, [4000, 4000], [Cell("Alpha"), Cell("Bravo two")]), first, second);

    /// <summary>A cell of no width says so as an absent <c>w:tcW</c> does; one of 0pt keeps its column to its longest word.</summary>
    [Test]
    [Arguments("""<w:tcW w:w="0" w:type="auto"/>""", 36.55, 56.5)]
    [Arguments("""<w:tcW w:w="4000" w:type="auto"/>""", 36.55, 56.5)]
    [Arguments("""<w:tcW w:w="0" w:type="dxa"/>""", 36.55, 36.7)]
    [Arguments("""<w:tcW w:w="4000" w:type="dxa"/>""", 200, 200)]
    public Task ACellOfNoWidth(string width, double first, double second) =>
        Fits(Table(auto, [4000, 4000], [Cell("Alpha", width), Cell("Bravo two", width)]), first, second);

    /// <summary>
    /// One column stated 150pt: it keeps that while the others take what is left, and gives way itself
    /// only when they are down to their longest words.
    /// </summary>
    [Test]
    [Arguments(auto, 150, 56.5, 36.75)]
    [Arguments("""<w:tblW w:w="8000" w:type="dxa"/>""", 150, 151.45, 98.55)]
    [Arguments("""<w:tblW w:w="12000" w:type="dxa"/>""", 150, 272.65, 177.35)]
    [Arguments("""<w:tblW w:w="2500" w:type="pct"/>""", 150, 47.25, 36.75)]
    [Arguments("""<w:tblW w:w="4000" w:type="dxa"/>""", 126.55, 36.7, 36.75)]
    [Arguments("""<w:tblW w:w="2000" w:type="dxa"/>""", 36.55, 36.7, 36.75)]
    public Task OneColumnStatesAWidth(string properties, double first, double second, double third) =>
        Fits(
            Table(properties, [3000, 3000, 3000], [Cell("Alpha", Points(3000)), Cell("Bravo two"), Cell("Three")]),
            first,
            second,
            third);

    /// <summary>A share of an automatic table makes the table as wide as its text and the others' need.</summary>
    [Test]
    [Arguments(auto, 2500, 93.25, 56.5, 36.75)]
    [Arguments(auto, 500, 36.55, 199.3, 129.65)]
    [Arguments(auto, 4500, 394.55, 36.7, 36.75)]
    [Arguments("""<w:tblW w:w="5000" w:type="pct"/>""", 1000, 93.6, 226.85, 147.55)]
    [Arguments("""<w:tblW w:w="8000" w:type="dxa"/>""", 2500, 200, 121.2, 78.8)]
    public Task OneColumnStatesAShare(string properties, int fiftieths, double first, double second, double third) =>
        Fits(
            Table(
                properties,
                [3000, 3000, 3000],
                [Cell("Alpha", $"""<w:tcW w:w="{fiftieths}" w:type="pct"/>"""), Cell("Bravo two"), Cell("Three")]),
            first,
            second,
            third);

    /// <summary>Text that does not fit the text column is squeezed between its longest word and its one line.</summary>
    [Test]
    public async Task LongText()
    {
        await Fits(Table(auto, [4000, 4000], [Cell("Alpha"), Cell(sentence)]), 36.55, 431.45);
        await Fits(Table(auto, [4000, 4000], [Cell(sentence), Cell($"{sentence} {sentence}")]), 169.1, 298.9);
        await Fits(Table(auto, [3000, 3000, 3000], [Cell("Alpha"), Cell(sentence, Points(3000)), Cell(sentence)]), 36.55, 150, 281.45);
    }

    /// <summary>A spanned cell widens its columns in proportion to what they already are.</summary>
    [Test]
    public async Task ASpannedCell()
    {
        const string heading = "A spanning heading over two";
        const string two = """<w:gridSpan w:val="2"/>""";
        await Fits(
            Table(auto, [3000, 3000, 3000], [Cell(heading, two), Cell("C")], [Cell("Alpha"), Cell("Bravo two"), Cell("Three")]),
            55.3,
            85.45,
            36.75);
        await Fits(
            Table(auto, [3000, 3000, 3000], [Cell(heading, two), Cell("C")], [Cell("Alpha"), Cell(""), Cell("Three")]),
            107.9,
            32.85,
            36.75);
        await Fits(
            Table(auto, [3000, 3000, 3000], [Cell("Alpha", Points(6000) + two), Cell("C")], [Cell("One"), Cell("Two"), Cell("Three")]),
            148.75,
            151.25,
            36.75);
    }

    /// <summary>
    /// Columns stated by spanned cells alone are the size of what those state, and do not grow to the text
    /// column: 300 + 150pt over 150 + 300pt.
    /// </summary>
    [Test]
    public Task ColumnsStatedBySpansAlone_DoNotGrow() =>
        Fits(
            Table(
                auto,
                [3000, 3000, 3000],
                [Cell("Alpha", Points(6000) + """<w:gridSpan w:val="2"/>"""), Cell("C", Points(3000))],
                [Cell("One", Points(3000)), Cell("Two", Points(6000) + """<w:gridSpan w:val="2"/>""")]),
            150,
            150,
            150);

    /// <summary>
    /// The indents beside a line are part of what its column holds: of the widest line, and of the longest
    /// word where that is all the column is given.
    /// </summary>
    [Test]
    [Arguments("""w:left="400" w:firstLine="300" w:right="200" """, null, 128.1)]
    [Arguments("""w:left="1000" """, 200, 86.55)]
    [Arguments("""w:right="1000" """, 200, 86.55)]
    [Arguments("""w:left="1000" w:hanging="1000" """, 200, 85.05)]
    [Arguments("""w:left="400" w:hanging="200" """, 200, 55.05)]
    public Task Indents(string indent, int? stated, double first) =>
        Fits(
            Table(
                auto,
                [4000, 4000],
                [
                    Raw(
                        $"""<w:p><w:pPr><w:ind {indent}/></w:pPr><w:r><w:t>Alpha two three</w:t></w:r></w:p>""",
                        stated is { } twips ? Points(twips) : ""),
                    Cell("Bravo two")
                ]),
            first,
            56.5);

    /// <summary>A nested table counts for what its own cells state or hold, not for its grid.</summary>
    [Test]
    [Arguments(auto, "", null, 94.45)]
    [Arguments("""<w:tblW w:w="5000" w:type="pct"/>""", "", null, 94.45)]
    [Arguments("""<w:tblLayout w:type="fixed"/>""", "", null, 94.45)]
    [Arguments("""<w:tblW w:w="4000" w:type="dxa"/>""", "", null, 210.8)]
    [Arguments(auto, """<w:tcW w:w="2000" w:type="dxa"/>""", null, 210.8)]
    [Arguments(auto, """<w:tcW w:w="2000" w:type="dxa"/>""", 200, 74.6)]
    [Arguments("""<w:tblW w:w="4000" w:type="dxa"/>""", "", 200, 210.8)]
    public Task ANestedTable(string properties, string width, int? stated, double first) =>
        Fits(
            Table(
                auto,
                [4000, 4000],
                [
                    Raw(
                        Table(properties, [2000, 2000], [Cell("Inner", width), Cell("One two", width)]) + "<w:p/>",
                        stated is { } twips ? Points(twips) : ""),
                    Cell("Bravo two")
                ]),
            first,
            56.5);

    /// <summary><c>w:noWrap</c> keeps a cell to one line where its column states no width, and only there.</summary>
    [Test]
    public async Task NoWrap()
    {
        var words = sentence[..40];
        await Fits(Table(auto, [4000, 4000], [Cell(words, "<w:noWrap/>"), Cell(sentence)]), 190.95, 277.05);
        await Fits(Table(auto, [4000, 4000], [Cell(words), Cell(sentence)]), 113.55, 354.45);
        await Fits(Table(auto, [4000, 4000], [Cell(words, Points(2000) + "<w:noWrap/>"), Cell("Bravo two")]), 100, 56.5);
    }

    /// <summary>
    /// Text set down the column takes its lines' height of it, the paragraphs' spacing included, whatever
    /// the row's height. Word makes a line 0.67pt taller than Morph's.
    /// </summary>
    [Test]
    [Arguments("", 24.9)]
    [Arguments("""<w:spacing w:after="200"/>""", 34.9)]
    [Arguments("""<w:spacing w:before="200"/>""", 34.9)]
    public async Task VerticalText(string spacing, double first)
    {
        var vertical = Raw(
            $"""<w:p><w:pPr>{spacing}</w:pPr><w:r><w:t>Alpha two</w:t></w:r></w:p>""",
            """<w:textDirection w:val="btLr"/>""");
        var widths = Widths(Table(auto, [4000, 4000], [vertical, Cell("Bravo two")]));
        await Assert.That((double) widths[0]).IsEqualTo(first).Within(0.7);
        await Assert.That((double) widths[1]).IsEqualTo(56.5).Within(0.2);
    }

    const string auto = """<w:tblW w:w="0" w:type="auto"/>""";

    static string Points(int twips) =>
        $"""<w:tcW w:w="{twips}" w:type="dxa"/>""";

    static string Cell(string text, string properties = "") =>
        Raw($"""<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>""", properties);

    static string Raw(string content, string properties) =>
        $"<w:tc><w:tcPr>{properties}</w:tcPr>{content}</w:tc>";

    static string Table(string properties, int[] grid, params string[][] rows) =>
        $"""
         <w:tbl>
           <w:tblPr>{properties}</w:tblPr>
           <w:tblGrid>{string.Concat(grid.Select(_ => $"""<w:gridCol w:w="{_}"/>"""))}</w:tblGrid>
           {string.Concat(rows.Select(_ => $"<w:tr>{string.Concat(_)}</w:tr>"))}
         </w:tbl>
         """;

    static float[] Widths(string table)
    {
        var body = $"""{table}<w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>""";
        var document = RawDocx.Parse(RawDocx.Build(body, styles, settings));
        var element = document.Elements.OfType<TableElement>().Single();
        return TableLayout.CalculateColumnWidths(
            element,
            TableLayout.GetColumnCount(element),
            (float) document.PageSettings.ContentWidth,
            LayoutTestFonts.Measurer);
    }

    static async Task Fits(string table, params double[] expected)
    {
        var widths = Widths(table);
        await Assert.That(widths.Length).IsEqualTo(expected.Length);
        for (var i = 0; i < expected.Length; i++)
        {
            await Assert.That((double) widths[i]).IsEqualTo(expected[i]).Within(0.2);
        }
    }
}
