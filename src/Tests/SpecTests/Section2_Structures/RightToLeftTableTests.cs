using static PixelProbe;

/// <summary>
/// A table whose columns run from right to left (<c>w:bidiVisual</c>) is its left-to-right self seen in a
/// mirror: placed from the right margin, its first column there, its left border the right one. Read off
/// Word 16's XPS of the same tables (<c>_probe_rtlpixels</c>, <c>_probe_bidi</c> and <c>_probe_bidimore</c>,
/// 2026-12-27). Morph laid them out from the left.
/// </summary>
public class RightToLeftTableTests
{
    const string flag = "<w:bidiVisual/>";
    const string center = """<w:jc w:val="center"/>""";
    const string right = """<w:jc w:val="right"/>""";
    const string indent = """<w:tblInd w:w="200" w:type="dxa"/>""";

    /// <summary>
    /// The first cell stands at the right, an indent is from there, and an alignment to the right, the far
    /// side, puts the table at the left. To two pixels of Word's grid: it rounds a mirrored table's rules by a
    /// rule of its own, which is not known.
    /// </summary>
    [Test]
    [Arguments(15, 0, "", new[] {751d, 576}, new double[0])]
    [Arguments(15, 4, "", new[] {751d, 576}, new[] {566d, 742, 900})]
    [Arguments(15, 24, "", new[] {746d, 572}, new[] {560d, 736, 894})]
    [Arguments(15, 4, indent, new[] {734d, 559}, new[] {550d, 725, 883})]
    [Arguments(15, 4, center, new[] {528d, 352}, new[] {343d, 519, 677})]
    [Arguments(15, 24, center, new[] {526d, 350}, new[] {339d, 514, 673})]
    [Arguments(15, 4, right, new[] {304d, 129}, new[] {120d, 295, 454})]
    [Arguments(15, 24, right, new[] {304d, 129}, new[] {118d, 293, 452})]
    [Arguments(12, 0, "", new[] {751d, 576}, new double[0])]
    [Arguments(12, 4, "", new[] {751d, 576}, new[] {568d, 742, 901})]
    [Arguments(12, 24, "", new[] {751d, 576}, new[] {566d, 740, 899})]
    [Arguments(12, 4, indent, new[] {744d, 569}, new[] {560d, 735, 893})]
    [Arguments(12, 4, center, new[] {528d, 352}, new[] {343d, 519, 678})]
    [Arguments(12, 24, center, new[] {528d, 352}, new[] {341d, 516, 676})]
    [Arguments(12, 4, right, new[] {295d, 120}, new[] {111d, 286, 444})]
    [Arguments(12, 24, right, new[] {295d, 120}, new[] {109d, 284, 442})]
    public async Task ItIsPlacedFromTheRight(int mode, int border, string place, double[] texts, double[] rules)
    {
        var table = Table(border, flag, place: place);
        await Assert.That(Off(Texts(mode, table), texts)).IsLessThanOrEqualTo(2);
        await Assert.That(Off(Rules(mode, table), rules)).IsLessThanOrEqualTo(2);
    }

    /// <summary>
    /// A cell's margins keep their sides: with 50 twips at the left and 200 at the right, the text starts 50
    /// from its cell's left as in any other table.
    /// </summary>
    [Test]
    [Arguments(15, "", new[] {746d, 570}, new[] {566d, 742, 900})]
    [Arguments(12, "", new[] {747d, 572}, new[] {568d, 742, 901})]
    [Arguments(12, """<w:tblInd w:w="0" w:type="dxa"/>""", new[] {751d, 576}, new[] {572d, 747, 905})]
    public async Task ItsCellsMarginsKeepTheirSides(int mode, string place, double[] texts, double[] rules)
    {
        var table = Table(4, flag, place: place, margins: (50, 200));
        await Assert.That(Off(Texts(mode, table), texts)).IsLessThanOrEqualTo(2);
        await Assert.That(Off(Rules(mode, table), rules)).IsLessThanOrEqualTo(2);
    }

    /// <summary>In a cell it stands from the right of the cell's text.</summary>
    [Test]
    [Arguments(15, "", new[] {412d, 370}, new[] {361d, 403, 444})]
    [Arguments(15, """<w:tblInd w:w="100" w:type="dxa"/>""", new[] {403d, 362}, new[] {352d, 394, 435})]
    [Arguments(12, "", new[] {411d, 370}, new[] {361d, 403, 444})]
    [Arguments(12, """<w:tblInd w:w="100" w:type="dxa"/>""", new[] {403d, 361}, new[] {353d, 394, 435})]
    public async Task InACell_ItStandsFromTheCellsRight(int mode, string place, double[] texts, double[] rules)
    {
        var inner = Table(4, flag, place: place, width: """<w:tblW w:w="1000" w:type="dxa"/>""", columns: [500, 500]);
        var table = Table(4, inner: inner);

        await Assert.That(Off([.. Texts(mode, table).Where(_ => _ is > 340 and < 440)], texts)).IsLessThanOrEqualTo(2);
        await Assert.That(Off([.. Rules(mode, table).Where(_ => _ is > 340 and < 450)], rules)).IsLessThanOrEqualTo(2);
    }

    /// <summary>In a header it stands where it would on the page (<c>_probe_rtlheader12</c> and 15).</summary>
    [Test]
    [Arguments(15, "")]
    [Arguments(15, indent)]
    [Arguments(12, "")]
    [Arguments(12, indent)]
    public async Task InAHeader_ItStandsAsOnThePage(int mode, string place)
    {
        var table = Table(24, flag, place: place);

        await Assert.That(Texts(mode, "", header: table)).IsEquivalentTo(Texts(mode, table));
    }

    /// <summary>The space between cells that stand apart is mirrored with them.</summary>
    [Test]
    public async Task CellsThatStandApart_AreMirrored()
    {
        const string apart = """<w:tblCellSpacing w:w="200" w:type="dxa"/>""";
        var plain = Rows(12, Table(4, place: apart)).Single().Cells;
        var mirrored = Rows(12, Table(4, flag, place: apart)).Single().Cells;
        var wide = plain[^1].X + plain[^1].Width - plain[0].X;

        for (var index = 0; index < plain.Count; index++)
        {
            await Assert.That((double) mirrored[index].Width).IsEqualTo(plain[index].Width).Within(0.01);
            await Assert.That((double) (mirrored[0].X + mirrored[0].Width - mirrored[index].X - mirrored[index].Width)).IsEqualTo(plain[index].X - plain[0].X).Within(0.01);
        }

        await Assert.That((double) (mirrored[0].X + mirrored[0].Width - mirrored[^1].X)).IsEqualTo(wide).Within(0.01);
    }

    // How far the furthest of the pixels found is from Word's
    static double Off(double[] found, double[] words)
    {
        if (found.Length != words.Length)
        {
            return double.PositiveInfinity;
        }

        return found.Zip(words).Select(_ => Math.Abs(_.First - _.Second)).DefaultIfEmpty().Max();
    }

    /// <summary>
    /// A floating one stands at the side of the page it names, as any other does, with its first column at the
    /// right of it.
    /// </summary>
    [Test]
    [Arguments("left", 129)]
    [Arguments("right", 575)]
    public async Task AFloatingOne_StandsAtTheSideItNames(string side, double leftmost)
    {
        var texts = Texts(15, Table(4, $"""{Floating($"""w:tblpXSpec="{side}" """)}{flag}"""));

        await Assert.That(texts[0]).IsGreaterThan(texts[1]);
        await Assert.That(texts[1]).IsEqualTo(leftmost).Within(2);
    }

    static string Borders(string name, int left, int right, int insideV) =>
        $"""<w:{name}><w:left w:val="single" w:sz="{left}" w:space="0" w:color="FF0000"/><w:right w:val="single" w:sz="{right}" w:space="0" w:color="0000FF"/><w:insideV w:val="single" w:sz="{insideV}" w:space="0" w:color="00AA00"/></w:{name}>""";

    static string Cell(string text, int width, string properties = "") =>
        $"""<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{properties}</w:tcPr>{Line(text)}</w:tc>""";

    // Three columns of 50, 100 and 150pt, a 6pt red rule at the left of the table and a 3pt blue one at its right
    static string Uneven(string rows, string properties = flag) =>
        $"""
         <w:tbl><w:tblPr>{properties}<w:tblW w:w="6000" w:type="dxa"/>{Borders("tblBorders", 48, 24, 12)}<w:tblLayout w:type="fixed"/></w:tblPr>
         <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>
         """;

    static readonly string plainRow = $"<w:tr>{Cell("a", 1000)}{Cell("b", 2000)}{Cell("c", 3000)}</w:tr>";

    /// <summary>The border Word calls left is drawn at the right, the table's and a cell's alike.</summary>
    [Test]
    public async Task ItsLeftBorderIsDrawnAtTheRight()
    {
        var cells = Rows(15, Uneven(plainRow)).Single().Cells;

        await Assert.That(string.Join(", ", cells.Select(Sides))).IsEqualTo("1.5 6, 1.5 1.5, 3 1.5");

        var own = Cell("b", 2000, """<w:tcBorders><w:left w:val="single" w:sz="36" w:space="0" w:color="FF00FF"/></w:tcBorders>""");
        var row = Rows(15, Uneven($"<w:tr>{Cell("a", 1000)}{own}{Cell("c", 3000)}</w:tr>")).Single();

        await Assert.That(row.Cells[1].Borders!.Right.WidthPoints).IsEqualTo(4.5);
        await Assert.That(row.Cells[1].Borders!.Left.WidthPoints).IsEqualTo(1.5);
        await Assert.That(row.Cells[1].X).IsLessThan(row.Cells[0].X);

        static string Sides(PlacedCell cell) =>
            FormattableString.Invariant($"{cell.Borders!.Left.WidthPoints} {cell.Borders.Right.WidthPoints}");
    }

    /// <summary>The columns a row leaves out before its first cell are at the right, and those after it at the left.</summary>
    [Test]
    public async Task TheColumnsARowLeavesOut_AreMirroredToo()
    {
        var rows = Rows(
                15,
                Uneven(
                    $"""
                     {plainRow}
                     <w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>{Cell("d", 2000)}{Cell("e", 3000)}</w:tr>
                     <w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>{Cell("f", 1000)}{Cell("g", 2000)}</w:tr>
                     """))
            .ToList();

        await Assert.That(rows[1].Cells.Select(_ => _.X)).IsEquivalentTo([rows[0].Cells[1].X, rows[0].Cells[2].X]);
        await Assert.That(rows[2].Cells.Select(_ => _.X)).IsEquivalentTo([rows[0].Cells[0].X, rows[0].Cells[1].X]);
        await Assert.That(rows[0].Cells[0].X).IsGreaterThan(rows[0].Cells[1].X);
    }

    /// <summary>A cell over several columns, or several rows, covers its columns from the right.</summary>
    [Test]
    public async Task AMergedCell_CoversItsColumnsFromTheRight()
    {
        var rows = Rows(
                15,
                Uneven(
                    $"""
                     {plainRow}
                     <w:tr>{Cell("d", 3000, """<w:gridSpan w:val="2"/>""")}{Cell("e", 3000, """<w:vMerge w:val="restart"/>""")}</w:tr>
                     <w:tr>{Cell("f", 1000)}{Cell("g", 2000)}{Cell("", 3000, "<w:vMerge/>")}</w:tr>
                     """))
            .ToList();
        var first = rows[0].Cells;
        var spanning = rows[1].Cells[0];
        var merged = rows[1].Cells.Single(_ => _.Content.OfType<PlacedLine>().Any(line => line.Runs.Any(run => run.Text == "e")));

        await Assert.That(spanning.X).IsEqualTo(first[1].X);
        await Assert.That((double) (spanning.X + spanning.Width)).IsEqualTo(first[0].X + first[0].Width).Within(0.01);
        await Assert.That(merged.X).IsEqualTo(first[2].X);
        await Assert.That(merged.X).IsLessThan(spanning.X);
        await Assert.That((double) merged.Height).IsEqualTo(rows[1].Height + rows[2].Height).Within(0.01);
    }

    /// <summary>
    /// A row taller than a page is parted between two, and both parts have its first cell at the right.
    /// </summary>
    [Test]
    public async Task ARowOverTwoPages_IsMirroredOnBoth()
    {
        var lines = string.Concat(Enumerable.Repeat(Line("b"), 50));
        var rows = Rows(15, Uneven($"""<w:tr>{Cell("a", 1000)}<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{lines}</w:tc>{Cell("c", 3000)}</w:tr>""")).ToList();

        await Assert.That(rows.Count).IsEqualTo(2);
        await Assert.That(rows[1].Cells.Select(_ => _.X)).IsEquivalentTo(rows[0].Cells.Select(_ => _.X));
        await Assert.That(rows[1].Cells[0].X).IsGreaterThan(rows[1].Cells[1].X);
    }

    /// <summary>Word goes by the table's own switch: one in its style turns nothing round.</summary>
    [Test]
    public async Task OneInATableStyle_IsPassedOver()
    {
        var styles = $"""<w:style w:type="table" w:styleId="Rtl"><w:name w:val="Rtl"/><w:tblPr>{flag}</w:tblPr></w:style>""";

        await Assert.That(IsRightToLeft("""<w:tblStyle w:val="Rtl"/>""")).IsFalse();
        await Assert.That(IsRightToLeft(flag)).IsTrue();
        await Assert.That(IsRightToLeft("""<w:bidiVisual w:val="0"/>""")).IsFalse();

        bool IsRightToLeft(string properties) =>
            RawDocx.Parse(RawDocx.Build(Uneven(plainRow, properties), styles: styles)).Elements.OfType<TableElement>().Single().Properties.IsRightToLeft;
    }

    static string Html(string body) =>
        HtmlExporter.Export(
            RawDocx.Parse(RawDocx.Build(body)),
            new()
            {
                EmitDocument = false
            });

    /// <summary>
    /// In HTML the table's direction turns its columns round and each cell turns its own text back, since what is
    /// in a cell reads from the left unless its paragraphs say otherwise.
    /// </summary>
    [Test]
    [Arguments("", "margin-left: auto; margin-right: 4.6pt")]
    [Arguments(right, "\"margin-right: auto")]
    [Arguments(center, "margin-left: auto; margin-right: auto")]
    public async Task InHtml_TheTableReadsFromTheRight(string alignment, string style)
    {
        var place = alignment == "" ? indent : alignment;
        var html = Html(Table(4, flag, place: place));

        await Assert.That(html).Contains("<table dir=\"rtl\"");
        await Assert.That(html).Contains(style);
        await Assert.That(html.Split("<td dir=\"ltr\"").Length - 1).IsEqualTo(2);
        await Assert.That(Html(Table(4, place: place))).DoesNotContain(" dir=");
    }
}
