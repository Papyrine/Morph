/// <summary>
/// How wide an HTML table and its cells are. A table's <c>width</c> attribute was not read, and a cell's width was
/// taken as its content's, where Word takes both as the whole box. The widths are Word 16's for the same markup but
/// where a test says otherwise (2026-12-24, docs/html-import.md).
/// </summary>
public class HtmlTableWidthTests
{
    const string row = "<tr><td>a</td><td>b</td></tr>";

    // A4 with 1in margins, a text column 451.3pt wide.
    static readonly PageSettings page = new()
    {
        WidthPoints = 595.3,
        HeightPoints = 841.9,
        MarginTop = 72,
        MarginBottom = 72,
        MarginLeft = 72,
        MarginRight = 72
    };

    static TableElement Table(string html) =>
        HtmlParser.Parse(html).OfType<TableElement>().Single();

    static List<PlacedTableRow> Laid(string html) =>
        new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(HtmlParser.Parse(html), page)
            .Pages[0]
            .Items
            .OfType<PlacedTableRow>()
            .ToList();

    [Test]
    [Arguments("width=400", 300)]
    [Arguments("width=200", 150)]
    [Arguments("width=\"400\"", 300)]
    [Arguments("style=\"width:400px\"", 300)]
    [Arguments("style=\"width:300pt\"", 300)]
    [Arguments("width=200 style=\"width:400px\"", 300)]
    [Arguments("width=400 cellpadding=20 border=8 cellspacing=10", 300)]
    public async Task AWidth_IsTheTablesWholeBox(string attributes, double expected)
    {
        await Assert.That(Table($"<table {attributes}>{row}</table>").Properties.PreferredWidthPoints).IsEqualTo(expected);
        await Assert.That((double) Laid($"<table {attributes}>{row}</table>")[0].Width).IsEqualTo(expected).Within(0.01);
    }

    // The table hangs out of the text column at both ends, and its share is of the two together.
    [Test]
    [Arguments("width=\"100%\" border=1", 457.3)]
    [Arguments("width=\"80%\" border=1", 365.9)]
    [Arguments("width=\"50%\" border=1", 228.7)]
    [Arguments("style=\"width:80%\" border=1", 365.9)]
    [Arguments("width=\"100%\" border=1 cellpadding=0 cellspacing=0", 452.8)]
    [Arguments("width=\"50%\" border=1 cellpadding=0 cellspacing=0", 226.4)]
    public async Task APercentage_IsOfTheColumnAndTheOverhang(string attributes, double expected) =>
        await Assert.That((double) Laid($"<table {attributes}>{row}</table>")[0].Width).IsEqualTo(expected).Within(0.1);

    // Word reads no attribute with a unit; HTML has the number count whatever follows it, as every browser does.
    [Test]
    [Arguments("width=\"400px\"", 300)]
    [Arguments("width=\" 400 \"", 300)]
    [Arguments("width=\"400.5\"", 300.375)]
    public async Task AnAttributeWithMoreThanANumber_IsTheNumber(string attribute, double expected) =>
        await Assert.That(Table($"<table {attribute}>{row}</table>").Properties.PreferredWidthPoints).IsEqualTo(expected);

    [Test]
    [Arguments("width=\"*\"")]
    [Arguments("width=0")]
    [Arguments("width=\"-400\"")]
    [Arguments("width=junk")]
    [Arguments("style=\"width:auto\"")]
    [Arguments("style=\"width:-400px\"")]
    public async Task WhatIsNoWidth_LeavesTheTableToItsContent(string attribute)
    {
        var properties = Table($"<table {attribute}>{row}</table>").Properties;
        await Assert.That(properties.PreferredWidthPoints).IsNull();
        await Assert.That(properties.PreferredWidthFraction).IsNull();
        await Assert.That(properties.FillContainer).IsFalse();
    }

    // The box is 150pt whatever is in it, where a browser adds a CSS padding to a CSS width.
    [Test]
    [Arguments("width=200")]
    [Arguments("style=\"width:200px\"")]
    [Arguments("style=\"width:200px;padding:0\"")]
    [Arguments("style=\"width:200px;padding:16px\"")]
    [Arguments("style=\"width:200px;padding:40px\"")]
    [Arguments("width=400 style=\"width:200px\"")]
    public async Task ACellsWidth_IsItsWholeBox(string attributes)
    {
        var cells = Laid($"<table><tr><td {attributes}>a</td><td>b</td></tr></table>")[0].Cells;
        await Assert.That((double) cells.First(_ => _.Content.Count > 0).Width).IsEqualTo(150).Within(0.01);
    }

    // Its column has the spacing on both sides of the box besides, and the table's edge once more: Word's grid has
    // 152.25pt for the first column at the default spacing of 1.5.
    [Test]
    [Arguments("", 152.25, 151.5, 152.25)]
    [Arguments("cellspacing=20", 168, 162, 168)]
    [Arguments("cellspacing=0", 150, 150, 150)]
    [Arguments("style=\"border-collapse:collapse\"", 150, 150, 150)]
    public async Task AColumn_IsTheBoxAndItsSpacing(string attributes, double first, double middle, double last)
    {
        const string cell = "<td width=200>a</td>";
        var cells = Table($"<table {attributes}><tr>{cell}{cell}{cell}</tr></table>").Rows[0].Cells;
        await Assert.That(cells[0].Properties.WidthPoints).IsEqualTo(first);
        await Assert.That(cells[1].Properties.WidthPoints).IsEqualTo(middle);
        await Assert.That(cells[2].Properties.WidthPoints).IsEqualTo(last);
    }

    [Test]
    public async Task ACellAcrossColumns_TouchesTheEdgesItReaches()
    {
        var rows = Table("<table><tr><td colspan=2 width=200>a</td><td>b</td></tr><tr><td>c</td><td colspan=2 width=200>d</td></tr><tr><td colspan=3 width=200>e</td></tr></table>").Rows;
        await Assert.That(rows[0].Cells[0].Properties.WidthPoints).IsEqualTo(152.25);
        await Assert.That(rows[1].Cells[1].Properties.WidthPoints).IsEqualTo(152.25);
        await Assert.That(rows[2].Cells[0].Properties.WidthPoints).IsEqualTo(153);
    }

    // A width on a row is nothing, in Word or in HTML.
    [Test]
    public async Task ARowsWidth_IsLeft() =>
        await Assert.That(Table("<table><tr width=400><td>a</td></tr></table>").Rows[0].Cells[0].Properties.WidthPoints).IsNull();

    // CSS padding on the table pads its cells, at 0.75pt a pixel and a side at a time over the attribute.
    [Test]
    [Arguments("style=\"padding:40px\"", 30, 30, 30, 30)]
    [Arguments("cellpadding=5 style=\"padding-left:40px;padding-top:80px\"", 60, 3, 3, 30)]
    [Arguments("cellpadding=5", 3, 3, 3, 3)]
    [Arguments("", 0.75, 0.75, 0.75, 0.75)]
    public async Task ATablesPadding_IsItsCells(string attributes, double top, double right, double bottom, double left) =>
        await Assert.That(Table($"<table {attributes}>{row}</table>").Properties.DefaultCellPadding).IsEqualTo(new CellSpacing(top, right, bottom, left));
}
