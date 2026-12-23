/// <summary>
/// How a slide's table is laid out, where PowerPoint's rules are not Word's. Measured on PowerPoint 16's
/// export of tables with rows of 10 and 40pt under lines of 0, 1, 6 and 12pt (2026-12-24).
/// </summary>
public class SlideTableLayoutTests
{
    [Test]
    [Arguments(0)]
    [Arguments(6)]
    [Arguments(12)]
    public async Task ARow_IsAsHighAsItSays_WhateverItsBorders(int width)
    {
        var rows = Rows(Cell(Lines(width)), Cell(Lines(width)));

        // TestDeck's rows are 20pt, and a line of 10pt text with its margins is less
        await Assert.That(rows[0].Height).IsEqualTo(20f).Within(0.01f);
        await Assert.That(rows[1].Y).IsEqualTo(20f).Within(0.01f);
        await Assert.That(rows[1].Height).IsEqualTo(20f).Within(0.01f);
    }

    [Test]
    public async Task ACell_KeepsItsOwnMargins()
    {
        var rows = Rows(Cell("", """marT="254000" """) + Cell(""));

        var cells = rows[0].Cells;
        await Assert.That(cells[0].Content[0].Y).IsGreaterThanOrEqualTo(20f);
        await Assert.That(cells[1].Content[0].Y).IsLessThan(5f);
    }

    [Test]
    public async Task AnEdge_IsCentredOnItsLine_AtItsOwnWidth()
    {
        var rows = Rows(Cell(Lines(1)));

        var cell = rows[0].Cells[0];
        var lines = BorderStroke.CellEdgeLines(rows[0], cell, cell.Borders!, onGrid: false);

        await Assert.That(lines.Select(_ => _.Thickness).Distinct()).IsEquivalentTo([1d]);
        await Assert.That(lines.Where(_ => _.Horizontal).Select(_ => _.At)).IsEquivalentTo([0d, 20d]);
        await Assert.That(lines.Where(_ => !_.Horizontal).Select(_ => _.At)).IsEquivalentTo([0d, 100d]);
    }

    static List<PlacedTableRow> Rows(params string[] rows)
    {
        // Named "No Style, No Grid", so that what is under test alone draws a line
        var columns = Enumerable.Repeat(100, rows[0].Split("</a:tc>").Length - 1).ToArray();
        using var stream = TestDeck.Build(new TestSlide(TestDeck.Table("", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", columns, rows)));
        var deck = PowerPointConverter.Parse(stream, null);
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, deck.Compatibility).Layout(deck.Elements, deck.PageSettings);
        return laidOut.Pages[0].Items.OfType<PlacedTableRow>().ToList();
    }

    static string Lines(int width) =>
        width == 0
            ? ""
            : string.Concat(new[] {"lnL", "lnR", "lnT", "lnB"}.Select(_ =>
                $"""<a:{_} w="{width * 12700}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:{_}>"""));

    static string Cell(string lines, string margins = "") =>
        $"""<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1000"/><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr {margins}>{lines}</a:tcPr></a:tc>""";
}
