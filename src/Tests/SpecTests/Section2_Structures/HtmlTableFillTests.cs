/// <summary>
/// What fills an HTML table, a row and a cell. The <c>bgcolor</c> attribute and a table's own fill were not read. The
/// expectations are what Word 16 draws for the same markup but where a test says otherwise (2026-12-24,
/// docs/html-import.md).
/// </summary>
public class HtmlTableFillTests
{
    static TableElement Table(string html) =>
        HtmlParser.Parse(html).OfType<TableElement>().Single();

    // Each cell's fill, "-" where it has none: rows parted by semicolons.
    static string Fills(string html) =>
        string.Join(
            "; ",
            Table(html).Rows.Select(_ => string.Join(' ', _.Cells.Select(cell => cell.Properties.BackgroundColorHex ?? "-"))));

    static IReadOnlyList<PlacedItem> Laid(string html) =>
        new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(HtmlParser.Parse(html), new())
            .Pages[0]
            .Items;

    [Test]
    [Arguments("<table><tr><td bgcolor=\"#ff0000\">a</td><td>b</td></tr></table>", "FF0000 -")]
    [Arguments("<table><tr bgcolor=\"red\"><td>a</td><td>b</td></tr><tr><td>c</td></tr></table>", "FF0000 FF0000; -")]
    [Arguments("<table bgcolor=\"red\"><tr><td>a</td><td>b</td></tr></table>", "FF0000 FF0000")]
    [Arguments("<table><tr><td bgcolor=\"FF0000\">a</td></tr></table>", "FF0000")]
    [Arguments("<table style=\"background-color:red\"><tr><td>a</td></tr></table>", "FF0000")]
    [Arguments("<table style=\"background:red\"><tr><td>a</td></tr></table>", "FF0000")]
    [Arguments("<table><tr><td style=\"background:url(x.png) no-repeat red\">a</td></tr></table>", "FF0000")]
    public async Task AFill_IsRead(string html, string expected) =>
        await Assert.That(Fills(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<table bgcolor=\"red\"><tr bgcolor=\"green\"><td bgcolor=\"blue\">a</td><td>b</td></tr><tr><td>c</td></tr></table>", "0000FF 008000; FF0000")]
    [Arguments("<table><tr><td bgcolor=\"red\" style=\"background-color:blue\">a</td></tr></table>", "0000FF")]
    [Arguments("<table><tr bgcolor=\"red\" style=\"background-color:blue\"><td>a</td></tr></table>", "0000FF")]
    [Arguments("<table><tr><td bgcolor=\"red\" style=\"background-color:nonsense\">a</td></tr></table>", "FF0000")]
    public async Task TheNearestFill_IsInFront(string html, string expected) =>
        await Assert.That(Fills(html)).IsEqualTo(expected);

    // Word reads six hex digits and the sixteen names HTML began with; these are colours in every browser.
    [Test]
    [Arguments("<table><tr><td bgcolor=\"#F00\">a</td></tr></table>", "FF0000")]
    [Arguments("<table><tr><td style=\"background-color:rgb(255, 0, 0)\">a</td></tr></table>", "FF0000")]
    public async Task AColourWordDoesNotRead_IsOne(string html, string expected) =>
        await Assert.That(Fills(html)).IsEqualTo(expected);

    // Word paints no fill of a row group's.
    [Test]
    public async Task ARowGroupsFill_IsBehindItsRows() =>
        await Assert.That(Fills("<table bgcolor=\"red\"><thead bgcolor=\"blue\"><tr><td>a</td></tr></thead><tbody><tr><td>b</td></tr></tbody></table>")).IsEqualTo("0000FF; FF0000");

    // Word leaves a hole in a filled table, white to the page, where a cell says it is transparent.
    [Test]
    public async Task ATransparentCell_ShowsWhatIsBehindIt() =>
        await Assert.That(Fills("<table bgcolor=\"red\"><tr><td style=\"background-color:transparent\">a</td></tr></table>")).IsEqualTo("FF0000");

    [Test]
    [Arguments("<table><tr><td bgcolor=\"nonsense\">a</td></tr></table>")]
    [Arguments("<table><tr><td bgcolor=\"\">a</td></tr></table>")]
    [Arguments("<table><tr><td style=\"background:none\">a</td></tr></table>")]
    [Arguments("<table><tr><td>a</td></tr></table>")]
    public async Task WhatIsNoColour_FillsNothing(string html) =>
        await Assert.That(Fills(html)).IsEqualTo("-");

    // The table's own fill is between the cells and round them too, out to its frame; a row's or a cell's is not.
    [Test]
    public async Task ATablesFill_IsBetweenItsCells()
    {
        var row = Laid("<table bgcolor=\"red\" cellspacing=20 border=1><tr><td>a</td><td bgcolor=\"lime\">b</td></tr></table>").OfType<PlacedTableRow>().Single();
        await Assert.That(row.Gaps.All(_ => _.ColorHex == "FF0000")).IsTrue();
        await Assert.That(row.Gaps.Min(_ => _.X)).IsEqualTo(row.X);
        await Assert.That(row.Gaps.Max(_ => _.X + _.Width)).IsEqualTo(row.X + row.Width).Within(0.01f);
        await Assert.That(row.Gaps.All(_ => _.Y.Equals(row.Y) && _.Height.Equals(row.Height))).IsTrue();
        await Assert.That(row.Cells.First(_ => _.Content.Count > 0).X - row.X).IsGreaterThan(10);
    }

    [Test]
    [Arguments("<table cellspacing=20><tr bgcolor=\"red\"><td bgcolor=\"lime\">b</td></tr></table>")]
    [Arguments("<table bgcolor=\"red\" cellspacing=0><tr><td>b</td></tr></table>")]
    [Arguments("<table bgcolor=\"red\" style=\"border-collapse:collapse\"><tr><td>b</td></tr></table>")]
    public async Task WithNothingBetween_ThereIsNoGapToFill(string html) =>
        await Assert.That(Laid(html).OfType<PlacedTableRow>().Single().Gaps).IsEmpty();

    // The gaps beside a cell merged down are filled as far as it goes, and every row's meet.
    [Test]
    public async Task ATablesFill_GoesDownBesideAMergedCell()
    {
        var rows = Laid("<table bgcolor=\"red\" cellspacing=20 border=1><tr><td rowspan=2>a<br>a</td><td>b</td></tr><tr><td>c</td></tr></table>").OfType<PlacedTableRow>().ToList();
        var top = rows[0].Y;
        var bottom = rows[^1].Y + rows[^1].Height;
        var gaps = rows.SelectMany(_ => _.Gaps).ToList();
        var left = gaps.Where(_ => _.X.Equals(rows[0].X)).ToList();
        await Assert.That(left.Min(_ => _.Y)).IsEqualTo(top);
        await Assert.That(left.Max(_ => _.Y + _.Height)).IsEqualTo(bottom).Within(0.01f);

        var right = gaps.Where(_ => !_.X.Equals(rows[0].X)).OrderBy(_ => _.Y).ToList();
        await Assert.That(right.Count).IsEqualTo(2);
        await Assert.That(right[0].Y + right[0].Height).IsEqualTo(right[1].Y).Within(0.01f);
    }

    // A table standing in the middle of a tall cell is moved down whole, what is between its cells included.
    [Test]
    public async Task ATablesFill_MovesWithTheTable()
    {
        const string inner = "<table bgcolor=\"red\"><tr><td>a</td></tr></table>";
        var row = Laid($"<table><tr><td>{inner}</td><td>b<br>b<br>b<br>b<br>b<br>b</td></tr></table>").OfType<PlacedTableRow>().Single();
        var nested = row.Cells[0].Content.OfType<PlacedTableRow>().Single();
        await Assert.That(nested.Y).IsGreaterThan(row.Cells[0].Y + 10);
        await Assert.That(nested.Gaps.Single().Y).IsEqualTo(nested.Y);
    }

    // The fill between the cells is the table's in the HTML written out too.
    [Test]
    public async Task ATablesFill_IsExportedOnTheTable()
    {
        var html = await HtmlDocument.LoadAsync("<table bgcolor=\"red\" cellspacing=20><tr><td>a</td><td bgcolor=\"lime\">b</td></tr></table>");
        var table = html.ExportToHtml().Split("<table")[1].Split('>')[0];
        await Assert.That(table).Contains("background-color: #ff0000");
    }
}
