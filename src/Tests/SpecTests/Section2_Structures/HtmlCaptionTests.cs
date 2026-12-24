using static HtmlReading;

/// <summary>
/// A table's <c>&lt;caption&gt;</c>, which was dropped: a row of its own over the table's others, one cell across
/// every column. The expectations are what Word 16 makes of the same markup but where a test says otherwise
/// (2026-12-24, docs/html-import.md).
/// </summary>
public class HtmlCaptionTests
{
    const string row = "<tr><td>a</td><td>b</td></tr>";

    static TableElement Table(string html) =>
        HtmlParser.Parse(html).OfType<TableElement>().Single();

    [Test]
    [Arguments($"<table><caption>Cap</caption>{row}</table>", "table([Cap]; [a], [b])")]
    [Arguments($"<table>{row}<caption>Cap</caption></table>", "table([Cap]; [a], [b])")]
    [Arguments($"<table><caption><b>Table 1.</b> text</caption>{row}</table>", "table([*Table 1.* text]; [a], [b])")]
    [Arguments($"<table><caption><p>one</p><p>two</p></caption>{row}</table>", "table([one] [two]; [a], [b])")]
    [Arguments($"<table><caption align=bottom>Cap</caption>{row}</table>", "table([a], [b]; [Cap])")]
    [Arguments($"<table><caption align=top>Cap</caption>{row}</table>", "table([Cap]; [a], [b])")]
    [Arguments($"<table><caption></caption>{row}</table>", "table([a], [b])")]
    [Arguments($"<table><caption> </caption>{row}</table>", "table([a], [b])")]
    [Arguments("<table><caption>Cap</caption></table>", "table([Cap])")]
    public async Task ACaption_IsARowOverTheOthers(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // Word goes by the align attribute alone; every browser goes by caption-side, on the caption or on its table.
    [Test]
    [Arguments($"<table><caption style=\"caption-side:bottom\">Cap</caption>{row}</table>", "table([a], [b]; [Cap])")]
    [Arguments($"<table style=\"caption-side:bottom\"><caption>Cap</caption>{row}</table>", "table([a], [b]; [Cap])")]
    [Arguments($"<table><caption align=bottom style=\"caption-side:top\">Cap</caption>{row}</table>", "table([Cap]; [a], [b])")]
    [Arguments($"<table style=\"caption-side:bottom\"><caption style=\"caption-side:top\">Cap</caption>{row}</table>", "table([Cap]; [a], [b])")]
    public async Task ACaptionSide_IsFollowed(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // Word sets a second caption's text over the first's.
    [Test]
    public async Task TwoCaptions_AreARowEach() =>
        await Assert.That(Read($"<table><caption>one</caption><caption align=bottom>two</caption><caption>three</caption>{row}</table>")).IsEqualTo("table([one]; [three]; [a], [b]; [two])");

    [Test]
    [Arguments("<caption>Cap</caption>", "Center")]
    [Arguments("<caption align=left>Cap</caption>", "Center")]
    [Arguments("<caption style=\"text-align:right\">Cap</caption>", "Right")]
    public async Task ACaption_IsCentred(string caption, string expected) =>
        await Assert.That(Table($"<table>{caption}{row}</table>").Rows[0].Cells[0].Content.FirstParagraph().Properties.Alignment.ToString()).IsEqualTo(expected);

    [Test]
    public async Task ACaption_IsSetInItsOwnLook()
    {
        var paragraph = Table($"<table><caption style=\"color:blue;font-size:40px;font-weight:bold;background-color:yellow\">Cap</caption>{row}</table>").Rows[0].Cells[0].Content.FirstParagraph();
        var look = paragraph.Runs[0].Properties;
        await Assert.That(look.ColorHex).IsEqualTo("0000FF");
        await Assert.That(look.FontSizePoints).IsEqualTo(30);
        await Assert.That(look.Bold).IsTrue();
        await Assert.That(paragraph.Properties.BackgroundColorHex).IsEqualTo("FFFF00");
    }

    [Test]
    public async Task ACaption_IsAcrossEveryColumnWithNoRules()
    {
        var table = Table("<table border=1 bgcolor=red><caption>Cap</caption><tr><td colspan=2>a</td><td>b</td></tr></table>");
        var caption = table.Rows[0];
        var cell = caption.Cells.Single();
        await Assert.That(caption.IsCaption).IsTrue();
        await Assert.That(table.Rows[1].IsCaption).IsFalse();
        await Assert.That(cell.Properties.GridSpan).IsEqualTo(3);
        await Assert.That(cell.Properties.Borders!.HasAnyBorder).IsFalse();

        // The table's fill is behind its rows and not its caption, as in a browser. (Word's caption cell is a white
        // hole in a red surround.)
        await Assert.That(cell.Properties.BackgroundColorHex).IsNull();
        await Assert.That(cell.Properties.GapColorHex).IsNull();
    }

    // Inside the frame: Word draws one round the caption and the rows.
    [Test]
    public async Task ACaption_IsInTheTablesFrame()
    {
        var rows = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(HtmlParser.Parse($"<table border=1><caption>Cap</caption>{row}</table>"), new())
            .Pages[0]
            .Items
            .OfType<PlacedTableRow>()
            .ToList();
        await Assert.That(rows.Count).IsEqualTo(2);
        await Assert.That(rows[1].Y).IsEqualTo(rows[0].Y + rows[0].Height).Within(0.01f);
        await Assert.That(rows[1].Width).IsEqualTo(rows[0].Width);
    }

    [Test]
    public async Task ACaption_IsExportedAsOne()
    {
        var document = await HtmlDocument.LoadAsync($"<table><caption>Cap</caption>{row}</table><table><caption align=bottom>Under</caption>{row}</table>");
        var exported = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ExportToHtml());
        var tables = exported.QuerySelectorAll("table");
        await Assert.That(string.Join(' ', tables.Select(_ => _.QuerySelector("caption")!.TextContent.Trim()))).IsEqualTo("Cap Under");
        await Assert.That(string.Join(' ', tables.Select(_ => _.QuerySelectorAll("tr").Length))).IsEqualTo("1 1");
        await Assert.That(tables[0].QuerySelector("caption")!.GetAttribute("style")).DoesNotContain("bottom");
        await Assert.That(tables[1].QuerySelector("caption")!.GetAttribute("style")).Contains("caption-side: bottom");
    }

    [Test]
    public async Task ACaption_IsTextBesideTheTableInMarkdown()
    {
        var document = await HtmlDocument.LoadAsync($"<table><caption>Over</caption><caption align=bottom>Under</caption>{row}</table><table><caption>Alone</caption></table>");
        var lines = document.ExportToMarkdown().Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(_ => _.Trim()).ToList();
        await Assert.That(lines[0]).IsEqualTo("Over");
        await Assert.That(lines[1]).StartsWith("|");
        await Assert.That(lines[^2]).IsEqualTo("Under");
        await Assert.That(lines[^1]).IsEqualTo("Alone");
    }
}
