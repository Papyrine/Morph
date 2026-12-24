using static HtmlReading;

/// <summary>
/// A table is a table wherever it stands: in a cell, a list item, a <c>&lt;center&gt;</c> or any other element. In a
/// cell or a wrapper it was the text of its cells run together. The expectations are what Word 16 makes of the same
/// markup (2026-12-24, docs/html-import.md).
/// </summary>
public class HtmlNestedTableTests
{
    const string inner = "<table border=1><tr><td>c1</td><td>c2</td></tr></table>";

    [Test]
    [Arguments($"<center>{inner}</center>", "table([c1], [c2])")]
    [Arguments($"<div>{inner}</div>", "table([c1], [c2])")]
    [Arguments($"<form>{inner}</form><span>{inner}</span>", "table([c1], [c2]) table([c1], [c2])")]
    [Arguments($"<section><font size=2>{inner}</font></section>", "table([c1], [c2])")]
    [Arguments($"<b>x{inner}y</b>", "[*x*] table([c1], [c2]) [*y*]")]
    [Arguments($"<p>text{inner}after</p>", "[text] table([c1], [c2]) [after]")]
    public async Task ATableInAWrapper_IsATable(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    [Test]
    [Arguments(inner, "table([c1], [c2])")]
    [Arguments($"a{inner}b", "[a] table([c1], [c2]) [b]")]
    [Arguments($"<center>a{inner}</center>", "[a] table([c1], [c2])")]
    [Arguments($"<b>a{inner}</b>", "[*a*] table([c1], [c2])")]
    [Arguments($"<p>a</p>{inner}<p>b</p>", "[a] table([c1], [c2]) [b]")]
    [Arguments($"<ul><li>a{inner}</li></ul>", "[• a] table([c1], [c2])")]
    [Arguments($"{inner}{inner}", "table([c1], [c2]) table([c1], [c2])")]
    [Arguments($"<table><tr><td>a{inner}</td></tr></table>", "table([a] table([c1], [c2]))")]
    public async Task ATableInACell_IsATable(string cell, string expected) =>
        await Assert.That(Read($"<table><tr><td>{cell}</td><td>z</td></tr></table>")).IsEqualTo($"table({expected}, [z])");

    // The line breaks after a cell's last table are the end of the cell.
    [Test]
    [Arguments($"a<br>{inner}<br>", "[a] table([c1], [c2])")]
    [Arguments($"{inner}<br><br>", "table([c1], [c2])")]
    [Arguments($"{inner}<br>b", "table([c1], [c2]) [/b]")]
    [Arguments($"{inner}<ul><li></li></ul>", "table([c1], [c2]) [• ]")]
    public async Task ALineBreakAfterACellsLastTable_AddsNoLine(string cell, string expected) =>
        await Assert.That(Read($"<table><tr><td>{cell}</td></tr></table>")).IsEqualTo($"table({expected})");

    // Tables are read as deep as DocumentParser reads a document's; what is in one deeper is read as lines.
    [Test]
    public async Task TablesPastTheDepthLimit_KeepTheirText()
    {
        const int depth = 100;
        var html = string.Concat(Enumerable.Repeat("<table><tr><td>", depth)) + "text" + string.Concat(Enumerable.Repeat("</td></tr></table>", depth));
        var read = Read(html);
        await Assert.That(read.Split("table(").Length - 1).IsEqualTo(64);
        await Assert.That(read).Contains("([text])");
    }

    // On the page a table hangs into the margin by what stands left of its text; in a cell it does not.
    [Test]
    public async Task ATableInACell_DoesNotHangOut()
    {
        var outer = (TableElement) HtmlParser.Parse($"<table border=1><tr><td>{inner}</td></tr></table>").Single();
        await Assert.That(outer.Properties.IndentPoints).IsLessThan(0);
        await Assert.That(Nested(outer).Properties.IndentPoints).IsEqualTo(0);
    }

    // A table is set in with what it stands in, and by its own left margin.
    [Test]
    [Arguments($"<blockquote>{inner}</blockquote>", 36)]
    [Arguments($"<ul><li>a{inner}</li></ul>", 36)]
    [Arguments($"<ul><li>a<ol><li>b{inner}</li></ol></li></ul>", 72)]
    [Arguments($"<dl><dd>{inner}</dd></dl>", 36)]
    [Arguments($"<div style=\"margin-left:80px\">{inner}</div>", 60)]
    [Arguments("<table border=1 style=\"margin-left:80px\"><tr><td>c</td></tr></table>", 60)]
    public async Task ATable_IsSetInWithWhatItIsIn(string html, double indent)
    {
        var plain = HtmlParser.Parse(inner).OfType<TableElement>().Single().Properties.IndentPoints;
        await Assert.That(HtmlParser.Parse(html).OfType<TableElement>().Single().Properties.IndentPoints - plain).IsEqualTo(indent).Within(0.001);

        var outer = HtmlParser.Parse($"<table><tr><td>{html}</td></tr></table>").OfType<TableElement>().Single();
        await Assert.That(Nested(outer).Properties.IndentPoints).IsEqualTo(indent).Within(0.001);
    }

    [Test]
    [Arguments($"<center>{inner}</center>", "Center")]
    [Arguments($"<div align=right>{inner}</div>", "Right")]
    [Arguments($"<div style=\"text-align:center\">{inner}</div>", "Center")]
    [Arguments($"<div style=\"text-align:justify\">{inner}</div>", "Left")]
    [Arguments("<table align=center><tr><td>c</td></tr></table>", "Center")]
    [Arguments("<div align=right><table align=center><tr><td>c</td></tr></table></div>", "Center")]
    [Arguments("<center><table align=left><tr><td>c</td></tr></table></center>", "Left")]
    [Arguments(inner, "Left")]
    public async Task ATable_StandsWhereTheTextAroundItDoes(string html, string expected)
    {
        var table = (TableElement) HtmlParser.Parse(html).Single();
        await Assert.That(table.Properties.Alignment.ToString()).IsEqualTo(expected);

        // The table is centred, not what is in it.
        await Assert.That(CellText(table).Properties.Alignment.ToString()).IsEqualTo("Left");
    }

    [Test]
    [Arguments($"<td align=center>{inner}</td>", "Center")]
    [Arguments($"<td style=\"text-align:right\">{inner}</td>", "Right")]
    [Arguments($"<th>{inner}</th>", "Center")]
    [Arguments($"<td>{inner}</td>", "Left")]
    public async Task ATableInACell_StandsWhereTheCellsTextDoes(string cell, string expected)
    {
        var outer = (TableElement) HtmlParser.Parse($"<table><tr>{cell}</tr></table>").Single();
        await Assert.That(Nested(outer).Properties.Alignment.ToString()).IsEqualTo(expected);
    }

    // The nearest of the cell, the row and the group of rows that says anything, a style over an align.
    [Test]
    [Arguments("<tr><td align=right>c</td></tr>", "Right")]
    [Arguments("<tr align=center><td>c</td></tr>", "Center")]
    [Arguments("<tr align=center><td align=right>c</td></tr>", "Right")]
    [Arguments("<tr align=center><td style=\"text-align:left\">c</td></tr>", "Left")]
    [Arguments("<tr style=\"text-align:right\"><td>c</td></tr>", "Right")]
    [Arguments("<tr align=right><th>c</th></tr>", "Center")]
    [Arguments("<tr><th>c</th></tr>", "Center")]
    [Arguments("<tbody align=right><tr><td>c</td></tr></tbody>", "Right")]
    public async Task ACellsText_StandsWhereItsRowSays(string rows, string expected)
    {
        var table = (TableElement) HtmlParser.Parse($"<table align=center>{rows}</table>").Single();
        await Assert.That(CellText(table).Properties.Alignment.ToString()).IsEqualTo(expected);
    }

    // The outer column holds the table in it: laid out, no inner cell reaches past the outer one.
    [Test]
    [Arguments(inner)]
    [Arguments("<table border=1><tr><td>one two three</td><td>four five six</td></tr></table>")]
    [Arguments("<table border=1><tr><td style=\"width:200px\">a</td><td>b</td></tr></table>")]
    [Arguments($"<table border=1><tr><td>{inner}</td><td>{inner}</td></tr></table>")]
    public async Task AColumn_IsAsWideAsTheTableInIt(string html)
    {
        var row = Rows($"<table border=1><tr><td>{html}</td><td>z</td></tr></table>").Single();
        var outer = Filled(row);
        var nested = outer.Content.OfType<PlacedTableRow>().Single();
        await Assert.That(nested.X).IsGreaterThan(outer.X);
        await Assert.That(nested.Cells[^1].X + nested.Cells[^1].Width).IsLessThanOrEqualTo(outer.X + outer.Width);

        // No line of it wraps.
        await Assert.That(nested.Cells.All(_ => _.Content.OfType<PlacedLine>().Count() <= 1)).IsTrue();
    }

    // A column holds its text's indents, a list item's with its marker's room once more: Word's column for a 16pt
    // "a" in a list is 54pt wider than for one in none.
    [Test]
    [Arguments("<ul><li>a</li></ul>", 54)]
    [Arguments("<ul><li><ul><li>a</li></ul></li></ul>", 90)]
    [Arguments("<blockquote>a</blockquote>", 72)]
    [Arguments("<div style=\"margin-left:40px\">a</div>", 30)]
    public async Task AColumn_HoldsTheIndentsOfItsText(string cell, double wider)
    {
        var plain = Rows("<table><tr><td>a</td></tr></table>").Single().Cells[0].Width;
        var set = Rows($"<table><tr><td>{cell}</td></tr></table>").Single().Cells[0].Width;
        await Assert.That(set - plain).IsEqualTo((float) wider).Within(0.01f);
    }

    // In the cell a table stands where it is aligned or as far in as it is set.
    [Test]
    public async Task ANestedTable_StandsWhereItIsAligned()
    {
        await Assert.That(await Left("<td>")).IsEqualTo(0).Within(0.01f);

        var right = await Left("<td align=right>");
        await Assert.That(right).IsGreaterThan(40);
        await Assert.That(await Left("<td align=center>")).IsEqualTo(right / 2).Within(0.01f);
        await Assert.That(await Left("<td><blockquote>")).IsEqualTo(36).Within(0.01f);

        // How far in from the cell's text a table under it stands.
        static async Task<float> Left(string open)
        {
            var row = Rows($"<table border=1><tr>{open}{inner}</blockquote></td></tr><tr><td>text that makes the column wide</td></tr></table>");
            await Assert.That(row.Count).IsEqualTo(2);
            var text = Filled(row[1]).Content.OfType<PlacedLine>().Single();
            return Filled(row[0]).Content.OfType<PlacedTableRow>().Single().X - text.X;
        }
    }

    static TableElement Nested(TableElement outer) =>
        outer.Rows[0].Cells[0].Content.OfType<TableElement>().Single();

    static ParagraphElement CellText(TableElement table) =>
        table.Rows[0].Cells[0].Content.Paragraph();

    // The first cell with content: a bordered table's frame is a cell of its own, with none.
    static PlacedCell Filled(PlacedTableRow row) =>
        row.Cells.First(_ => _.Content.Count > 0);

    static List<PlacedTableRow> Rows(string html) =>
        new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(HtmlParser.Parse(html), new())
            .Pages
            .SelectMany(_ => _.Items)
            .OfType<PlacedTableRow>()
            .ToList();
}
