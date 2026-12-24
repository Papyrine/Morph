/// <summary>
/// The size a CSS <c>font-size</c> sets text at. A pixel was taken as a point, so <c>16px</c> text stood a third too
/// large, and a percentage and an <c>em</c> were not read. The sizes are what Word 16 gives the same markup
/// (2026-12-24, docs/html-import.md) but where a test says otherwise.
/// </summary>
public class HtmlFontSizeTests
{
    static double Size(string html, string text = "x") =>
        HtmlParser.Parse(html).Paragraphs().Runs().First(_ => _.Text == text).Properties.FontSizePoints;

    static double Styled(string size) =>
        Size($"<p style=\"font-size:{size}\">x</p>");

    [Test]
    [Arguments("40px", 30)]
    [Arguments("80px", 60)]
    [Arguments("40", 30)]
    [Arguments("40pt", 40)]
    [Arguments("40PT", 40)]
    [Arguments("5pc", 60)]
    [Arguments("1in", 72)]
    [Arguments("1cm", 28.5)]
    [Arguments("20mm", 56.5)]
    [Arguments("40px !important", 30)]
    public async Task ALength_IsConverted(string size, double expected) =>
        await Assert.That(Styled(size)).IsEqualTo(expected);

    // Word keeps a size in half-points: 8.25, 9.75, 11.25, 12.75 and 10.25 go up.
    [Test]
    [Arguments("11px", 8.5)]
    [Arguments("13px", 10)]
    [Arguments("15px", 11.5)]
    [Arguments("17px", 13)]
    [Arguments("10.25pt", 10.5)]
    public async Task ASize_IsRoundedToAHalfPoint(string size, double expected) =>
        await Assert.That(Styled(size)).IsEqualTo(expected);

    [Test]
    [Arguments("2em", 24)]
    [Arguments("200%", 24)]
    [Arguments("50%", 6)]
    [Arguments("4ex", 24)]
    public async Task ARelativeSize_IsOfTheTextAround(string size, double expected) =>
        await Assert.That(Styled(size)).IsEqualTo(expected);

    // An em of a heading's own font-size is of the text the heading stands in, not of the heading's 24pt.
    [Test]
    [Arguments("<h1 style=\"font-size:2em\">x</h1>", 24)]
    [Arguments("<h1 style=\"font-size:3em\">x</h1>", 36)]
    [Arguments("<div style=\"font-size:40pt\"><p style=\"font-size:50%\">x</p></div>", 20)]
    [Arguments("<p style=\"font-size:40pt\">a<span style=\"font-size:0.5em\">x</span></p>", 20)]
    [Arguments("<div style=\"font-size:40pt\"><span style=\"font-size:smaller\">x</span></div>", 36)]
    public async Task ARelativeSize_IsOfTheElementItIsIn(string html, double expected) =>
        await Assert.That(Size(html)).IsEqualTo(expected);

    [Test]
    [Arguments("xx-small", 7.5)]
    [Arguments("x-small", 10)]
    [Arguments("small", 12)]
    [Arguments("medium", 13.5)]
    [Arguments("large", 18)]
    [Arguments("x-large", 24)]
    [Arguments("XX-Large", 36)]
    [Arguments("larger", 13.5)]
    [Arguments("smaller", 10)]
    public async Task AKeyword_IsWordsSizeForIt(string size, double expected) =>
        await Assert.That(Styled(size)).IsEqualTo(expected);

    [Test]
    [Arguments("0", 1)]
    [Arguments("9999pt", 1638)]
    public async Task ASizeWordHasNone_IsTheNearest(string size, double expected) =>
        await Assert.That(Styled(size)).IsEqualTo(expected);

    [Test]
    [Arguments("-40px")]
    [Arguments("40 px")]
    [Arguments("40foo")]
    [Arguments("px")]
    [Arguments("huge")]
    [Arguments("1e400px")]
    [Arguments("inherit")]
    public async Task WhatIsNoSize_ChangesNothing(string size) =>
        await Assert.That(Styled(size)).IsEqualTo(12);

    // Word takes no notice of a rem, which is of the page's own text everywhere else.
    [Test]
    public async Task ARem_IsOfTheBodysText()
    {
        await Assert.That(Styled("2rem")).IsEqualTo(24);
        await Assert.That(Size("<div style=\"font-size:40pt\"><p style=\"font-size:2rem\">x</p></div>")).IsEqualTo(24);
    }

    [Test]
    [Arguments("<span style=\"font-size:40px\">x</span>")]
    [Arguments("<div style=\"font-size:40px\">x</div>")]
    [Arguments("<div style=\"font-size:40px\"><p>x</p></div>")]
    [Arguments("<h2 style=\"font-size:40px\">x</h2>")]
    [Arguments("<ul><li style=\"font-size:40px\">x</li></ul>")]
    [Arguments("<pre style=\"font-size:40px\">x</pre>")]
    [Arguments("<table><tr><td style=\"font-size:40px\">x</td></tr></table>")]
    public async Task EveryElement_TakesItsOwn(string html)
    {
        var read = HtmlParser.Parse(html);
        var paragraph = read is [TableElement table] ? table.Rows[0].Cells[0].Content.FirstParagraph() : read.FirstParagraph();
        await Assert.That(paragraph.Runs.Single(_ => _.Text == "x").Properties.FontSizePoints).IsEqualTo(30);
    }

    [Test]
    [Arguments("40px", 30)]
    [Arguments("80px", 60)]
    [Arguments("40pt", 40)]
    [Arguments("2em", 24)]
    [Arguments("-40px", -30)]
    [Arguments("junk", 0)]
    public async Task ATextIndent_IsReadTheSameWay(string indent, double expected) =>
        await Assert.That(HtmlParser.Parse($"<p style=\"text-indent:{indent}\">x</p>").FirstParagraph().Properties.FirstLineIndentPoints).IsEqualTo(expected);
}
