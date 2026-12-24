/// <summary>
/// How far CSS sets an element in, and how much space it leaves round it, where that is in <c>em</c>s or in percent or
/// is left to the page. Neither was read. What each case expects is what Word 16 makes of the same markup (2026-12-24,
/// docs/html-import.md) but where a comment says otherwise.
/// </summary>
public class HtmlMarginTests
{
    // Each paragraph as its text, its indents and the space over and under it.
    static string Set(string html) =>
        string.Join(
            ' ',
            HtmlParser.Parse(html).Paragraphs().Select(_ =>
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"{_.Runs.Text()}:{_.Properties.LeftIndentPoints:0.##}/{_.Properties.RightIndentPoints:0.##} {_.Properties.SpacingBeforePoints:0.##}/{_.Properties.SpacingAfterPoints:0.##}")));

    [Test]
    [Arguments("2em", "x:24/24 24/24")]
    [Arguments("2EM", "x:24/24 24/24")]
    [Arguments("4ex", "x:24/24 24/24")]
    [Arguments("1.5em 0", "x:0/0 18/18")]
    [Arguments("20pt 10pt 30pt", "x:10/10 20/30")]
    [Arguments("20pt auto 30pt 40pt", "x:40/0 20/30")]
    public async Task AParagraphsMargin_IsReadInEveryUnit(string margin, string expected) =>
        await Assert.That(Set($"<p style=\"margin:{margin}\">x</p>")).IsEqualTo(expected);

    // Word takes a percentage of the width of an A4 page at the sides, whatever the page is, and of next to nothing
    // over and under.
    [Test]
    [Arguments("margin:10%", "x:59.53/59.53 0.5/0.5")]
    [Arguments("margin:20%", "x:119.06/119.06 1/1")]
    [Arguments("margin-left:10%", "x:59.53/0 0/14")]
    [Arguments("margin-top:10%", "x:0/0 0.5/14")]
    public async Task AParagraphsMargin_InPercent(string style, string expected) =>
        await Assert.That(Set($"<p style=\"{style}\">x</p>")).IsEqualTo(expected);

    [Test]
    [Arguments("margin:auto", "x:0/0 0/14")]
    [Arguments("margin:0 auto", "x:0/0 0/0")]
    [Arguments("margin:junk", "x:0/0 0/14")]
    [Arguments("margin:20pt junk", "x:0/0 0/14")]
    [Arguments("margin:1pt 2pt 3pt 4pt 5pt", "x:0/0 0/14")]
    [Arguments("margin:30pt;margin:auto", "x:0/0 0/14")]
    [Arguments("margin:-20pt", "x:-20/-20 0/0")]
    [Arguments("margin-left:20pt;margin:50pt", "x:50/50 50/50")]
    [Arguments("margin:50pt;margin-left:20pt", "x:20/50 50/50")]
    public async Task AParagraphsMargin_LeftToThePageOrNoneAtAll(string style, string expected) =>
        await Assert.That(Set($"<p style=\"{style}\">x</p>")).IsEqualTo(expected);

    // Word takes an em of 12pt text whatever the element's size, and every browser of the element's own, as Morph does
    // in a text-indent and a line-height. A rem Word has no notion of.
    [Test]
    [Arguments("<p style=\"font-size:24pt;margin:2em\">x</p>", "x:48/48 48/48")]
    [Arguments("<h1 style=\"margin:1em 0\">x</h1>", "x:0/0 24/24")]
    [Arguments("<p style=\"font-size:24pt;margin:2rem\">x</p>", "x:24/24 24/24")]
    public async Task AnEm_IsOfTheElementsOwnText(string html, string expected) =>
        await Assert.That(Set(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<h2 style=\"margin:10%\">x</h2>", "x:59.53/59.53 0.5/0.5")]
    [Arguments("<pre style=\"margin:24pt\">x</pre>", "x:24/24 24/24")]
    [Arguments("<address style=\"margin:40pt\">x</address>", "x:40/40 40/40")]
    [Arguments("<div style=\"margin:2em\"><p>x</p></div>", "x:24/24 24/24")]
    [Arguments("<div style=\"margin:10%\"><p>x</p></div>", "x:0.5/0.5 0/14")]
    [Arguments("<div style=\"margin-left:10%\"><div style=\"margin-left:10%\"><p style=\"margin-left:10%\">x</p></div></div>", "x:60.53/0 0/14")]
    [Arguments("<div style=\"margin:20pt\"><p style=\"margin:10pt\">x</p></div>", "x:30/30 20/20")]
    public async Task EveryBlock_IsSetIn(string html, string expected) =>
        await Assert.That(Set(html)).IsEqualTo(expected);

    // A quotation's own margin is in place of the 36pt it has.
    [Test]
    [Arguments("<blockquote>x</blockquote>", "x:36/36 0/8")]
    [Arguments("<blockquote style=\"margin:2em\">x</blockquote>", "x:24/24 24/24")]
    [Arguments("<blockquote style=\"margin:0\">x</blockquote>", "x:0/0 0/8")]
    [Arguments("<blockquote style=\"margin-left:80pt\">x</blockquote>", "x:80/36 0/8")]
    [Arguments("<blockquote style=\"margin-left:10pt\">x<blockquote>y</blockquote></blockquote>", "x:10/36 0/8 y:46/72 0/8")]
    public async Task AQuotationsMargin_IsItsOwn(string html, string expected) =>
        await Assert.That(Set(html)).IsEqualTo(expected);

    // A list's margin at a side is more than the 36pt its place gives it, and what is over and under it is none.
    [Test]
    [Arguments("<ul style=\"margin:20pt\"><li>x</li><li>y</li></ul>", "x:56/20 0/0 y:56/20 0/14")]
    [Arguments("<ul style=\"margin-left:10%\"><li>x</li></ul>", "x:95.53/0 0/14")]
    [Arguments("<ul style=\"padding-left:20pt\"><li>x</li></ul>", "x:36/0 0/14")]
    [Arguments("<ol style=\"margin-left:40pt\"><li>x<ul style=\"margin-left:40pt\"><li>y</li></ul></li></ol>", "x:76/0 0/0 y:152/0 0/14")]
    [Arguments("<ul><li style=\"margin:2em\">x</li></ul>", "x:60/24 24/24")]
    [Arguments("<ul><li style=\"margin:10%\">x</li></ul>", "x:95.53/59.53 0.5/0.5")]
    public async Task AListsMargin_IsMoreThanItsPlace(string html, string expected) =>
        await Assert.That(Set(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<dl><dt style=\"margin-left:30pt\">x</dt><dd style=\"margin:80pt\">y</dd></dl>", "x:30/0 0/8 y:36/0 80/80")]
    [Arguments("<dl style=\"margin-left:40pt\"><dt>x</dt></dl>", "x:40/0 0/8")]
    public async Task ADescription_IsSetInByWordsOwn(string html, string expected) =>
        await Assert.That(Set(html)).IsEqualTo(expected);

    // The page's own margin sets everything in, and leaves its space over the first of it and under the last.
    [Test]
    public async Task TheBodysMargin_IsADivs()
    {
        await Assert.That(Set("<body style=\"margin:2em\"><p>x</p><p>y</p></body>")).IsEqualTo("x:24/24 24/14 y:24/24 0/24");
        await Assert.That(Set("<body style=\"margin:0\"><p>x</p></body>")).IsEqualTo("x:0/0 0/14");

        var body = HtmlParser.Parse("<body style=\"background:yellow;border:1pt solid\"><p>x</p></body>").Paragraph();
        await Assert.That(body.Properties.BackgroundColorHex).IsNull();
        await Assert.That(body.Properties.Borders).IsNull();
    }

    [Test]
    [Arguments("text-indent:2em", 24)]
    [Arguments("text-indent:2rem", 24)]
    [Arguments("text-indent:10%", 61.2)]
    public async Task ATextIndent_IsReadTheSameWay(string style, double expected) =>
        await Assert.That(HtmlParser.Parse($"<p style=\"{style}\">x</p>").Paragraph().Properties.FirstLineIndentPoints).IsEqualTo(expected);

    [Test]
    [Arguments("padding:2em", 24)]
    [Arguments("padding:2%", 12)]
    [Arguments("padding:2rem", 24)]
    public async Task PaddingInABorder_IsReadTheSameWay(string style, double expected) =>
        await Assert.That(HtmlParser.Parse($"<p style=\"border:1pt solid;{style}\">x</p>").Paragraph().Properties.BorderLeftSpacePoints).IsEqualTo(expected);

    static TableElement Table(string html) =>
        (TableElement) HtmlParser.Parse(html)[0];

    [Test]
    public async Task ATablesPaddingAndMargin_AreReadTheSameWay()
    {
        var padded = Table("<table style=\"padding:2em 10%\"><tr><td style=\"padding:3em 5%\">x</td></tr></table>");
        await Assert.That(padded.Properties.DefaultCellPadding).IsEqualTo(new(24, 61.2));
        await Assert.That(padded.Rows[0].Cells[0].Properties.Padding).IsEqualTo(new(36, 30.6));

        var plain = Table("<table><tr><td>x</td></tr></table>").Properties.IndentPoints;
        await Assert.That(Table("<table style=\"margin-left:2em\"><tr><td>x</td></tr></table>").Properties.IndentPoints - plain).IsEqualTo(24);
        await Assert.That(Table("<table style=\"margin-left:10%\"><tr><td>x</td></tr></table>").Properties.IndentPoints - plain).IsEqualTo(0.5);
    }
}
