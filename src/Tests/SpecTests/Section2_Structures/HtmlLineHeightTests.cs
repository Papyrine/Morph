/// <summary>
/// What a CSS <c>line-height</c> makes of a paragraph's lines: a length is the least a line stands and a number or a
/// percentage a multiple of the font's own. Only a number was read, and only on the element itself. The expectations
/// are what Word 16 writes for the same markup but where a test says otherwise (2026-12-24, docs/html-import.md).
/// </summary>
public class HtmlLineHeightTests
{
    // "a:>=30 b:x1.5 c:=30": each paragraph's text and its lines, the least, a multiple or exact.
    static string Lines(string html) =>
        Describe(HtmlParser.Parse(html));

    static string Describe(IEnumerable<DocumentElement> elements) =>
        string.Join(
            ' ',
            elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => $"{paragraph.Runs.Text()}:{Describe(paragraph.Properties)}",
                TableElement table => string.Join(' ', table.Rows.SelectMany(row => row.Cells).Select(cell => Describe(cell.Content))),
                _ => _.GetType().Name
            }));

    static string Describe(ParagraphProperties properties) =>
        properties.LineSpacingRule switch
        {
            LineSpacingRule.AtLeast => string.Create(CultureInfo.InvariantCulture, $">={properties.LineSpacingPoints:0.##}"),
            LineSpacingRule.Exactly => string.Create(CultureInfo.InvariantCulture, $"={properties.LineSpacingPoints:0.##}"),
            _ => string.Create(CultureInfo.InvariantCulture, $"x{properties.LineSpacingMultiplier:0.##}")
        };

    [Test]
    [Arguments("40px", ">=30")]
    [Arguments("80px", ">=60")]
    [Arguments("40pt", ">=40")]
    [Arguments("1cm", ">=28.35")]
    [Arguments("1in", ">=72")]
    [Arguments("2em", ">=24")]
    [Arguments("0px", ">=0")]
    [Arguments("40px !important", ">=30")]
    public async Task ALength_IsTheLeastALineStands(string height, string expected) =>
        await Assert.That(Lines($"<p style=\"line-height:{height}\">a</p>")).IsEqualTo($"a:{expected}");

    [Test]
    [Arguments("150%", "x1.5")]
    [Arguments("300%", "x3")]
    [Arguments("50%", "x0.5")]
    [Arguments("3", "x3")]
    [Arguments("0", "x0")]
    [Arguments("normal", "x1")]
    public async Task ANumberOrAPercentage_IsAMultipleOfTheFontsLine(string height, string expected) =>
        await Assert.That(Lines($"<p style=\"line-height:{height}\">a</p>")).IsEqualTo($"a:{expected}");

    // Word drops the fraction of a number, setting 1.5 on single lines and 2.9 on double; a browser and Morph keep it.
    [Test]
    [Arguments("1.5", "x1.5")]
    [Arguments("2.9", "x2.9")]
    [Arguments(".5", "x0.5")]
    public async Task ANumber_KeepsItsFraction(string height, string expected) =>
        await Assert.That(Lines($"<p style=\"line-height:{height}\">a</p>")).IsEqualTo($"a:{expected}");

    // Word takes an em of 12pt text whatever the element's is; a browser and Morph take it of the element's.
    [Test]
    public async Task AnEm_IsOfTheElementsOwnText() =>
        await Assert.That(Lines("<p style=\"font-size:20pt;line-height:2em\">a</p><h1 style=\"line-height:2em\">b</h1>")).IsEqualTo("a:>=40 b:>=48");

    [Test]
    [Arguments("-40px")]
    [Arguments("-2")]
    [Arguments("40 px")]
    [Arguments("40foo")]
    [Arguments("junk")]
    [Arguments("inherit")]
    public async Task WhatIsNoHeight_ChangesNothing(string height)
    {
        await Assert.That(Lines($"<p style=\"line-height:{height}\">a</p>")).IsEqualTo("a:x1");
        await Assert.That(Lines($"<div style=\"line-height:40px\"><p style=\"line-height:{height}\">a</p></div>")).IsEqualTo("a:>=30");
    }

    [Test]
    [Arguments("<p style=\"line-height:40px;mso-line-height-rule:exactly\">a</p>", "a:=30")]
    [Arguments("<p style=\"line-height:5pt;mso-line-height-rule:exactly\">a</p>", "a:=5")]
    [Arguments("<p style=\"line-height:40px;mso-line-height-rule:at-least\">a</p>", "a:>=30")]
    [Arguments("<p style=\"line-height:150%;mso-line-height-rule:exactly\">a</p>", "a:x1.5")]
    [Arguments("<div style=\"mso-line-height-rule:exactly\"><p style=\"line-height:40px\">a</p></div>", "a:=30")]
    public async Task WordsOwnRule_MakesALengthExact(string html, string expected) =>
        await Assert.That(Lines(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<div style=\"line-height:40px\">a<p>b</p><h1>c</h1><ul><li>d</li></ul><blockquote>e</blockquote><pre>f</pre></div>", "a:>=30 b:>=30 c:>=30 d:>=30 e:>=30 f:>=30")]
    [Arguments("<body style=\"line-height:40px\"><p>a</p></body>", "a:>=30")]
    [Arguments("<div style=\"line-height:40px\"><p style=\"line-height:80px\">a</p><p style=\"line-height:normal\">b</p><p>c</p></div>", "a:>=60 b:x1 c:>=30")]
    [Arguments("<div style=\"line-height:40px\"><div style=\"line-height:300%\"><p>a</p></div></div>", "a:x3")]
    [Arguments("<ul style=\"line-height:40px\"><li>a</li><li style=\"line-height:80px\">b</li></ul>", "a:>=30 b:>=60")]
    [Arguments("<ul><li>a</li></ul>", "a:x1")]
    public async Task TheNearestLineHeight_IsInForce(string html, string expected) =>
        await Assert.That(Lines(html)).IsEqualTo(expected);

    // It says how a paragraph's lines stand, and text within one has no say in that.
    [Test]
    public async Task ALineHeightOnTextInALine_IsLeft() =>
        await Assert.That(Lines("<p>a<span style=\"line-height:80px\">b</span></p>")).IsEqualTo("ab:x1");

    // The cells' own text stands on Normal's 278/240 line, and one around the table does not reach them.
    [Test]
    [Arguments("<div style=\"line-height:40px\"><table><tr><td>a</td></tr></table></div>", "a:x1.16")]
    [Arguments("<table style=\"line-height:40px\"><tr><td>a</td><td>b<p>c</p></td></tr></table>", "a:>=30 b:>=30 c:>=30")]
    [Arguments("<table><tr style=\"line-height:40px\"><td>a</td><td style=\"line-height:80px\">b</td></tr><tr><td>c</td></tr></table>", "a:>=30 b:>=60 c:x1.16")]
    [Arguments("<table><tbody style=\"line-height:40px\"><tr><td>a</td></tr></tbody></table>", "a:>=30")]
    [Arguments("<table style=\"line-height:40px\"><caption>a</caption><caption style=\"line-height:80px\">b</caption></table>", "a:>=30 b:>=60")]
    public async Task ATablesLineHeight_ReachesItsCells(string html, string expected) =>
        await Assert.That(Lines(html)).IsEqualTo(expected);

    // Word's own distances for two lines of 12pt text: 30, 60 and 41.4, three lines of 13.8.
    [Test]
    [Arguments("40px", 30)]
    [Arguments("80px", 60)]
    [Arguments("300%", 41.4)]
    [Arguments("40px;mso-line-height-rule:exactly", 30)]
    [Arguments("5pt", 13.8)]
    [Arguments("5pt;mso-line-height-rule:exactly", 5)]
    public async Task Lines_StandThatFarApart(string height, double expected)
    {
        var pages = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(HtmlParser.Parse($"<p style=\"line-height:{height}\">a<br>b<br>c</p>"), new());
        var baselines = pages.Pages[0].Items.OfType<PlacedLine>().Select(_ => _.Baseline).ToList();
        await Assert.That((double) (baselines[2] - baselines[1])).IsEqualTo(expected).Within(0.1);
    }
}
