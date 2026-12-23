using static HtmlReading;

/// <summary>
/// Text that is in no paragraph of its own is one paragraph from the block before it to the block after it, its
/// inline elements in it. Each text node and inline element was a paragraph of its own. The expectations are what
/// Word 16 makes of the same markup (2026-12-24, docs/html-import.md).
/// </summary>
public class HtmlLooseTextTests
{
    [Test]
    [Arguments("Hello <b>World</b>", "[Hello *World*]")]
    [Arguments("<div>Some <b>bold</b> text</div>", "[Some *bold* text]")]
    [Arguments("<p>A</p>loose <i>one</i><p>B</p>", "[A] [loose _one_] [B]")]
    [Arguments("<span>a</span><p>b</p><span>c</span>", "[a] [b] [c]")]
    [Arguments("<div>one</div><div>two</div>", "[one] [two]")]
    [Arguments("<div>a</div>b<div>c</div>", "[a] [b] [c]")]
    [Arguments("<div>a<div>b</div>c</div>", "[a] [b] [c]")]
    [Arguments("<center>a <b>b</b></center>", "[a *b*]")]
    [Arguments("<form>f <b>g</b></form><fieldset><legend>L</legend>in</fieldset>", "[f *g*] [L] [in]")]
    [Arguments("<address>street <b>9</b></address>", "[_street __*9*_]")]
    [Arguments("<section>s</section><article>t</article>", "[s] [t]")]
    [Arguments("<details><summary>s</summary>body<p>p</p></details>", "[s] [body] [p]")]
    [Arguments("a <label>b</label> <custom>c</custom>", "[a b c]")]
    [Arguments("x<hr>y", "[x] rule [y]")]
    public async Task ALine_IsOneParagraph(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // The white space between the elements of a line is one space, and between blocks none.
    [Test]
    [Arguments("<p>one</p>\n\n<b>two</b>\n<i>three</i>\n<p>four</p>", "[one] [*two* _three_] [four]")]
    [Arguments("  a \t <b> b </b>  c ", "[a *b *c]")]
    [Arguments("<div>\n  <span>a</span>\n</div>\n", "[a]")]
    [Arguments("<p>a</p><i> </i><p>b</p>", "[a] [b]")]
    [Arguments("a<b> </b>b", "[a* *b]")]
    [Arguments("a&nbsp;<div>&nbsp;</div>", "[a\u00A0] [\u00A0]")]
    public async Task WhiteSpace_IsOneSpace(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // A line break that ends a line is the end the block after it makes: only one by itself shows.
    [Test]
    [Arguments("one<br>two", "[one/two]")]
    [Arguments("one <br> two", "[one /two]")]
    [Arguments("a<br><p>b</p>", "[a] [b]")]
    [Arguments("<p>a<br></p><p>b</p>", "[a] [b]")]
    [Arguments("<p><br>a</p>", "[/a]")]
    [Arguments("<p>a</p><br><p>b</p>", "[a] [] [b]")]
    [Arguments("<div>a</div><div><br></div><div>b</div>", "[a] [] [b]")]
    [Arguments("a<br><br><br><p>b</p>", "[a/] [b]")]
    [Arguments("<h2>a<br></h2>", "[*a*]")]
    [Arguments("<table><tr><td>a<br></td><td>a<br>b</td></tr></table>", "table([a], [a/b])")]
    public async Task ALineBreak_BreaksTheLine(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // A block parts the line it stands in wherever it stands, and what is around it reaches both.
    [Test]
    [Arguments("<b>one<p>two</p>three</b>", "[*one*] [*two*] [*three*]")]
    [Arguments("<a href=\"https://a.b/\">t<div>block</div></a>", "[t@https://a.b/ ] [block@https://a.b/ ]")]
    [Arguments("<h2>a<p>b</p>c</h2>", "[*a*] [*b*] [*c*]")]
    [Arguments("<table><tr><td><b>one<p>two</p></b></td></tr></table>", "table([*one*] [*two*])")]
    public async Task ABlockInAnInlineElement_IsABlock(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<blockquote>a <b>b</b><p>c</p></blockquote>", "[36: a *b*] [36: c]")]
    [Arguments("<blockquote><blockquote>a</blockquote></blockquote>", "[72: a]")]
    [Arguments("<dl><dt>t <i>i</i></dt><dd>d <b>b</b><p>p</p></dd></dl>", "[t _i_] [36: d *b*] [36: p]")]
    [Arguments("<div style=\"margin-left:40px\">a<p style=\"margin-left:40px\">b</p></div>", "[30: a] [60: b]")]
    public async Task AContainer_SetsItsLinesIn(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    [Test]
    public async Task PreformattedText_KeepsItsLinesAndItsLook()
    {
        await Assert.That(Read("<pre>a <b>bold</b>\n  c\n</pre>")).IsEqualTo("[a *bold*/  c]");
        await Assert.That(Read("<pre>\n  a <a href=\"https://a.b/\">l</a>  </pre>")).IsEqualTo("[  a l@https://a.b/   ]");

        var run = HtmlParser.Parse("<pre>a</pre>").Paragraph().Runs[0];
        await Assert.That(run.Properties.FontFamily).IsEqualTo("Courier New");
        await Assert.That(run.Properties.FontSizePoints).IsEqualTo(10);
    }

    // Normal's own 8pt after it, but the 14pt of a paragraph or a heading beside it.
    [Test]
    [Arguments("a<div>b</div>c", "a:0/8 b:0/8 c:0/8")]
    [Arguments("a<p>b</p>c", "a:0/14 b:0/14 c:0/8")]
    [Arguments("<h1>a</h1>b", "a:0/14 b:0/8")]
    [Arguments("a<table><tr><td>b</td></tr></table>c", "a:0/8 table(b:0/8) c:0/8")]
    [Arguments("<table><tr><td>a</td></tr></table><p>b</p>", "table(a:0/8) b:14/14")]
    [Arguments("a<br><br><div>b</div><div>c</div>", "a:0/12 b:0/0 c:0/8")]
    public async Task ALine_IsSpacedAsNormal(string html, string expected) =>
        await Assert.That(Spacing(HtmlParser.Parse(html))).IsEqualTo(expected);

    // A list is closed by the loose text after it, wherever that stands: it has no space under it.
    [Test]
    [Arguments("<ul><li>a</li></ul>b<div>c</div>", "a:0/14 b:0/0 c:0/8")]
    [Arguments("<ul><li>a</li></ul>b<p>c</p>", "a:0/14 b:0/14 c:0/14")]
    [Arguments("<ul><li>a</li></ul><p>b</p>c", "a:0/14 b:0/14 c:0/8")]
    [Arguments("<ul><li>a</li></ul><table><tr><td>b</td><td>c</td></tr></table>", "a:0/14 table(b:0/0, c:0/8)")]
    public async Task TheLineAfterAList_HasNoSpaceUnderIt(string html, string expected) =>
        await Assert.That(Spacing(HtmlParser.Parse(html))).IsEqualTo(expected);

    // A div's margins collapse with what is in it: the larger stands.
    [Test]
    [Arguments("<div style=\"margin:0\">a</div>b", "a:0/8 b:0/8")]
    [Arguments("<div style=\"margin:0\"><p>a</p></div><p>b</p>", "a:0/14 b:0/14")]
    [Arguments("<div style=\"margin:60px 0\">a<p>b</p></div>c", "a:45/14 b:0/45 c:0/8")]
    [Arguments("<div style=\"margin:20px 0\"><p style=\"margin:0\">a</p></div>", "a:15/15")]
    [Arguments("<div style=\"margin-bottom:60px\"><table><tr><td>a</td></tr></table></div><p>b</p>", "table(a:0/8) b:45/14")]
    public async Task ADivsMargins_CollapseWithWhatIsInIt(string html, string expected) =>
        await Assert.That(Spacing(HtmlParser.Parse(html))).IsEqualTo(expected);

    // What a div says of its text reaches the lines, paragraphs, headings and lists in it but not a table's cells.
    [Test]
    public async Task ADivsLook_IsItsTextsButNotItsTables()
    {
        const string html =
            """
            <div style="text-align:center;color:blue;font-family:Arial;font-size:20pt;font-weight:bold">x<p>p</p><h2>h</h2><ul><li>i</li></ul>
            <table><tr><td>c</td></tr></table></div>after
            """;
        await Assert.That(Looks(html)).IsEqualTo(
            """
            x Arial 20 bold 0000FF Center
            p Arial 20 bold 0000FF Center
            h Arial 18 bold 0000FF Center
            i Arial 20 bold 0000FF Center
            c Times New Roman 12 Left
            after Times New Roman 12 Left
            """);
    }

    [Test]
    [Arguments("<div align=\"right\">a</div>", "Right")]
    [Arguments("<p align=\"center\">a</p>", "Center")]
    [Arguments("<center>a</center>", "Center")]
    [Arguments("<center><p style=\"text-align:left\">a</p></center>", "Left")]
    [Arguments("<h1 align=\"center\">a</h1>", "Center")]
    public async Task ABlocksAlignment_IsItsLines(string html, string expected) =>
        await Assert.That(HtmlParser.Parse(html).Paragraph().Properties.Alignment.ToString()).IsEqualTo(expected);

    // Every line of a shaded or bordered div shares the one band and box, its loose lines too.
    [Test]
    public async Task ADivsBand_IsBehindAllOfItsLines()
    {
        var elements = HtmlParser.Parse("<div style=\"background-color:#DDDDDD;border:1px solid red\">one <b>b</b><p>p</p>tail</div>after");
        var boxed = elements.Take(3).Cast<ParagraphElement>().Select(_ => _.Properties).ToList();
        await Assert.That(boxed.All(_ => _.BackgroundColorHex == "DDDDDD")).IsTrue();
        await Assert.That(boxed[0].SharesBorderGroupWith(boxed[1])).IsTrue();
        await Assert.That(boxed[1].SharesBorderGroupWith(boxed[2])).IsTrue();

        var after = ((ParagraphElement) elements[3]).Properties;
        await Assert.That(after.BackgroundColorHex).IsNull();
        await Assert.That(after.Borders).IsNull();
    }

    static string Looks(string html) =>
        string.Join('\n', Paragraphs(HtmlParser.Parse(html)).Select(Look));

    static IEnumerable<ParagraphElement> Paragraphs(IEnumerable<DocumentElement> elements) =>
        elements.SelectMany(_ => _ switch
        {
            ParagraphElement paragraph => [paragraph],
            TableElement table => table.Rows.SelectMany(row => row.Cells).SelectMany(cell => Paragraphs(cell.Content)),
            _ => Enumerable.Empty<ParagraphElement>()
        });

    static string Look(ParagraphElement paragraph)
    {
        var look = paragraph.Runs[0].Properties;
        var color = look.ColorHex == null ? "" : $" {look.ColorHex}";
        return $"{paragraph.Runs.Text()} {look.FontFamily} {look.FontSizePoints}{(look.Bold ? " bold" : "")}{color} {paragraph.Properties.Alignment}";
    }
}
