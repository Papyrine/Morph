using static HtmlReading;

/// <summary>
/// A list item holds what any other element does, its marker before the first paragraph in it. An item was one run of
/// its text, which lost its formatting, links, line breaks, pictures and blocks, and every nested list but the last.
/// The expectations are what Word 16 makes of the same markup but where a test says otherwise (2026-12-24,
/// docs/html-import.md).
/// </summary>
public class HtmlListTests
{
    const string dot =
        "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    [Test]
    [Arguments("<li>re<i>mark</i>able <b>x</b>!</li>", "[• re_mark_able *x*!]")]
    [Arguments("<li><b>a</b> b</li>", "[• *a* b]")]
    [Arguments("<li><a href=\"https://a.b/\">link</a> and <i>c</i></li>", "[• link@https://a.b/  and _c_]")]
    [Arguments("<li>one<br>two</li><li>b</li>", "[• one/two] [• b]")]
    [Arguments("<li>one<br></li><li>b</li>", "[• one] [• b]")]
    [Arguments("<li><img src=\"" + dot + "\">text</li>", "[• picturetext]")]
    [Arguments("<li>\n  one\n  two\n</li>", "[• one two]")]
    public async Task AnItem_KeepsItsInlineContent(string items, string expected) =>
        await Assert.That(Read($"<ul>{items}</ul>")).IsEqualTo(expected);

    // Only the first paragraph has the marker, and those below it stand where its text does.
    [Test]
    [Arguments("<li><p>One</p></li><li><p>Two</p></li>", "[• One] [• Two]")]
    [Arguments("<li><p>One</p><p>More</p></li><li>Two</li>", "[• One] [36: More] [• Two]")]
    [Arguments("<li>One<p>More</p>tail</li><li>Two</li>", "[• One] [36: More] [36: tail] [• Two]")]
    [Arguments("<li><div>one</div><div>two</div></li>", "[• one] [36: two]")]
    [Arguments("<li><h3>H</h3>text</li>", "[• *H*] [36: text]")]
    [Arguments("<li><blockquote>q</blockquote></li><li>b</li>", "[• q] [• b]")]
    [Arguments("<li>a<table><tr><td>b</td></tr></table>c</li><li>d</li>", "[• a] table([b]) [36: c] [• d]")]
    [Arguments("<li>a<hr>b</li>", "[• a] rule [36: b]")]
    public async Task AnItem_KeepsItsBlocks(string items, string expected) =>
        await Assert.That(Read($"<ul>{items}</ul>")).IsEqualTo(expected);

    [Test]
    [Arguments("<ul><li>A<ul><li>a1</li></ul>mid<ul><li>a2</li></ul>end</li><li>B</li></ul>", "[• A] [>◦ a1] [36: mid] [>◦ a2] [36: end] [• B]")]
    [Arguments("<ol><li>A<ul><li>a1</li></ul><ol><li>x</li><li>y</li></ol></li><li>B</li></ol>", "[1. A] [>◦ a1] [>1. x] [>2. y] [2. B]")]
    [Arguments("<ul><li><p>One</p><ul><li><p>n1</p></li></ul></li><li><p>Two</p></li></ul>", "[• One] [>◦ n1] [• Two]")]
    [Arguments("<ul><li>a<div><ul><li>b</li></ul></div></li></ul>", "[• a] [>◦ b]")]
    [Arguments("<ul><li>a<ul><li>b<ul><li>c<ul><li>d</li></ul></li></ul></li></ul></li></ul>", "[• a] [>◦ b] [>>▪ c] [>>>• d]")]
    public async Task AnItem_KeepsEveryListInIt(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // An item whose text does not come first has its marker by itself, and one with none counts too.
    [Test]
    [Arguments("<ul><li><ul><li>only</li></ul></li><li>b</li></ul>", "[• ] [>◦ only] [• b]")]
    [Arguments("<ul><li><table><tr><td>a</td></tr></table></li><li>b</li></ul>", "[• ] table([a]) [• b]")]
    [Arguments("<ol><li></li><li>two</li></ol>", "[1. ] [2. two]")]
    [Arguments("<ol><li> <br> </li><li>&nbsp;</li><li>c</li></ol>", "[1. ] [2. \u00A0] [3. c]")]
    public async Task AnItemWithNoTextOfItsOwn_HasItsMarker(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // What stands in a list and no item is set in as the items are, without a marker.
    [Test]
    [Arguments("<ul><li>a</li>stray <b>b</b><li>c</li><p>para</p></ul>", "[• a] [36: stray *b*] [• c] [36: para]")]
    [Arguments("<ul>loose<li>a</li><ul><li>b</li></ul><li>c</li></ul>", "[36: loose] [• a] [>◦ b] [• c]")]
    [Arguments("<ul><div>d</div><div><li>a</li></div></ul>", "[36: d] [• a]")]
    public async Task ContentInNoItem_IsKept(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // Word types a bullet before the text of these; a browser and Morph make list items of them.
    [Test]
    [Arguments("<menu><li>m</li></menu><dir><li>d</li></dir>", "[• m] [• d]")]
    [Arguments("<li>orphan <b>o</b></li><li>two</li>", "[• orphan *o*] [• two]")]
    public async Task ItemsInOtherElements_AreBulleted(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<blockquote><ul><li>a</li></ul></blockquote>", 72, 0)]
    [Arguments("<ul><li>a</li></ul>", 36, 0)]
    [Arguments("<ul style=\"margin-left:80px\"><li>a</li></ul>", 96, 0)]
    [Arguments("<ul><li>x<ol><li>a</li></ol></li></ul>", 72, 1)]
    public async Task AMarker_HangsBeforeItsText(string html, double indent, int level)
    {
        var properties = HtmlParser.Parse(html).Paragraph(_ => _.Runs.Text() == "a").Properties;
        await Assert.That(properties.LeftIndentPoints).IsEqualTo(indent);
        await Assert.That(properties.HangingIndentPoints).IsEqualTo(18);
        await Assert.That(properties.Numbering!.IndentPoints).IsEqualTo(indent);
        await Assert.That(properties.Numbering.HangingIndentPoints).IsEqualTo(18);
        await Assert.That(properties.Numbering.Level).IsEqualTo(level);
    }

    // The marker takes the look of the item, not that of the text it is drawn before: an empty run holds it.
    [Test]
    public async Task AMarker_HasTheLookOfItsItem()
    {
        var bold = HtmlParser.Parse("<ul><li><b>a</b> b</li></ul>").Paragraph().Runs;
        await Assert.That(bold[0].Text).IsEqualTo("");
        await Assert.That(bold[0].Properties.Bold).IsFalse();
        await Assert.That(bold[1].Properties.Bold).IsTrue();

        var red = HtmlParser.Parse("<ul><li style=\"color:red\">a <b>b</b></li></ul>").Paragraph().Runs;
        await Assert.That(red[0].Text).IsEqualTo("a ");
        await Assert.That(red[0].Properties.ColorHex).IsEqualTo("FF0000");
    }

    // The items of a list stand line under line whatever they hold; the paragraphs in one, and the lists beside each
    // other, are 14pt apart.
    [Test]
    [Arguments("<ul><li>a</li><li>b<ul><li>c</li></ul></li><li>d</li></ul>e", "a:0/0 b:0/0 c:0/0 d:0/14 e:0/0")]
    [Arguments("<ul><li><p>a</p></li><li><p>b</p></li></ul><p>c</p>", "a:0/0 b:0/14 c:0/14")]
    [Arguments("<ul><li>a<p>b</p>c</li><li>d</li></ul>", "a:0/14 b:0/14 c:0/14 d:0/14")]
    [Arguments("<ul><li>a</li></ul><ol><li>b</li></ol>", "a:0/14 b:0/14")]
    [Arguments("<ul><li style=\"margin:0\">a</li><li style=\"margin:40px 0\">b</li><li>c</li></ul>", "a:0/0 b:30/30 c:0/14")]
    [Arguments("<ul style=\"margin:0\"><li>a</li></ul>", "a:0/14")]
    [Arguments("<table><tr><td><ul><li>a</li></ul></td></tr><tr><td><ul><li>b<p>c</p></li></ul></td></tr></table>", "table(a:0/14; b:0/14 c:0/0)")]
    public async Task AnItem_IsSpacedAsWordSpacesIt(string html, string expected) =>
        await Assert.That(Spacing(HtmlParser.Parse(html))).IsEqualTo(expected);

    // The text beside a marker is on a single line, and what is below it in the item on Normal's.
    [Test]
    public async Task TextBelowAnItemsFirstLine_HasNormalsLineSpacing()
    {
        var elements = HtmlParser.Parse("<ul><li>a<div>b</div></li></ul>c");
        var normal = elements.Paragraph(_ => _.Runs.Text() == "c").Properties.LineSpacingMultiplier;
        await Assert.That(normal).IsGreaterThan(1);
        await Assert.That(elements.Paragraph(_ => _.Runs.Text() == "a").Properties.LineSpacingMultiplier).IsEqualTo(1);
        await Assert.That(elements.Paragraph(_ => _.Runs.Text() == "b").Properties.LineSpacingMultiplier).IsEqualTo(normal);
    }
}
