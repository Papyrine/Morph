using static HtmlReading;

/// <summary>
/// What marks a list's items: its <c>type</c>, an item's <c>type</c> and <c>value</c>, and CSS's
/// <c>list-style-type</c>. None were read, and every numbered list was in decimal. The expectations are what Word 16
/// makes of the same markup but where a test says otherwise (2026-12-24, docs/html-import.md).
/// </summary>
public class HtmlListMarkerTests
{
    [Test]
    [Arguments("type=a", "[a. x] [b. y]")]
    [Arguments("type=A", "[A. x] [B. y]")]
    [Arguments("type=i", "[i. x] [ii. y]")]
    [Arguments("type=I", "[I. x] [II. y]")]
    [Arguments("type=1", "[1. x] [2. y]")]
    [Arguments("type=q", "[1. x] [2. y]")]
    [Arguments("type=a start=26", "[z. x] [aa. y]")]
    [Arguments("type=a start=27", "[aa. x] [bb. y]")]
    [Arguments("type=I start=3999", "[MMMCMXCIX. x] [MMMM. y]")]
    [Arguments("type=a style=\"list-style-type:upper-roman\"", "[I. x] [II. y]")]
    [Arguments("style=\"list-style-type:lower-alpha\"", "[a. x] [b. y]")]
    [Arguments("style=\"list-style-type:upper-alpha\"", "[A. x] [B. y]")]
    [Arguments("style=\"list-style-type:lower-roman\"", "[i. x] [ii. y]")]
    [Arguments("style=\"list-style-type:decimal\"", "[1. x] [2. y]")]
    [Arguments("style=\"list-style:lower-roman\"", "[i. x] [ii. y]")]
    [Arguments("style=\"list-style:inside lower-roman\"", "[i. x] [ii. y]")]
    [Arguments("style=\"list-style-type:georgian\"", "[1. x] [2. y]")]
    [Arguments("style=\"list-style-type:square\"", "[▪ x] [▪ y]")]
    public async Task ANumberedList_IsMarkedAsItSays(string attributes, string expected) =>
        await Assert.That(Read($"<ol {attributes}><li>x</li><li>y</li></ol>")).IsEqualTo(expected);

    [Test]
    [Arguments("type=circle", "[◦ x] [◦ y]")]
    [Arguments("type=square", "[▪ x] [▪ y]")]
    [Arguments("type=disc", "[• x] [• y]")]
    [Arguments("style=\"list-style-type:circle\"", "[◦ x] [◦ y]")]
    [Arguments("style=\"list-style:square\"", "[▪ x] [▪ y]")]
    [Arguments("style=\"list-style-type:lower-alpha\"", "[a. x] [b. y]")]
    [Arguments("type=1", "[1. x] [2. y]")]
    public async Task ABulletedList_IsMarkedAsItSays(string attributes, string expected) =>
        await Assert.That(Read($"<ul {attributes}><li>x</li><li>y</li></ul>")).IsEqualTo(expected);

    // The items after one with a value count on from it.
    [Test]
    [Arguments("<ol><li>x</li><li value=7>y</li><li>z</li></ol>", "[1. x] [7. y] [8. z]")]
    [Arguments("<ol type=a><li value=3>x</li><li>y</li></ol>", "[c. x] [d. y]")]
    [Arguments("<ol><li value=4.5>x</li><li>y</li></ol>", "[4. x] [5. y]")]
    [Arguments("<ol><li>x</li><li value=junk>y</li></ol>", "[1. x] [2. y]")]
    [Arguments("<ol start=5><li>x</li><li value=2>y</li><li>z</li></ol>", "[5. x] [2. y] [3. z]")]
    [Arguments("<ol><li value=7>x<ol><li>i</li></ol></li><li>y</li></ol>", "[7. x] [>1. i] [8. y]")]
    [Arguments("<ul><li value=7>x</li></ul>", "[• x]")]
    public async Task AnItemsValue_IsItsNumber(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // Word takes no notice of a value under one; HTML counts from it, and has no letter or numeral for it.
    [Test]
    [Arguments("<ol><li value=0>x</li><li>y</li></ol>", "[0. x] [1. y]")]
    [Arguments("<ol><li value=-1>x</li><li>y</li></ol>", "[-1. x] [0. y]")]
    [Arguments("<ol type=a><li value=0>x</li><li>y</li></ol>", "[0. x] [a. y]")]
    public async Task AValueUnderOne_IsCounted(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // An item's type marks those after it too, and its style only itself.
    [Test]
    [Arguments("<ol><li>x</li><li type=a>y</li><li>z</li></ol>", "[1. x] [b. y] [c. z]")]
    [Arguments("<ul><li>x</li><li type=square>y</li><li>z</li></ul>", "[• x] [▪ y] [▪ z]")]
    [Arguments("<ol><li>x</li><li style=\"list-style-type:lower-alpha\">y</li><li>z</li></ol>", "[1. x] [b. y] [3. z]")]
    [Arguments("<ul><li>x</li><li style=\"list-style-type:square\">y</li><li>z</li></ul>", "[• x] [▪ y] [• z]")]
    public async Task AnItem_IsMarkedAsItSays(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // A circle or a square is handed on to the bulleted lists inside, and a disc or a way of numbering is not.
    [Test]
    [Arguments("<ul style=\"list-style-type:square\"><li>x<ul><li>y</li></ul></li></ul>", "[▪ x] [>▪ y]")]
    [Arguments("<ul type=circle><li>x<ol><li>y<ul><li>z</li></ul></li></ol></li></ul>", "[◦ x] [>1. y] [>>◦ z]")]
    [Arguments("<div style=\"list-style-type:square\"><ul><li>x</li></ul><ol><li>y</li></ol></div>", "[▪ x] [1. y]")]
    [Arguments("<ul type=disc><li>x<ul><li>y</li></ul></li></ul>", "[• x] [>◦ y]")]
    [Arguments("<ol type=a><li>x<ol><li>y</li></ol></li></ol>", "[a. x] [>1. y]")]
    [Arguments("<ul type=square><li>x<ul type=disc><li>y<ul><li>z</li></ul></li></ul></li></ul>", "[▪ x] [>• y] [>>▪ z]")]
    public async Task ABullet_IsHandedOn(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // Word marks these all the same, or in decimal; browsers and Morph do as they say.
    [Test]
    [Arguments("<ul style=\"list-style-type:none\"><li>x<p>y</p></li></ul>", "[36: x] [36: y]")]
    [Arguments("<ul style=\"list-style:none\"><li>x</li></ul>", "[36: x]")]
    [Arguments("<ol style=\"list-style:none\"><li>x</li><li style=\"list-style-type:decimal\">y</li></ol>", "[36: x] [2. y]")]
    [Arguments("<ul style=\"list-style:none\"><li></li><li>y</li></ul>", "[36: y]")]
    [Arguments("<ul type=none><li>x</li></ul>", "[36: x]")]
    [Arguments("<ol style=\"list-style-type:lower-latin\"><li>x</li></ol>", "[a. x]")]
    [Arguments("<ol style=\"list-style-type:upper-latin\"><li>x</li></ol>", "[A. x]")]
    [Arguments("<ul type=CIRCLE><li>x</li></ul>", "[◦ x]")]
    public async Task WhereWordIsWorseThanEveryBrowser_TheListDoesAsItSays(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    // A roman numeral ends where the others start, as Word's numbering has it.
    [Test]
    [Arguments("i", "LowerRoman", true)]
    [Arguments("I", "UpperRoman", true)]
    [Arguments("a", "LowerLetter", false)]
    [Arguments("A", "UpperLetter", false)]
    [Arguments("1", "Decimal", false)]
    public async Task ANumber_StandsAsWordsDoes(string type, string format, bool isRightAligned)
    {
        var numbering = HtmlParser.Parse($"<ol type={type}><li>x</li></ol>").FirstParagraph().Properties.Numbering!;
        await Assert.That(numbering.Format.ToString()).IsEqualTo(format);
        await Assert.That(numbering.MarkerRightAligned).IsEqualTo(isRightAligned);
    }

    [Test]
    public async Task ATypedList_IsExportedAsOne()
    {
        var document = await HtmlDocument.LoadAsync("<ol type=a start=3><li>x</li></ol><p>-</p><ol type=I><li>y</li></ol>");
        var exported = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ExportToHtml());
        var lists = exported.QuerySelectorAll("ol");
        await Assert.That(lists[0].GetAttribute("style")).Contains("lower-alpha");
        await Assert.That(lists[1].GetAttribute("style")).Contains("upper-roman");
        await Assert.That(lists[0].GetAttribute("start")).IsEqualTo("3");
    }
}
