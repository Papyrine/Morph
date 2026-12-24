using static HtmlReading;

/// <summary>
/// A link of an HTML page goes where it went: its runs carry its address, as a Word link's do, for every output
/// that links. Its look is Word's own import's (2026-12-24).
/// </summary>
public class HtmlLinkTests
{
    [Test]
    [Arguments("<p>see <a href=\"https://example.com/x?a=1&amp;b=2\">one <b>two</b></a> now</p>", "[see one @https://example.com/x?a=1&b=2 *two*@https://example.com/x?a=1&b=2  now]")]
    [Arguments("<h2><a href=\"page.htm\">a</a></h2>", "[*a*@page.htm ]")]
    [Arguments("<p><a href=\"#part\">a</a> <a href=\"mailto:a@b.c\">b</a></p>", "[a@#part  b@mailto:a@b.c ]")]
    [Arguments("<table><tr><td><a href=\"https://example.com/\">a</a></td></tr></table>", "table([a@https://example.com/ ])")]
    [Arguments($"<p><a href=\"https://example.com/\"><img src=\"{picture}\"></a></p>", "[picture@https://example.com/ ]")]
    [Arguments("<p><a href=\" https://example.com/\n\">a</a></p>", "[a@https://example.com/ ]")]
    public async Task ItsRuns_CarryItsAddress(string html, string expected) =>
        await Assert.That(Read(html)).IsEqualTo(expected);

    const string picture = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    // The exporters write no such link, so none goes out of the reader that another output might follow.
    [Test]
    [Arguments("javascript:alert(1)")]
    [Arguments(" java\nscript:alert(1)")]
    [Arguments("vbscript:x")]
    [Arguments("data:text/html,x")]
    [Arguments("")]
    public async Task AnAddressThatIsNotSafe_IsLeftOut(string address) =>
        await Assert.That(Read($"<p><a href=\"{address}\">a</a></p>")).IsEqualTo("[a]");

    [Test]
    [Arguments("<a href=\"x\">a</a>", "0000FF", true)]
    [Arguments("<span style=\"color: red\"><a href=\"x\">a</a></span>", "0000FF", true)]
    [Arguments("<a href=\"x\"><font color=\"purple\">a</font></a>", "800080", true)]
    [Arguments("<a href=\"x\" style=\"color: green; text-decoration: none\">a</a>", "008000", false)]
    [Arguments("<u><a href=\"x\" style=\"text-decoration: none\">a</a></u>", "0000FF", false)]
    public async Task IsBlueAndUnderlined_UnlessItsStyleSaysOtherwise(string link, string color, bool underlined)
    {
        var properties = HtmlParser.Parse($"<p>{link}</p>").Paragraph().Runs[0].Properties;
        await Assert.That(properties.ColorHex).IsEqualTo(color);
        await Assert.That(properties.Underline).IsEqualTo(underlined);
    }

    // The target of a link, or nothing at all, is not one.
    [Test]
    [Arguments("<a name=\"part\">a</a>")]
    [Arguments("<a>a</a>")]
    public async Task AnAnchorThatGoesNowhere_IsText(string anchor)
    {
        var run = HtmlParser.Parse($"<p>{anchor}</p>").Paragraph().Runs[0];
        await Assert.That(run.Properties.ColorHex).IsNull();
        await Assert.That(run.Properties.Underline).IsFalse();
        await Assert.That(run.HyperlinkUrl).IsNull();
    }

    [Test]
    public async Task TheExports_Link()
    {
        const string html = "<p><a href=\"https://example.com/\">a</a> <a href=\"javascript:alert(1)\">b</a></p>";

        var exported = await HtmlConverter.ConvertToHtml(html);
        await Assert.That(exported).Contains("<a href=\"https://example.com/\"");
        await Assert.That(exported).DoesNotContain("javascript");
        await Assert.That(await HtmlConverter.ConvertToMarkdown(html)).Contains("](https://example.com/)");
    }
}
