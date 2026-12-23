using static HtmlReading;

/// <summary>
/// What no reader of a page sees must not print: a script printed its source, and a style sheet its rules.
/// </summary>
public class HtmlHiddenElementTests
{
    [Test]
    [Arguments("<script>var a = 1;</script>")]
    [Arguments("<style>p { color: red }</style>")]
    [Arguments("<template><p>later</p></template>")]
    [Arguments("<title>page</title>")]
    [Arguments("<datalist><option>choice</option></datalist>")]
    [Arguments("<noembed>embed</noembed>")]
    [Arguments("<noframes>frames</noframes>")]
    [Arguments("<iframe><p>frame</p></iframe>")]
    [Arguments("<p hidden>text</p>")]
    [Arguments("<div style=\"display: none\"><p>text</p></div>")]
    [Arguments("<div style=\"DISPLAY:none !important\">text</div>")]
    [Arguments("<span style=\"color: red; mso-hide: all\">text</span>")]
    public async Task IsNotPrinted(string hidden)
    {
        await Assert.That(Read(hidden)).IsEqualTo("");
        await Assert.That(Read($"<p>a{hidden}</p>")).DoesNotContain("t");
        await Assert.That(Read($"<p>a</p>{hidden}<p>b</p>")).IsEqualTo("[a] [b]");
        await Assert.That(Read($"<table><tr><td>a{hidden}</td></tr></table>")).IsEqualTo("table([a])");
        await Assert.That(Read($"<ul><li>a{hidden}</li></ul>")).IsEqualTo("[• a]");
    }

    [Test]
    public async Task AHiddenItemOrRow_IsLeftOut()
    {
        await Assert.That(Read("<ol><li>a</li><li hidden>b</li><li>c</li></ol>")).IsEqualTo("[1. a] [2. c]");
        await Assert.That(Read("<table><tr><td>a</td></tr><tr style=\"display:none\"><td>b</td></tr></table>")).IsEqualTo("table([a])");
    }

    // Scripting is off, so what stands in for it is shown.
    [Test]
    public async Task NoScript_IsPrinted() =>
        await Assert.That(Read("<noscript><p>a <b>b</b></p></noscript>")).Contains("a ");

    // What a style only says of visibility keeps its place, and Word prints it.
    [Test]
    public async Task AnInvisibleElement_IsPrinted() =>
        await Assert.That(Read("<p style=\"visibility: hidden\">a</p>")).IsEqualTo("[a]");

    [Test]
    public async Task ADocumentsHead_IsNotPrinted() =>
        await Assert.That(Read("<html><head><title>t</title><style>x</style><script>y</script></head><body><p>a</p></body></html>")).IsEqualTo("[a]");
}
