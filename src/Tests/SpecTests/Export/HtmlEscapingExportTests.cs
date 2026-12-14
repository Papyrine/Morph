/// <summary>
/// Text the document supplies reaches the export's CSS as well as its markup: a font's name, a
/// bullet's glyph. Each is the author's own text, so it is escaped as CSS reads it and cannot close
/// the attribute or the <c>&lt;style&gt;</c> element it is written into.
/// </summary>
public class HtmlEscapingExportTests
{
    const string hostileName = "x\" onmouseover=\"alert(1)";

    static Run FontRun(string text, string font) =>
        new()
        {
            Text = text,
            Properties = new()
            {
                FontFamily = font,
                FontSizePoints = 11
            }
        };

    static async Task AssertNoHandler(string html)
    {
        var document = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
        await Assert.That(document.QuerySelectorAll("[onmouseover]").Length).IsEqualTo(0);
    }

    /// <summary>
    /// The document's dominant face goes on the body, and any other on the run's span: neither may
    /// let a <c>w:rFonts</c> holding a quote add an attribute.
    /// </summary>
    [Test]
    public async Task AFontNameCannotCloseTheStyleAttribute()
    {
        var html = HtmlExporter.Export(Doc(Para(
            FontRun("most of the text is in this face", hostileName),
            FontRun("and a little in another", $"{hostileName}2"))));

        await AssertNoHandler(html);
        await Assert.That(html).Contains("""<body style="font-family: 'x\22  onmouseover=\22 alert(1)', sans-serif""");
        await Assert.That(html).Contains("""<span style="font-family: 'x\22  onmouseover=\22 alert(1)2', sans-serif""");
    }

    /// <summary>Quotes and backslashes in a name are escaped as CSS escapes them.</summary>
    [Test]
    public async Task QuotesAndBackslashesInAFontName_AreEscaped()
    {
        var html = HtmlExporter.Export(Doc(Para(FontRun("text", @"Bob's \Face"))));

        await Assert.That(html).Contains(@"font-family: 'Bob\'s \\Face', sans-serif");
    }

    /// <summary>
    /// A name that is one CSS identifier stays bare, as before; one that is not (a leading digit)
    /// is a string, which a bare name could not be.
    /// </summary>
    [Test]
    public async Task OnlyANameThatIsNotAnIdentifier_IsQuoted()
    {
        await Assert.That(HtmlExporter.Export(Doc(Para(FontRun("text", "Calibri"))))).Contains("font-family: Calibri, sans-serif");
        await Assert.That(HtmlExporter.Export(Doc(Para(FontRun("text", "Calibri Light"))))).Contains("font-family: 'Calibri Light', Calibri, sans-serif");
        await Assert.That(HtmlExporter.Export(Doc(Para(FontRun("text", "8514oem"))))).Contains("font-family: '8514oem', sans-serif");
    }

    /// <summary>
    /// A bullet glyph the browser has no keyword for is a CSS string marker, and the glyph is the
    /// level text's own: a quote in it must not close the list's style attribute.
    /// </summary>
    [Test]
    public async Task ABulletGlyphCannotCloseTheStyleAttribute()
    {
        var html = HtmlExporter.Export(Doc(
            ListItem("\" onmouseover=\"alert", 18, "first"),
            ListItem("\" onmouseover=\"alert", 18, "second")));

        await AssertNoHandler(html);
        await Assert.That(html).Contains("""list-style-type: '\22  onmouseover=\22 alert '""");
    }

    /// <summary>An unwarped WordArt is set as text in its face, which is escaped the same way.</summary>
    [Test]
    public async Task AWordArtFaceCannotCloseTheStyleAttribute()
    {
        var html = HtmlExporter.Export(Doc(new WordArtElement
        {
            Text = "Title",
            WidthPoints = 200,
            HeightPoints = 40,
            FontFamily = hostileName
        }));

        await AssertNoHandler(html);
        await Assert.That(html).Contains("""font-family: 'x\22  onmouseover=\22 alert(1)', sans-serif""");
    }
}
