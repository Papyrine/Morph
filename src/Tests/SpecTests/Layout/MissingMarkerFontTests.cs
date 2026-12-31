/// <summary>
/// A list marker whose own font is not available is drawn in its paragraph's. Word's nested bullet is an "o" in
/// Courier New, which Linux does not have, and the raster painters throw for a font they cannot find: since a
/// marker is drawn in the font its level states, a document whose own text could be drawn could not be.
/// </summary>
public class MissingMarkerFontTests
{
    const string missing = "Missing Face";

    // An item whose mark is in Arial and its text in Georgia
    static ParsedDocument Parse(string level, string mark = "", string run = "Georgia") =>
        RawDocx.Parse(RawDocx.Build(
            $"""
             <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>{mark}</w:rPr></w:pPr><w:r><w:rPr>{Font(run)}</w:rPr><w:t>Item</w:t></w:r></w:p>
             """,
            styles:
            $"""
             <w:docDefaults><w:rPrDefault><w:rPr>{Font("Arial")}<w:sz w:val="40"/></w:rPr></w:rPrDefault></w:docDefaults>
             """,
            numbering:
            $"""
             <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2000" w:hanging="2000"/></w:pPr><w:rPr>{level}</w:rPr></w:lvl></w:abstractNum>
             <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
             """));

    static string Font(string family) =>
        $"""<w:rFonts w:ascii="{family}" w:hAnsi="{family}"/>""";

    static PlacedLine Line(ParsedDocument document, Func<string, string?>? fontFallback = null)
    {
        using var resolver = LayoutFonts.CreateResolver(ProjectFonts.Directory, fontFallback);
        return new Fragmenter(LayoutFonts.Measurer(resolver, compatibility: document.Compatibility), document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages
            .SelectMany(_ => _.Items.OfType<PlacedLine>())
            .Single(_ => _.Runs.Count > 0);
    }

    static RunProperties Marker(ParsedDocument document, Func<string, string?>? fontFallback = null) =>
        Line(document, fontFallback).Runs.Single(_ => _.Text == "o").Properties;

    static void Render(string backend, ParsedDocument document)
    {
        if (backend == "pdf")
        {
            PdfRenderer.Render(document, new() {FontDirectory = ProjectFonts.Directory});
            return;
        }

        var options = new ImageExportOptions
        {
            Dpi = 30,
            FontDirectory = ProjectFonts.Directory
        };
        if (backend == "skia")
        {
            SkiaDocumentConverter.RenderPagesCounted(document, options, _ => _(Stream.Null));
        }
        else
        {
            ImageSharpDocumentConverter.RenderPagesCounted(document, options, _ => _(Stream.Null));
        }
    }

    [Test]
    [Arguments("skia")]
    [Arguments("imagesharp")]
    [Arguments("pdf")]
    public async Task TheDocumentIsDrawn(string backend) =>
        await Assert.That(() => Render(backend, Parse(Font(missing)))).ThrowsNothing();

    /// <summary>The mark's font, which Word draws a marker in when its level states none.</summary>
    [Test]
    public async Task TheMarkerIsInTheMarksFont() =>
        await Assert.That(Marker(Parse(Font(missing))).FontFamily).IsEqualTo("Arial");

    [Test]
    public async Task WithoutTheMarksFont_ItIsInTheTexts()
    {
        await Assert.That(Marker(Parse(Font(missing), mark: Font("Another Missing Face"))).FontFamily).IsEqualTo("Georgia");
        await Assert.That(Marker(Parse("", mark: Font(missing))).FontFamily).IsEqualTo("Georgia");
    }

    [Test]
    public async Task AFontThatIsHere_IsTheMarkers() =>
        await Assert.That(Marker(Parse(Font("Courier New"))).FontFamily).IsEqualTo("Courier New");

    /// <summary>What the caller puts in a missing font's place is asked for first, and the marker keeps its name.</summary>
    [Test]
    public async Task TheCallersFallback_ComesFirst()
    {
        var marker = Marker(Parse(Font(missing)), _ => _ == missing ? "Verdana" : null);

        await Assert.That(marker.FontFamily).IsEqualTo(missing);
    }

    [Test]
    public async Task TheRestOfTheLevelsLook_IsKept()
    {
        var marker = Marker(Parse($"""{Font(missing)}<w:b/><w:color w:val="FF0000"/><w:sz w:val="60"/>"""));

        await Assert.That((marker.FontFamily, marker.Bold, marker.ColorHex, marker.FontSizePoints)).IsEqualTo(("Arial", true, "FF0000", 30));
    }

    /// <summary>
    /// The line and the text's place in it are those of a marker whose level states no font, not of one measured in
    /// the default font, which is what a missing one is measured in.
    /// </summary>
    [Test]
    public async Task ItIsMeasuredInTheFontItIsDrawnIn()
    {
        var expected = Line(Parse("", run: "Arial"));
        var actual = Line(Parse(Font(missing), run: "Arial"));

        await Assert.That(actual.Height).IsEqualTo(expected.Height);
        await Assert.That(actual.Runs.Select(_ => (_.Text, _.X, _.Width))).IsEquivalentTo(expected.Runs.Select(_ => (_.Text, _.X, _.Width)));
    }

    /// <summary>A bullet on a slide, which has a font of its own rather than a look.</summary>
    [Test]
    public async Task ASlidesBullet_IsInTheTextsFont()
    {
        var paragraph = new ParagraphElement
        {
            Runs =
            [
                new()
                {
                    Text = "Item",
                    Properties = new()
                    {
                        FontFamily = "Georgia",
                        FontSizePoints = 20
                    }
                }
            ],
            Properties = new()
            {
                Numbering = new()
                {
                    Text = "o",
                    FontFamily = missing,
                    DrawsInOwnFont = true
                }
            }
        };

        await Assert.That(Marker(Doc(paragraph)).FontFamily).IsEqualTo("Georgia");
    }

    /// <summary>Text is not a marker: a font it names and the directory does not hold is still an error.</summary>
    [Test]
    public async Task TextInAMissingFont_StillThrows() =>
        await Assert.That(() => Render("skia", Parse("", run: missing))).Throws<InvalidOperationException>();
}
