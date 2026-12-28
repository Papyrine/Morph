using Morph.PDFium;
using SkiaSharp;

/// <summary>
/// The font's own ligatures, figures, stylistic sets and contextual alternates, which a run asks for with
/// <c>w14:ligatures</c>, <c>w14:numForm</c>, <c>w14:numSpacing</c>, <c>w14:stylisticSets</c> and
/// <c>w14:cntxtAlts</c>: the glyphs they make of the text, where each is drawn, what the line is broken on,
/// and that every painter draws them. The glyphs, their advances in pixels of Word's 120-dpi grid and the
/// widths a line breaks at are Word 16's (2026-12-24), of the bundled faces.
/// </summary>
public class GlyphFeatureTests
{
    const string old = """<w14:numForm w14:val="oldStyle"/>""";
    const string lining = """<w14:numForm w14:val="lining"/>""";
    const string proportional = """<w14:numSpacing w14:val="proportional"/>""";
    const string tabular = """<w14:numSpacing w14:val="tabular"/>""";
    const string alternates = "<w14:cntxtAlts/>";
    const string kern = """<w:kern w:val="2"/>""";

    static string Ligatures(string value) =>
        $"""<w14:ligatures w14:val="{value}"/>""";

    static string Sets(params int[] ids) =>
        $"<w14:stylisticSets>{string.Concat(ids.Select(_ => $"""<w14:styleSet w14:id="{_}"/>"""))}</w14:stylisticSets>";

    static string Track(int twentieths) =>
        $"""<w:spacing w:val="{twentieths}"/>""";

    static byte[] Build(string text, string properties, string font = "Calibri", int mode = 15, string styles = "", string defaults = "") =>
        TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(text, properties)), styles, font, 36, mode, defaults);

    // Each glyph the first line is drawn by and where it starts, in Word's pixels
    static List<(int Glyph, double X)> Drawn(byte[] docx, string font = "Calibri")
    {
        var run = TextEffectDocument.Lines(docx)[0].Runs[0];
        var metrics = LayoutTestFonts.Resolve(font, run.Properties.Bold, run.Properties.Italic)!;
        return run
            .DrawnGlyphs(metrics, 1, _ => metrics.GlyphId(_), always: true)!
            .Select(_ => ((int) _.Cluster.Glyph, _.X * 120 / 72d))
            .ToList();
    }

    static async Task AssertDrawn(byte[] docx, string expected, string font = "Calibri")
    {
        var drawn = Drawn(docx, font);
        var parts = expected.Split(' ').Select(_ => _.Split(':')).ToList();
        await Assert.That(string.Join(' ', drawn.Select(_ => _.Glyph))).IsEqualTo(string.Join(' ', parts.Select(_ => _[0])));

        var at = 0d;
        for (var index = 0; index < parts.Count; index++)
        {
            await Assert.That(drawn[index].X).IsEqualTo(at).Within(0.01).Because($"glyph {index} of {expected}");
            at += parts[index] is [_, var advance] ? int.Parse(advance) : 0;
        }
    }

    [Test]
    [Arguments(old, "964:30 965:30 966:30 967:30 968:30 969:30 970:30 971:30 972:30 973")]
    [Arguments(lining, "1004:30 1005:30 1006:30 1007:30 1008:30 1009:30 1010:30 1011:30 1012:30 1013")]
    [Arguments(tabular, "1004:30 1005:30 1006:30 1007:30 1008:30 1009:30 1010:30 1011:30 1012:30 1013")]
    [Arguments(proportional, "994:34 995:21 996:29 997:29 998:31 999:29 1000:32 1001:28 1002:32 1003")]
    [Arguments(old + proportional, "954:34 955:21 956:29 957:29 958:32 959:29 960:32 961:28 962:32 963")]
    [Arguments(old + tabular, "964:30 965:30 966:30 967:30 968:30 969:30 970:30 971:30 972:30 973")]
    [Arguments("""<w14:numForm w14:val="default"/>""", "1004:30 1005:30 1006:30 1007:30 1008:30 1009:30 1010:30 1011:30 1012:30 1013")]
    public async Task FiguresAreTheFormAndSpacingAskedFor(string properties, string expected) =>
        await AssertDrawn(Build("0123456789", properties), expected);

    // A pair kerns by the glyphs drawn: an old-style 7 and a full stop, two old-style ones
    [Test]
    public async Task SubstitutedFiguresKernAsThemselves() =>
        await AssertDrawn(
            Build("0123456789 7. 1174", old + proportional + kern),
            "954:34 955:21 956:28 957:29 958:32 959:28 960:30 961:28 962:32 963:32 3:14 961:22 856:15 3:14 955:21 955:19 961:25 958");

    [Test]
    [Arguments("standard", "312:48 3:14 302:32 3:14 427:51 3:14 415:33 3:14 414")]
    [Arguments("contextual", "296:18 296:18 349:14 3:14 296:18 349:14 3:14 410:20 410:20 349:14 3:14 410:20 349:14 3:14 410:20 296")]
    [Arguments("none", "296:18 296:18 349:14 3:14 296:18 349:14 3:14 410:20 410:20 349:14 3:14 410:20 349:14 3:14 410:20 296")]
    public async Task StandardLigaturesAreTheFontsOwn(string value, string expected) =>
        await AssertDrawn(Build("ffi fi tti ti tf", Ligatures(value)), expected);

    [Test]
    [Arguments("discretional", "406:43 3:14 280:45 3:14 296:18 349")]
    [Arguments("standard", "400:23 410:20 3:14 272:25 410:20 3:14 302")]
    [Arguments("standardDiscretional", "406:43 3:14 280:45 3:14 302")]
    [Arguments("all", "406:43 3:14 280:45 3:14 302")]
    public async Task EachKindOfLigatureIsAskedForByItself(string value, string expected) =>
        await AssertDrawn(Build("st ct fi", Ligatures(value)), expected);

    // By a twentieth of a point as by a point, closer or further apart
    [Test]
    [Arguments(20)]
    [Arguments(1)]
    [Arguments(-1)]
    public async Task TrackedTextHasNoLigatures(int twentieths) =>
        await Assert.That(TextEffectDocument.Lines(Build("ffi ti st", Ligatures("all") + Track(twentieths)))[0].Runs[0].Glyphs).IsNull();

    // The figures and sets of tracked text stay, each glyph a point (1.67 pixels, drawn as two) further on
    [Test]
    [Arguments(old, "0123", "964:32 965:32 966:32 967")]
    [Arguments(old + "<w14:stylisticSets><w14:styleSet w14:id=\"4\"/></w14:stylisticSets>", "gg", "341:34 341")]
    public async Task TrackedTextKeepsItsFigures(string properties, string text, string expected) =>
        await AssertDrawn(Build(text, properties + Track(20)), expected);

    // The ligature's glyph is stretched, and is one glyph to the pen
    [Test]
    public async Task StretchedTextKeepsItsLigatures()
    {
        var drawn = Drawn(Build("office ti", Ligatures("standard") + """<w:w w:val="150"/>"""));
        await Assert.That(string.Join(' ', drawn.Select(_ => _.Glyph))).IsEqualTo("381 312 272 286 3 415");
    }

    // The set's glyph where the font has one, and the character's own where it has none
    [Test]
    [Arguments(4, "265:33 613:33 139:33 142:33 302:33 616:33 137")]
    [Arguments(5, "266:33 613:33 267:33 290:33 306:33 616:33 137")]
    [Arguments(6, "266:33 613:33 277:33 296:33 310:33 616:33 137")]
    [Arguments(7, "136:33 615:33 139:33 142:33 148:33 616:33 137")]
    [Arguments(8, "136:33 614:33 139:33 142:33 148:33 616:33 137")]
    [Arguments(9, "136:33 613:33 139:33 142:33 148:33 616:33 137")]
    public async Task AStylisticSetIsTheFonts(int set, string expected) =>
        await AssertDrawn(Build("f0ilr1g", Sets(set), "Consolas"), expected, "Consolas");

    // Two sets on are none, and a number that is no set, or one that is off, is not one of them
    [Test]
    [Arguments("""<w14:styleSet w14:id="4"/><w14:styleSet w14:id="5"/>""", false)]
    [Arguments("""<w14:styleSet w14:id="5"/><w14:styleSet w14:id="4"/>""", false)]
    [Arguments("""<w14:styleSet w14:id="4"/><w14:styleSet w14:id="4"/>""", true)]
    [Arguments("""<w14:styleSet w14:id="4"/><w14:styleSet w14:id="21"/>""", true)]
    [Arguments("""<w14:styleSet w14:id="4"/><w14:styleSet w14:id="0"/>""", true)]
    [Arguments("""<w14:styleSet w14:id="4"/><w14:styleSet w14:id="5" w14:val="0"/>""", true)]
    [Arguments("""<w14:styleSet w14:id="4" w14:val="0"/>""", false)]
    [Arguments("", false)]
    public async Task OnlyOneSetIsDrawn(string sets, bool drawn) =>
        await AssertDrawn(Build("gg", $"<w14:stylisticSets>{sets}</w14:stylisticSets>"), drawn ? "341:32 341" : "336:28 336");

    [Test]
    [Arguments(alternates, true)]
    [Arguments("""<w14:cntxtAlts w14:val="1"/>""", true)]
    [Arguments("""<w14:cntxtAlts w14:val="0"/>""", false)]
    [Arguments("", false)]
    public async Task ContextualAlternatesAreAskedFor(string properties, bool drawn)
    {
        var glyphs = Drawn(Build("-&gt; &lt;-", properties, "Playfair Display"), "Playfair Display").Select(_ => _.Glyph);
        await Assert.That(string.Join(' ', glyphs)).IsEqualTo(drawn ? "977 3 981" : "895 958 3 959 895");
    }

    // Century Gothic's hinting makes its 10pt i and v a pixel wider than their advances round to, which Word
    // draws in a run that asks for nothing and not in one that asks for something, whatever comes of it
    [Test]
    [Arguments("", 4)]
    [Arguments("""<w14:ligatures w14:val="none"/>""", 4)]
    [Arguments("""<w14:numForm w14:val="default"/>""", 4)]
    [Arguments("<w14:stylisticSets/>", 4)]
    [Arguments("""<w14:stylisticSets><w14:styleSet w14:id="21"/></w14:stylisticSets>""", 4)]
    [Arguments("""<w14:cntxtAlts w14:val="0"/>""", 4)]
    [Arguments("""<w14:ligatures w14:val="contextual"/>""", 3)]
    [Arguments(old, 3)]
    [Arguments(proportional, 3)]
    [Arguments("""<w14:stylisticSets><w14:styleSet w14:id="4"/><w14:styleSet w14:id="5"/></w14:stylisticSets>""", 3)]
    [Arguments(alternates, 3)]
    public async Task ARunThatAsksIsDrawnAtUnhintedWidths(string properties, int pixels) =>
        await Assert.That(Drawn(Build("ii", properties + """<w:sz w:val="20"/>""", "Century Gothic"), "Century Gothic")[1].X).IsEqualTo(pixels).Within(0.01);

    // Modes 12 and 14 draw every run by its characters' own glyphs
    [Test]
    [Arguments(12)]
    [Arguments(14)]
    public async Task OlderDocumentsHaveNone(int mode) =>
        await Assert.That(TextEffectDocument.Lines(Build("0123 gg", old + proportional + Sets(4) + alternates, mode: mode))[0].Runs[0].Glyphs).IsNull();

    // The measure at which " xx" comes to fit after twenty glyphs of 24pt, stepped 1.2pt at a time: by the
    // glyphs drawn, not by the letters, which come to 269.5, 252.2, 154.5 and 339.1pt
    [Test]
    [Arguments("Calibri", old + proportional, "00112233445566778899", 264.0)]
    [Arguments("Calibri", "", "00112233445566778899", 268.8)]
    [Arguments("Calibri", "<w14:stylisticSets><w14:styleSet w14:id=\"4\"/></w14:stylisticSets>", "gggggggggggggggggggg", 278.4)]
    [Arguments("Calibri", """<w14:ligatures w14:val="standard"/>""", "fifififififififififi", 152.4)]
    [Arguments("Playfair Display", alternates, "a-&gt;a-&gt;a-&gt;a-&gt;a-&gt;a-&gt;a-&gt;a-&gt;", 256.8)]
    public async Task TheLineIsBrokenOnTheGlyphsDrawn(string font, string properties, string text, double tooNarrow)
    {
        await Assert.That(CountLines(tooNarrow)).IsEqualTo(2);
        await Assert.That(CountLines(tooNarrow + 1.2)).IsEqualTo(1);

        int CountLines(double measure)
        {
            var indent = $"""<w:ind w:right="{(468 - measure) * 20:0}"/>""";
            // The faces of the word after are the document's, as the probe had them
            var face = $"""<w:rFonts w:ascii="{font}" w:hAnsi="{font}"/>""";
            var body = TextEffectDocument.Paragraph(TextEffectDocument.Run(text + " xx", face + properties), indent);
            return TextEffectDocument.Lines(TextEffectDocument.Build(body, font: "Calibri", size: 24)).Count;
        }
    }

    // A line with a tab in it is drawn as one without is, each glyph on the pixel its text brings the pen to
    [Test]
    public async Task ATabbedLineHasThemToo()
    {
        var docx = Build("""ti</w:t><w:tab/><w:t>fi 12""", Ligatures("standard") + old);
        var metrics = LayoutTestFonts.Resolve("Calibri", false, false)!;
        var runs = TextEffectDocument.Lines(docx)[0].Runs.Where(_ => _.Glyphs != null).ToList();
        await Assert.That(runs.Count).IsEqualTo(2);
        await Assert.That(runs[1].GlyphX).IsNotNull();

        var drawn = runs[1].DrawnGlyphs(metrics, 1, _ => metrics.GlyphId(_))!;
        await Assert.That(string.Join(' ', drawn.Select(_ => _.Cluster.Glyph))).IsEqualTo("302 3 965 966");
        await Assert.That((double) drawn[1].X).IsEqualTo(metrics.GlyphAdvanceUnits(302) * 36d / metrics.UnitsPerEm).Within(0.6);
    }

    // A word too long for its line is cut between any two letters, and each piece shaped as it stands
    [Test]
    public async Task AnOverlongWordIsShapedLineByLine()
    {
        var lines = TextEffectDocument.Lines(TextEffectDocument.Build(
            TextEffectDocument.Paragraph(TextEffectDocument.Run(string.Concat(Enumerable.Repeat("fi", 60)), Ligatures("standard"))),
            font: "Calibri",
            size: 36));
        await Assert.That(lines.Count).IsGreaterThan(1);
        foreach (var run in lines.Select(_ => _.Runs.Single()))
        {
            await Assert.That(run.Glyphs!.Sum(_ => _.Length)).IsEqualTo(run.Text.Length);
            await Assert.That(run.GlyphX!.Count).IsEqualTo(run.Text.Length);
        }
    }

    // Each property comes down the ladder by itself, and a run's sets take the place of its style's
    [Test]
    [Arguments("0123", "", "964:30 965:30 966:30 967")]
    [Arguments("0123", """<w14:numForm w14:val="default"/>""", "1004:30 1005:30 1006:30 1007")]
    [Arguments("0123", proportional, "954:34 955:21 956:29 957")]
    [Arguments("gg", "", "336:28 336")]
    [Arguments("gg", """<w14:stylisticSets><w14:styleSet w14:id="4"/></w14:stylisticSets>""", "341:32 341")]
    [Arguments("gg", """<w14:stylisticSets><w14:styleSet w14:id="5" w14:val="0"/></w14:stylisticSets>""", "336:28 336")]
    [Arguments("gg", "<w14:stylisticSets/>", "336:28 336")]
    public async Task AStylesFeaturesAreItsRunsUnlessTheRunSays(string text, string properties, string expected)
    {
        var styles = TextEffectDocument.Style("character", "Fancy", old + Sets(5));
        await AssertDrawn(Build(text, """<w:rStyle w:val="Fancy"/>""" + properties, styles: styles), expected);
        await AssertDrawn(Build(text, properties, defaults: old + Sets(5)), expected);
    }

    // Letters that a ligature joins stay one text: what a search, a selection and a PDF's reader find
    [Test]
    public async Task ThePageStillReadsAsItsLetters()
    {
        var docx = Build("office 0123", Ligatures("standard") + old);
        await Assert.That(TextEffectDocument.Lines(docx)[0].Runs[0].Text).IsEqualTo("office 0123");

        var pdf = PdfRenderer.Render(TextEffectDocument.Parse(docx), new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        using var document = PdfiumDocument.Load(pdf);
        using var page = document.LoadPage(0);
        await Assert.That(page.GetText()!.Trim()).IsEqualTo("office 0123");
    }

    // The crossbar of Calibri's ti joins its two letters, which stand apart without it, and its old-style 3
    // reaches below the line. Asked in each way a run is drawn: at Word's pen, by advances after a tab,
    // kerned, stretched, and made bold and slanted out of a face with neither.
    [Test]
    [Arguments("", false)]
    [Arguments(kern, false)]
    [Arguments("", true)]
    [Arguments(kern, true)]
    [Arguments("""<w:w w:val="150"/>""", false)]
    public async Task EveryPainterDrawsTheGlyphMeasured(string more, bool tabbed)
    {
        foreach (var asked in new[] {true, false})
        {
            var ligatures = Ligatures(asked ? "standard" : "none");
            await AssertInk("ti", ligatures + more, tabbed, asked, (page, box) => CountGroups(page, box) == (asked ? 1 : 2));
            await AssertInk("333", (asked ? old : "") + ligatures + more, tabbed, asked, (page, box) => InkBelow(page, box) == asked);
        }

        static async Task AssertInk(string text, string properties, bool tabbed, bool asked, Func<SKBitmap, SKRectI, bool> holds)
        {
            const int dpi = 144;
            var content = tabbed ? $"</w:t><w:tab/><w:t>{text}" : text;
            var docx = TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(content, properties)), font: "Calibri", size: 72);
            var line = TextEffectDocument.Lines(docx)[0];
            var baseline = (int) (line.Baseline * dpi / 72);
            foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), dpi))
            {
                using (page)
                {
                    await Assert.That(holds(page, new(0, 0, page.Width, baseline))).IsTrue().Because($"{painter}: {text}, {properties}");
                }
            }
        }
    }

    // How many stretches of columns have ink in the letters' upright part
    static int CountGroups(SKBitmap page, SKRectI box)
    {
        var groups = 0;
        var inked = false;
        for (var x = box.Left; x < box.Right; x++)
        {
            var ink = HasInk(page, x, box.Top, box.Bottom);
            if (ink && !inked)
            {
                groups++;
            }

            inked = ink;
        }

        return groups;
    }

    static bool InkBelow(SKBitmap page, SKRectI box) =>
        Enumerable.Range(0, page.Width).Any(_ => HasInk(page, _, box.Bottom + 8, box.Bottom + 60));

    static bool HasInk(SKBitmap page, int x, int top, int bottom)
    {
        for (var y = top; y < bottom; y++)
        {
            if (page.GetPixel(x, y).Red < 128)
            {
                return true;
            }
        }

        return false;
    }

    // Shadow, outline and gradient are each the same glyphs again
    [Test]
    public async Task SvgGivesALigatureOnePlaceAndAsksForItsFeature()
    {
        const string shadow = """<w14:shadow w14:blurRad="0" w14:dist="38100" w14:dir="0"><w14:srgbClr w14:val="FF0000"/></w14:shadow>""";
        var markup = ShapePainters.Svg(TextEffectDocument.Parse(Build("motion 12", Ligatures("standard") + old + shadow)));
        var texts = Regex.Matches(markup, "<text[^>]*>.*?</text>").Select(_ => _.Value).ToList();
        await Assert.That(texts.Count).IsEqualTo(2);
        foreach (var text in texts)
        {
            await Assert.That(text).Contains(""" style="font-feature-settings:'liga','onum'">""");
            await Assert.That(Regex.Replace(text, "<tspan x=\"([^\"]*)\">([^<]*)</tspan>", _ => $"[{_.Groups[2].Value}:{_.Groups[1].Value.Split(' ').Length}]")).EndsWith(">[mo:2][ti:1][on12:4]</text>");
        }
    }

    // A glyph its neighbours chose is not one a browser makes of the letter by itself: Work Sans' short j
    // after a g is written as its outline, and the j after an a as text
    [Test]
    public async Task SvgWritesAGlyphItsNeighboursChoseAsAnOutline()
    {
        var markup = ShapePainters.Svg(TextEffectDocument.Parse(Build("gj aj", alternates, "Work Sans")));
        await Assert.That(markup).Contains(">gaj</tspan></text>");
        await Assert.That(Regex.Count(markup, "<path d=\"M[^\"]*Z\" fill=")).IsEqualTo(1);
    }

    [Test]
    [Arguments(old, "'onum'")]
    [Arguments(lining + tabular, "'lnum', 'tnum'")]
    [Arguments("""<w14:stylisticSets><w14:styleSet w14:id="4"/></w14:stylisticSets>""", "'ss04'")]
    [Arguments("""<w14:stylisticSets><w14:styleSet w14:id="4"/><w14:styleSet w14:id="5"/></w14:stylisticSets>""", null)]
    [Arguments("""<w14:ligatures w14:val="all"/>""", "'hlig', 'dlig'")]
    [Arguments("""<w14:ligatures w14:val="standard"/>""", null)]
    [Arguments(alternates, null)]
    public async Task HtmlAsksForWhatABrowserDoesNotUseUnasked(string properties, string? features)
    {
        using var stream = new MemoryStream(Build("gg 12", properties));
        var html = DocumentConverter.ConvertToHtml(stream);
        var found = Regex.Match(html, "font-feature-settings: ([^;\"]*)");
        await Assert.That(found.Success ? found.Groups[1].Value : null).IsEqualTo(features);
    }

    // Two runs alike but for a feature are not one
    [Test]
    public async Task HtmlKeepsRunsOfOtherFiguresApart()
    {
        var body = TextEffectDocument.Paragraph(TextEffectDocument.Run("12") + TextEffectDocument.Run("34", old));
        using var stream = new MemoryStream(TextEffectDocument.Build(body, font: "Calibri"));
        await Assert.That(DocumentConverter.ConvertToHtml(stream)).Contains("""font-feature-settings: 'onum';">34</span>""");
    }
}
