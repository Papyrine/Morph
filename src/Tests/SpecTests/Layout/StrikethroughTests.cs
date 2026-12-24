using SkiaSharp;

/// <summary>
/// Where text is struck through (<see cref="PlacedRun.Strike"/>): at its font's own stroke, to the pixel, and
/// not by the line it is on, which larger text, emphasis marks, a phonetic guide or the spacing rule may have
/// deepened. The numbers are Word 16's (2026-12-24, read off its XPS, in pixels of its 120-dpi grid: 0.6pt).
/// </summary>
public class StrikethroughTests
{
    const double pixel = 0.6;

    static byte[] Build(string runs, double size = 24, string font = "Arial", string paragraph = "") =>
        TextEffectDocument.Build(TextEffectDocument.Paragraph(runs, paragraph), size: size, font: font);

    static List<PlacedRun> Struck(byte[] docx) =>
        TextEffectDocument.Lines(docx)[0].Runs.Where(_ => _ is {InkOnly: false, Strike: not null}).ToList();

    static async Task AssertStrike(PlacedRun run, double above, double thickness)
    {
        await Assert.That(run.Strike!.Value.Above / pixel).IsEqualTo(above).Within(0.01);
        await Assert.That(run.Strike!.Value.Thickness / pixel).IsEqualTo(thickness).Within(0.01);
    }

    // How far over the baseline the rule's top is, and how thick it is
    [Test]
    [Arguments("Arial", 9d, 4, 1)]
    [Arguments("Arial", 16d, 7, 1)]
    [Arguments("Arial", 24d, 10, 2)]
    [Arguments("Arial", 48d, 21, 4)]
    [Arguments("Calibri", 11d, 5, 1)]
    [Arguments("Calibri", 16d, 7, 2)]
    [Arguments("Calibri", 24d, 10, 3)]
    [Arguments("Calibri", 48d, 20, 5)]
    [Arguments("Times New Roman", 48d, 21, 4)]
    [Arguments("Aptos", 9d, 5, 1)]
    [Arguments("Aptos", 24d, 14, 2)]
    [Arguments("Aptos", 48d, 29, 4)]
    [Arguments("Consolas", 48d, 20, 4)]
    public async Task ItIsTheFontsOwnStroke(string font, double size, double above, double thickness)
    {
        foreach (var strike in new[] {"<w:strike/>", "<w:dstrike/>"})
        {
            await AssertStrike(Struck(Build(TextEffectDocument.Run("Hxgy", strike), size, font)).Single(), above, thickness);
        }
    }

    // A raised or lowered run's goes with it, at the size it is drawn: 52px of 80
    [Test]
    [Arguments("superscript")]
    [Arguments("subscript")]
    public async Task ItIsAsLargeAsTheTextIsDrawn(string alignment) =>
        await AssertStrike(Struck(Build(TextEffectDocument.Run("Hxgy", $"""<w:strike/><w:vertAlign w:val="{alignment}"/>"""), 48)).Single(), 13, 3);

    // One rule through a run's capitals and small capitals, and through what its font has no glyphs for
    [Test]
    [Arguments("Hxgy", "<w:smallCaps/>")]
    [Arguments("Hx\u6F22\u5B57", """<w:rFonts w:eastAsia="MS Gothic"/>""")]
    public async Task ItIsLevelAlongTheRun(string text, string properties)
    {
        var document = TextEffectDocument.Parse(Build(TextEffectDocument.Run(text, "<w:strike/>" + properties), 48));
        var options = new ImageExportOptions
        {
            FontDirectory = ProjectFonts.Directory
        };
        var runs = ImageSharpDocumentConverter.Layout(document, options).Pages[0].Items.OfType<PlacedLine>().First().Runs;
        await Assert.That(runs.Count).IsEqualTo(2);
        foreach (var run in runs)
        {
            await AssertStrike(run, 21, 4);
        }
    }

    // As is the underline: 8px under the baseline and 6 thick for both, near enough (TextDecorations)
    [Test]
    public async Task TheUnderlineOfSmallCapitalsIsLevel()
    {
        var runs = TextEffectDocument.Lines(Build(TextEffectDocument.Run("Hxgy", """<w:smallCaps/><w:u w:val="single"/>"""), 48))[0].Runs;
        var rules = new List<TextDecorations.Rule>();
        foreach (var run in runs)
        {
            TextDecorations.Collect(run.Properties, run.Text, run.X, run.Width, 100, 40, _ => 0, rules, []);
        }

        await Assert.That(rules.Count).IsEqualTo(2);
        await Assert.That(rules[1].Y).IsEqualTo(rules[0].Y);
        await Assert.That(rules[1].Thickness).IsEqualTo(rules[0].Thickness).And.IsEqualTo(3f);
    }

    [Test]
    public async Task ADoubleOneIsEitherSideOfIt()
    {
        var run = Struck(Build(TextEffectDocument.Run("Hxgy", "<w:dstrike/>"))).Single();
        var rules = new List<TextDecorations.Rule>();
        TextDecorations.Collect(run.Properties, run.Text, run.X, run.Width, 100, 40, _ => 0, rules, [], run.Strike);

        // The upper from 12 to 10px over the baseline, the lower from 8 to 6
        await Assert.That(rules.Select(_ => Math.Round((100 - _.Y) / pixel, 2))).IsEquivalentTo([11d, 7d]);
        await Assert.That(rules.All(_ => Math.Abs(_.Thickness / pixel - 2) < 0.01)).IsTrue();
    }

    // Through the spaces of 72pt "a    a", its rule 18.6 to 15pt over the baseline, on lines deeper than its own
    [Test]
    [Arguments("", "")]
    [Arguments("""<w:em w:val="dot"/>""", "")]
    [Arguments("", """<w:spacing w:line="2400" w:lineRule="exact"/>""")]
    public async Task EveryPainterStrikesItThere(string properties, string paragraph)
    {
        var docx = Build(TextEffectDocument.Run("a    a", """<w:strike/><w:color w:val="C00000"/>""" + properties), 72, paragraph: paragraph);
        var baseline = TextEffectDocument.Lines(docx)[0].Baseline;
        foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), 72))
        {
            using (page)
            {
                await Assert.That(At(page, 16.8)).IsEqualTo(new SKColor(0xC0, 0, 0)).Because(painter);
                await Assert.That(At(page, 20.8)).IsEqualTo(SKColors.White).Because(painter);
                await Assert.That(At(page, 12.8)).IsEqualTo(SKColors.White).Because(painter);
            }
        }

        SKColor At(SKBitmap page, double above) =>
            page.GetPixel((int) (TextEffectDocument.Left + 80), (int) (baseline - above));
    }
}
