/// <summary>
/// A run's <c>w:position</c> draws it that far above or below the baseline, and its line takes the
/// reach on after the spacing rule: a raised run's above, a lowered run's below, unscaled by a multiple
/// and not absorbed by an at-least minimum; an exact line keeps its height. Word-probed
/// (_probe_position, _position2 and _position3 with nothing moved, 2026-12-17, XPS-read, 12pt Calibri):
/// raised 6, 12 and 24pt and lowered 6 and 24pt at single, 1.5 and double spacing and at least 18 and
/// 40pt, every line moved by exactly the shift. The engine had drawn no run's w:position before then.
/// </summary>
public class PositionLayoutTests
{
    // Three one-line paragraphs: a plain one, one with a word moved by shift half-points, a plain one.
    static List<PlacedLine> Lines(int shift, string spacing)
    {
        const string font = """<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="24"/>""";
        var pPr = $"""<w:pPr><w:spacing w:after="0" {spacing}/></w:pPr>""";

        static string Run(string text, string extra = "") =>
            $"""<w:r><w:rPr>{font}{extra}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";
        var body =
            $"<w:p>{pPr}{Run("Plain before")}</w:p>" +
            $"<w:p>{pPr}{Run("Line with ")}{Run("MOVED", $"<w:position w:val=\"{shift}\"/>")}{Run(" word")}</w:p>" +
            $"<w:p>{pPr}{Run("Plain after")}</w:p>";
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write(
                $"""
                 <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}
                 <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
                 </w:body></w:document>
                 """);
        }

        stream.Position = 0;
        var document = new DocumentParser().Parse(stream);
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility).Layout(document.Elements, document.PageSettings);
        return [.. laidOut.Pages.Single().Items.OfType<PlacedLine>()];
    }

    const string single = "";
    const string onePointFive = """w:line="360" w:lineRule="auto" """;
    const string twice = """w:line="480" w:lineRule="auto" """;
    const string atLeast18 = """w:line="360" w:lineRule="atLeast" """;
    const string atLeast40 = """w:line="800" w:lineRule="atLeast" """;
    const string exactly18 = """w:line="360" w:lineRule="exact" """;

    [Test]
    [Arguments(12, single)]
    [Arguments(48, single)]
    [Arguments(24, twice)]
    [Arguments(48, twice)]
    [Arguments(48, onePointFive)]
    [Arguments(48, atLeast18)]
    [Arguments(24, atLeast40)]
    [Arguments(48, atLeast40)]
    public async Task ARaisedRun_PushesItsLineDownByTheRaise(int shift, string spacing)
    {
        var plain = Lines(0, spacing);
        var moved = Lines(shift, spacing);
        var raise = shift / 2f;

        // Its line's baseline is the raise further down; the line after it moves with it and no more.
        await Assert.That(moved[1].Baseline - plain[1].Baseline).IsEqualTo(raise).Within(0.01f);
        await Assert.That(moved[2].Baseline - plain[2].Baseline).IsEqualTo(raise).Within(0.01f);

        // The word is drawn the raise above it.
        var word = moved[1].Runs.Single(_ => _.Text == "MOVED");
        await Assert.That(word.BaselineShift).IsEqualTo(raise).Within(0.01f);
    }

    [Test]
    [Arguments(-12, single)]
    [Arguments(-48, single)]
    [Arguments(-48, atLeast18)]
    public async Task ALoweredRun_PushesTheNextLineDownByTheDrop(int shift, string spacing)
    {
        var plain = Lines(0, spacing);
        var moved = Lines(shift, spacing);
        var drop = -shift / 2f;

        await Assert.That(moved[1].Baseline - plain[1].Baseline).IsEqualTo(0).Within(0.01f);
        await Assert.That(moved[2].Baseline - plain[2].Baseline).IsEqualTo(drop).Within(0.01f);
        await Assert.That(moved[1].Runs.Single(_ => _.Text == "MOVED").BaselineShift).IsEqualTo(-drop).Within(0.01f);
    }

    [Test]
    [Arguments(48)]
    [Arguments(-48)]
    public async Task AnExactLine_KeepsItsHeight_AndTheWordStillMoves(int shift)
    {
        var plain = Lines(0, exactly18);
        var moved = Lines(shift, exactly18);

        await Assert.That(moved[1].Baseline).IsEqualTo(plain[1].Baseline).Within(0.01f);
        await Assert.That(moved[2].Baseline).IsEqualTo(plain[2].Baseline).Within(0.01f);
        await Assert.That(moved[1].Runs.Single(_ => _.Text == "MOVED").BaselineShift).IsEqualTo(shift / 2f).Within(0.01f);
    }
}
