/// <summary>
/// A run's <c>w:position</c> draws it that far above or below the baseline, and its line takes the
/// reach on after the spacing rule: a raised run's above, a lowered run's below, unscaled by a multiple
/// and not absorbed by an at-least minimum; an exact line keeps its height. Word-probed
/// (_probe_position, _position2 and _position3 with nothing moved, 2026-12-17, XPS-read, 12pt Calibri):
/// raised 6, 12 and 24pt and lowered 6 and 24pt at single, 1.5 and double spacing and at least 18 and
/// 40pt, every line moved by exactly the shift. The engine had drawn no run's w:position before then.
///
/// <para>A picture moves with its run as text does, and a line whose every word is moved keeps none of the
/// room they left (2026-12-24, PDF-read, 11pt Calibri with a 40pt picture): a style's w:position moves
/// them all, menus/06's "EST. 1981" with the picture between its words.</para>
/// </summary>
public class PositionLayoutTests
{
    // One transparent pixel.
    static readonly byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");

    const string font = """<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="24"/>""";

    static string Run(string text, string extra = "") =>
        $"""<w:r><w:rPr>{font}{extra}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";

    static string Position(int shift) => $"""<w:position w:val="{shift}"/>""";

    // Three one-line paragraphs: a plain one, one with a word moved by shift half-points, a plain one.
    static List<PlacedLine> Lines(int shift, string spacing) =>
        Lines($"{Run("Line with ")}{Run("MOVED", Position(shift))}{Run(" word")}", spacing);

    static List<PlacedLine> Lines(string line, string spacing)
    {
        var pPr = $"""<w:pPr><w:spacing w:after="0" {spacing}/></w:pPr>""";
        var body =
            $"<w:p>{pPr}{Run("Plain before")}</w:p>" +
            $"<w:p>{pPr}{line}</w:p>" +
            $"<w:p>{pPr}{Run("Plain after")}</w:p>";
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using (var picture = new MemoryStream(png))
            {
                main.AddImagePart(ImagePartType.Png, "rIdPicture").FeedData(picture);
            }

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
    const string exactly50 = """w:line="1000" w:lineRule="exact" """;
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

    // The baselines of the moved line and of the one after it, under the first line's.
    static (float Line, float Next) Drops(IReadOnlyList<PlacedLine> lines) =>
        (lines[1].Baseline - lines[0].Baseline, lines[2].Baseline - lines[0].Baseline);

    static string Picture(int shift) =>
        $"""
         <w:r><w:rPr>{font}{Position(shift)}</w:rPr><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="508000" cy="508000"/><wp:docPr id="1" name="Picture"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
         """;

    [Test]
    [Arguments(48, single)]
    [Arguments(120, single)]
    [Arguments(48, twice)]
    public async Task ARaisedPicture_StandsAboveTheBaseline_AndPushesItsLineDown(int shift, string spacing)
    {
        var plain = Lines(Picture(0) + Run("HHH"), spacing);
        var moved = Lines(Picture(shift) + Run("HHH"), spacing);
        var raise = shift / 2f;

        await Assert.That(Drops(moved).Line - Drops(plain).Line).IsEqualTo(raise).Within(0.01f);
        await Assert.That(Drops(moved).Next - Drops(plain).Next).IsEqualTo(raise).Within(0.01f);
        var picture = moved[1].Images.Single();
        await Assert.That(moved[1].Baseline - (picture.Y + picture.Height)).IsEqualTo(raise).Within(0.01f);
    }

    [Test]
    [Arguments(single)]
    [Arguments(twice)]
    public async Task ALoweredPicture_HangsUnderTheBaseline_InPlaceOfTheDescent(string spacing)
    {
        var plain = Lines(Picture(0) + Run("HHH"), spacing);
        var moved = Lines(Picture(-48) + Run("HHH"), spacing);

        // 40pt of picture, 24 of them below: Word sets the baseline 16pt down, and the next line where the
        // picture ends. What it no longer keeps is the text's descent, which was under the picture before.
        await Assert.That(Drops(moved).Line - Drops(plain).Line).IsEqualTo(-24).Within(0.01f);
        await Assert.That(Drops(moved).Next - Drops(plain).Next).IsBetween(-4, -2);
        var picture = moved[1].Images.Single();
        await Assert.That(picture.Y + picture.Height - moved[1].Baseline).IsEqualTo(24).Within(0.01f);
    }

    [Test]
    public async Task ARaisedPictureOnAnExactLine_LeavesTheLineAsItIs()
    {
        var plain = Lines(Picture(0) + Run("HHH"), exactly50);
        var moved = Lines(Picture(48) + Run("HHH"), exactly50);

        await Assert.That(Drops(moved)).IsEqualTo(Drops(plain));
        await Assert.That(plain[1].Images.Single().Y - moved[1].Images.Single().Y).IsEqualTo(24).Within(0.01f);
    }

    [Test]
    [Arguments(single)]
    [Arguments(twice)]
    public async Task AWhollyRaisedLine_KeepsNoDescent(string spacing)
    {
        var word = Lines(48, spacing);
        var line = Lines(Run("MOVED", Position(48)), spacing);

        await Assert.That(Drops(line).Line).IsEqualTo(Drops(word).Line).Within(0.01f);
        await Assert.That(Drops(line).Next - Drops(word).Next).IsBetween(-4, -2);
    }

    [Test]
    public async Task AWhollyLoweredLine_KeepsNoAscent()
    {
        var plain = Lines(Run("MOVED"), single);
        var line = Lines(Run("MOVED", Position(-48)), single);

        // Its baseline is on the foot of the line above, and its words hang all of their 24pt under it.
        await Assert.That(line[1].Baseline).IsEqualTo(line[1].Y).Within(0.01f);
        await Assert.That(Drops(line).Next).IsLessThan(Drops(plain).Next + 24).And.IsGreaterThan(Drops(plain).Next + 10);
    }
}
