using static EmbeddedFile;

/// <summary>
/// A continuous section goes on down the page it follows on only where its own page is the same size, to the twip
/// and the way it is turned; otherwise it starts a page. The lines are what Word 16 printed of the same documents,
/// read off its XPS (2026-12-24).
/// </summary>
public class ContinuousSectionTests
{
    static readonly string styles = Defaults(Font("Calibri") + Size(16), After(5)) + Normal(Color("C00000"));

    [Test]
    [Arguments(12240, 15840, "", 1)]
    [Arguments(12241, 15840, "", 2)]
    [Arguments(12240, 15850, "", 2)]
    [Arguments(11906, 16838, "", 2)]
    [Arguments(15840, 12240, " w:orient=\"landscape\"", 2)]
    [Arguments(12240, 15840, " w:orient=\"landscape\"", 2)]
    public async Task APageOfAnotherSize_StartsAPage(int width, int height, string orientation, int page) =>
        await Prints(
            Document(P("first") + P("s0", SectionOf(12240, 15840)) + P("last"), styles, section: SectionOf(width, height, orientation)),
            $"""
             1 72.1 87.7 Calibri 16 C00000 first
             1 72.1 112.3 Calibri 16 C00000 s0
             {page} 72.1 {(page == 1 ? 136.9 : 87.7)} Calibri 16 C00000 last
             """);

    // The first section of an embedded file stands on Word's own page, A4 here, whatever it says of it, and what
    // follows the last goes on in the document's section, which starts as that says it does.
    [Test]
    [Arguments(letterWidth, letterWidth, letterWidth, letterWidth, "1 c1; 2 c2; 2 c3; 2 after")]
    [Arguments(a4Width, a4Width, a4Width, letterWidth, "1 c1; 1 c2; 2 c3; 2 after")]
    [Arguments(letterWidth, a4Width, a4Width, letterWidth, "1 c1; 1 c2; 2 c3; 2 after")]
    [Arguments(a4Width, a4Width, letterWidth, letterWidth, "1 c1; 1 c2; 2 c3; 2 after")]
    [Arguments(letterWidth, letterWidth, letterWidth, a4Width, "1 c1; 2 c2; 3 c3; 3 after")]
    public async Task AnEmbeddedFilesSections_GoOnWhereThePageIsTheSame(int first, int second, int third, int document, string expected)
    {
        var file = Document(P("c1", PageOf(first)) + P("c2", PageOf(second)) + P("c3"), styles, section: PageOf(third));
        var laidOut = LayOut(Document(P("before") + Chunk + P("after"), styles, section: PageOf(document), file: file));
        var lines = laidOut.Pages.SelectMany(page => Placed(page.Items).Select(_ => $"{page.Number} {string.Concat(_.Runs.Select(run => run.Text))}"));
        await Assert.That(string.Join("; ", lines)).IsEqualTo("1 before; " + expected);
    }

    const int letterWidth = 12240;
    const int a4Width = 11906;

    static string PageOf(int width) =>
        SectionOf(width, width == letterWidth ? 15840 : 16838);

    static string SectionOf(int width, int height, string orientation = "") =>
        $"<w:sectPr><w:type w:val=\"continuous\"/><w:pgSz w:w=\"{width}\" w:h=\"{height}\"{orientation}/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>";
}
