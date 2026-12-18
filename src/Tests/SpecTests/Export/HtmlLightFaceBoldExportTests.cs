/// <summary>
/// A bold run in a face that names a weight lighter than Medium ("Calibri Light") is written one
/// weight step up, in the family it is a weight of: Calibri at 400. Written as 'Calibri Light' at
/// 400, a browser with Calibri Light installed as a family of its own, as Office installs it, drew
/// that family's one face as it is, and the bold run came out light: a form's table titles, each
/// opening with a bold Calibri Light letter, showed that letter thinner than the rest.
/// </summary>
public class HtmlLightFaceBoldExportTests
{
    static Run Face(string text, string font, bool bold) =>
        new()
        {
            Text = text,
            Properties = TextRun(text, bold).Properties with
            {
                FontFamily = font
            }
        };

    // A paragraph of Times New Roman prose sets the body's font, so every face under test is one
    // the run has to name for itself.
    static string Html(Run run) =>
        HtmlExporter.Export(
            Doc(
                Para(Face("A paragraph of prose, long enough to set the document's body font.", "Times New Roman", false)),
                Para(run)),
            new()
            {
                EmitDocument = false
            });

    [Test]
    public async Task ABoldLightRun_IsTheFamilysRegular()
    {
        var html = Html(Face("Title", "Calibri Light", bold: true));

        await Assert.That(html).Contains("""<span style="font-family: Calibri, sans-serif;">Title</span>""");
        await Assert.That(html).DoesNotContain("Calibri Light");
    }

    [Test]
    public async Task ABoldThinRun_IsTheFamilysLight()
    {
        var html = Html(Face("Title", "Segoe UI Semilight", bold: true));

        await Assert.That(html).Contains("""<span style="font-weight: 450; font-family: 'Segoe UI', sans-serif;">Title</span>""");
    }

    [Test]
    public async Task ALightRun_KeepsItsFace()
    {
        var html = Html(Face("Title", "Calibri Light", bold: false));

        await Assert.That(html).Contains("""<span style="font-weight: 300; font-family: 'Calibri Light', Calibri, sans-serif;">Title</span>""");
    }

    // A step up from Medium reaches 600, where a browser emboldens the face it has, so a bold run in
    // a heavier face keeps naming it.
    [Test]
    public async Task ABoldSemiboldRun_KeepsItsFace()
    {
        var html = Html(Face("Title", "Segoe UI Semibold", bold: true));

        await Assert.That(html).Contains("'Segoe UI Semibold', 'Segoe UI'");
    }
}
