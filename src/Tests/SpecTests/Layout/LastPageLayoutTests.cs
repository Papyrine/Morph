/// <summary>
/// <see cref="Fragmenter.Layout"/>'s lastPage, for a caller that reads only the first pages of a
/// document (<see cref="HtmlExportOptions.Pages"/>): the flow stops once that page is finished, and
/// the pages up to it are those the whole flow lays out.
/// </summary>
public class LastPageLayoutTests
{
    static LaidOutDocument Layout(ParsedDocument document, int? lastPage = null) =>
        new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(
                document.Elements,
                document.PageSettings,
                document.Header,
                document.Footer,
                document.FirstPageHeader,
                document.FirstPageFooter,
                document.EvenPageHeader,
                document.EvenPageFooter,
                DocumentNotes.From(document),
                document.Bookmarks,
                lastPage: lastPage);

    static ParsedDocument Paragraphs(int count, params Run[] last) =>
        Doc(
        [
            ..Enumerable.Range(0, count).Select(_ => Para(TextRun($"Paragraph {_:000}"))),
            Para(last)
        ]);

    // Each line of a page, by the paragraph and line it is: the same element in both layouts.
    static List<(ParagraphElement, int)> Lines(LaidOutPage page) =>
        page.Items
            .OfType<PlacedLine>()
            .Select(_ => (_.Paragraph, _.LineIndex))
            .ToList();

    [Test]
    public async Task ThePagesUpToTheLastAreThoseOfTheWholeFlow()
    {
        var document = Paragraphs(300, TextRun("The end"));
        var whole = Layout(document);
        await Assert.That(whole.Pages.Count).IsGreaterThan(4);

        var start = Layout(document, lastPage: 2);

        // The two pages, and the one in progress when the second was finished.
        await Assert.That(start.Pages.Count).IsEqualTo(3);
        for (var page = 0; page < 2; page++)
        {
            await Assert.That(Lines(start.Pages[page])).IsEquivalentTo(Lines(whole.Pages[page]));
        }

        // The first paragraph not laid out is the one after the last on the third page.
        var last = start.Pages[2].Items.OfType<PlacedLine>().Last().Paragraph;
        await Assert.That(start.StoppedAt).IsEqualTo(document.Elements.ToList().IndexOf(last) + 1);
        await Assert.That(whole.StoppedAt).IsNull();
    }

    [Test]
    public async Task ALastPagePastTheEndLaysOutEveryPage()
    {
        var document = Paragraphs(300, TextRun("The end"));

        var whole = Layout(document);
        var all = Layout(document, lastPage: 1000);

        await Assert.That(all.Pages.Count).IsEqualTo(whole.Pages.Count);
        await Assert.That(all.StoppedAt).IsNull();
    }

    // A PAGE field in the body reads the page it lands on, and NUMPAGES the count, which only the whole
    // flow knows.
    [Test]
    public async Task ABodyPageFieldLaysEveryPageOut()
    {
        var document = Paragraphs(
            300,
            TextRun("Page "),
            new()
            {
                Text = "1",
                Properties = new(),
                PageField = PageFieldKind.NumberOfPages
            });

        var whole = Layout(document);
        var start = Layout(document, lastPage: 2);

        await Assert.That(start.Pages.Count).IsEqualTo(whole.Pages.Count);
        await Assert.That(start.StoppedAt).IsNull();
    }

    // Whatever a document holds, its first pages are those of the whole flow: a flow that went back
    // to change a page it had finished would show here.
    [Test]
    public async Task EveryWordDocumentsFirstPagesAreThoseOfTheWholeFlow()
    {
        var differences = new List<string>();
        foreach (var directory in ScenarioInputs.Directories(ScenarioFormat.Word))
        {
            var document = new DocumentParser().Parse(ScenarioInputs.InputFile(directory));
            var whole = Layout(document);
            var start = Layout(document, lastPage: 2);
            for (var page = 0; page < Math.Min(2, whole.Pages.Count); page++)
            {
                if (!Items(start.Pages[page]).SequenceEqual(Items(whole.Pages[page])))
                {
                    differences.Add($"{ScenarioInputs.ScenarioName(directory)} page {page + 1}");
                }
            }
        }

        await Assert.That(differences).IsEmpty();
    }

    static IEnumerable<(string, float, float, float, float)> Items(LaidOutPage page) =>
        page.Items.Select(_ => (_.GetType().Name, _.X, _.Y, _.Width, _.Height));
}
