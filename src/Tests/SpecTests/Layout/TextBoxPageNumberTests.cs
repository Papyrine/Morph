using static TextBoxProbe;

/// <summary>
/// A page number in a text box reads the page the box is on, as Word prints it (probed 2026-12-24 with the
/// box in each of these places), rather than the number the file was saved with.
/// </summary>
public class TextBoxPageNumberTests
{
    static readonly string more = Text("more");

    const string arched = """<wps:bodyPr><a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp></wps:bodyPr>""";

    public static IEnumerable<(string Name, string Paragraph)> Places()
    {
        yield return ("one paragraph", Paragraph(Run("TWO") + Box(PageOf)));
        yield return ("two paragraphs", Paragraph(Run("TWO") + Box(PageOf + more)));
        yield return ("a table in the box", Paragraph(Run("TWO") + Box(Table(PageOf, 3000) + Paragraph(""), height: 90)));
        yield return ("a table's cell", Table(Paragraph(Run("TWO") + Box(PageOf, 120, 40))));
        yield return ("a cell, two paragraphs", Table(Paragraph(Run("TWO") + Box(PageOf + more, 120, 40))));
        yield return ("the line", Paragraph(Run("TWO") + Inline(PageOf)));
        yield return ("a line of its own", Paragraph(Inline(PageOf)));
        yield return ("warped text", Paragraph(Run("TWO") + Box(PageOf, body: arched)));
        yield return ("a frame", Paragraph(Run("page ") + Field("PAGE", "77") + Run(" of ") + Field("NUMPAGES", "88"), """<w:framePr w:w="3000" w:hSpace="180" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="6000" w:y="4000"/>""") + Text("TWO"));
        yield return ("no box", PageOf);
        yield return ("a box whose anchor has a number too", Paragraph(Run("TWO ") + Field("PAGE", "77") + Box(PageOf)));
    }

    [Test]
    [MethodDataSource(nameof(Places))]
    public async Task In_the_body_it_is_the_number_of_its_page(string name, string content)
    {
        var pages = Layout(Text("ONE") + NewPage + content + NewPage + Text("THREE"));

        await Assert.That(pages.Count).IsEqualTo(3);
        await Assert.That(Numbers(pages[0])).IsEmpty();
        await Assert.That(Numbers(pages[1])).IsEquivalentTo(["page 2 of 3"]).Because(name);
        await Assert.That(Numbers(pages[2])).IsEmpty();
    }

    // A header drops a box standing in a line of its text, whatever it holds.
    public static IEnumerable<(string Name, string Paragraph)> HeaderPlaces() =>
        Places().Where(_ => _.Name != "the line");

    [Test]
    [MethodDataSource(nameof(HeaderPlaces))]
    public async Task In_a_header_it_is_the_number_of_each_page(string name, string content)
    {
        var pages = Layout(Text("ONE") + NewPage + Text("TWO") + NewPage + Text("THREE"), content);

        await Assert.That(pages.Select(_ => string.Concat(Numbers(_))))
            .IsEquivalentTo(["page 1 of 3", "page 2 of 3", "page 3 of 3"])
            .Because(name);
    }

    [Test]
    public async Task A_total_only_a_box_reads_is_worked_out()
    {
        // The total waits for the whole flow, which is laid out twice when anything reads it.
        var box = Paragraph(Run("ONE") + Box(Paragraph(Run("of ") + Field("NUMPAGES", "88"))));
        var pages = Layout(box + NewPage + Text("TWO"));

        await Assert.That(Lines(pages[0]).Select(_ => _.Text)).Contains("of 2");
    }

    [Test]
    public async Task A_box_stays_by_an_anchor_that_has_a_number()
    {
        // The paragraph the box hangs from is set again with its number read, and the box has to find it.
        var plain = Layout(Text("ONE") + NewPage + Paragraph(Run("TWO 2") + Box(more)) + Text("after"));
        var numbered = Layout(Text("ONE") + NewPage + Paragraph(Run("TWO ") + Field("PAGE", "77") + Box(more)) + Text("after"));

        await Assert.That(numbered.Count).IsEqualTo(2);
        await Assert.That(Lines(numbered[1])).IsEquivalentTo(Lines(plain[1]));
    }

    [Test]
    public async Task A_box_stays_by_an_anchor_in_a_header_that_has_a_number()
    {
        var body = Text("ONE");
        var plain = Layout(body, Text("first") + Paragraph(Run("HEAD 1") + Box(more)));
        var numbered = Layout(body, Text("first") + Paragraph(Run("HEAD ") + Field("PAGE", "77") + Box(more)));

        await Assert.That(Lines(numbered[0])).IsEquivalentTo(Lines(plain[0]));
    }

    static List<string> Numbers(LaidOutPage page) =>
        [.. Lines(page).Select(_ => _.Text).Where(_ => _.StartsWith("page"))];
}
