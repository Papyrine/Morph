/// <summary>
/// A block-level content control can hold another one directly: a form that wraps a template's answer
/// in a control of its own, or a cell's value in a second control of the same name. The inner control's
/// paragraphs and tables print like any other, so they are parsed however deep the nesting goes, in the
/// body and in a table cell alike. Only the outer control used to be unwrapped, and everything in an
/// inner one was dropped without a trace: a briefing's whole answer, and the division in its clearance
/// table, so the date below it moved up into the division's line.
/// </summary>
public class NestedContentControlTests
{
    const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    static IReadOnlyList<DocumentElement> Parse(string body)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {wNs}><w:body>{body}</w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles = [with($"<w:styles {wNs}/>")];
        }

        stream.Position = 0;
        return [.. new DocumentParser().Parse(stream).Elements];
    }

    static string Describe(IEnumerable<DocumentElement> elements) =>
        string.Join(
            " | ",
            elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => $"[{paragraph.Runs.Text()}]",
                TableElement table => $"table({Describe(table.Rows[0].Cells[0].Content)})",
                _ => _.GetType().Name
            }));

    static string Control(string content) =>
        $"<w:sdt><w:sdtPr><w:id w:val=\"1\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";

    static string P(string text) =>
        $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    static string Table(string cell) =>
        $"<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>";

    static IReadOnlyList<DocumentElement> CellContent(string cell) =>
        Parse(Table(cell) + "<w:p/>")
            .OfType<TableElement>()
            .Single()
            .Rows[0]
            .Cells[0]
            .Content;

    [Test]
    public async Task InTheBody() =>
        await Assert.That(Describe(Parse(P("Answer:") + Control(Control(P("Sed ut"))))))
            .IsEqualTo("[Answer:] | [Sed ut]");

    // The outer control's own paragraphs keep their places on either side of the one nested among them.
    [Test]
    public async Task InTheBody_BetweenTheOuterControlsParagraphs() =>
        await Assert.That(Describe(Parse(Control(P("a") + Control(P("b")) + P("c")))))
            .IsEqualTo("[a] | [b] | [c]");

    [Test]
    public async Task InTheBody_ATableThreeControlsDeep() =>
        await Assert.That(Describe(Parse(Control(Control(Control(Table(P("cell"))))) + "<w:p/>")))
            .IsEqualTo("table([cell]) | []");

    [Test]
    public async Task InACell() =>
        await Assert.That(
                Describe(
                    CellContent(
                        Control(P("Another person")) +
                        Control(Control(P("N/A"))) +
                        Control(P("6 November 2025")))))
            .IsEqualTo("[Another person] | [N/A] | [6 November 2025]");

    [Test]
    public async Task InACell_ATable() =>
        await Assert.That(Describe(CellContent(Control(Control(Table(P("inner")))) + "<w:p/>")))
            .IsEqualTo("table([inner]) | []");
}
