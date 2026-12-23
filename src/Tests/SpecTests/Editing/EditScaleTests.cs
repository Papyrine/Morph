using static EditDocuments;
using static ReviewDocuments;

// An edit of many paragraphs reads the document once, however many it changes. Each paragraph used to read
// it again: replacing one word in each of 4,000 paragraphs allocated 10 GB and took 19 seconds, and in a
// browser, which has one thread, that is the tab gone.
//
// What an edit allocates is compared rather than how long it takes, since that is the same on any machine
// however busy: four times the paragraphs, four times as much, where reading again for each makes it
// sixteen.
public class EditScaleTests
{
    const int few = 250;
    const int many = 1000;

    static byte[] Document(int paragraphs) =>
        Build(string.Concat(Enumerable.Range(0, paragraphs).Select(_ => P(R($"Paragraph {_} says Name in the "), R("middle", bold: true)))));

    public static IEnumerable<Func<(string Edit, bool Track)>> Edits() =>
        new[] {"replace", "replace in one paragraph", "delete", "type over", "clear cells", "paste links", "move"}
            .SelectMany(_ => new[] {(_, false), (_, true)})
            .Select(_ => (Func<(string, bool)>) (() => _));

    [Test]
    [MethodDataSource(nameof(Edits))]
    public async Task AnEdit_OfManyParagraphs_ReadsTheDocumentOnce(string edit, bool track)
    {
        var options = track ? Tracked : Plain;

        // What is made once for the process is made here.
        Prepare(edit, 10, options)();

        var less = Allocated(Prepare(edit, few, options));
        var more = Allocated(Prepare(edit, many, options));

        await Assert.That((double) more / less).IsLessThan(6)
            .Because($"{few} paragraphs allocated {less:N0} bytes and {many} allocated {more:N0}");
    }

    static Action Prepare(string edit, int paragraphs, EditOptions options)
    {
        var docx = Document(paragraphs);
        var start = new SourcePosition(0, 3);
        var end = new SourcePosition(paragraphs * 2 - 1, 3);
        switch (edit)
        {
            case "replace":
                var names = DocumentOutline.Read(docx).Paragraphs
                    .Select(_ => (_.Ordinal, From: _.Units[0].Text.IndexOf("Name", StringComparison.Ordinal)))
                    .Select(_ => new TextRange(_.Ordinal, _.From, _.From + 4))
                    .ToList();
                return () => DocumentEditor.Replace(docx, names, "Anthony", options);

            case "replace in one paragraph":
                var line = Build(P(R(string.Concat(Enumerable.Repeat("Name and then ", paragraphs)))));
                var ranges = Enumerable.Range(0, paragraphs).Select(_ => new TextRange(0, _ * 14, _ * 14 + 4)).ToList();
                return () => DocumentEditor.Replace(line, ranges, "Anthony", options);

            case "delete":
                return () => DocumentEditor.Delete(docx, start, end, options);

            case "type over":
                return () => DocumentEditor.TypeOver(docx, start, end, "x", options);

            case "clear cells":
                var rows = string.Concat(Enumerable.Range(0, paragraphs).Select(_ => $"<w:tr><w:tc><w:p>{R("a cell " + _)}</w:p></w:tc></w:tr>"));
                var table = Build($"<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>{rows}</w:tbl><w:p/>");
                return () => DocumentEditor.Delete(table, new(0, 0), new(paragraphs - 1, 3), options);

            case "paste links":
                var pasted = Enumerable.Range(0, paragraphs)
                    .Select(_ => new PastedParagraph([new("see "), new("this", default, $"https://example.com/{_}")]))
                    .ToList();
                var empty = Build("<w:p/>");
                return () => DocumentEditor.Paste(empty, 0, 0, pasted, options);

            case "move":
                return () => DocumentEditor.Drop(docx, 0, 0, paragraphs / 2, 0, paragraphs - 1, 3, false, options);

            default:
                throw new ArgumentOutOfRangeException(nameof(edit), edit, null);
        }
    }

    static long Allocated(Action edit)
    {
        var before = GC.GetAllocatedBytesForCurrentThread();
        edit();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
}
