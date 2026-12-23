using DocumentFormat.OpenXml.Wordprocessing;
using static ReviewDocuments;

// The document read once for an edit of many paragraphs: the same paragraphs, runs and units an edit of
// one finds by walking up to it, and the same the viewer was told of (DocumentOutline).
public class StoryIndexTests
{
    const string begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";
    const string separate = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
    const string end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    static string Code(string code) =>
        $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";

    // A field from one paragraph into the third, with another inside it that the second begins in the
    // code of; and a text box anchored in it, whose text is no part of it.
    static readonly string body =
        P(R("before "), begin, Code(" TOC \\o "), separate, R("one"), begin, Code(" IF ")) +
        P(Code("still code"), separate, R("shown"), end, R("two"), "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><w:txbxContent>" + P(R("boxed")) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>") +
        P(R("three"), end, R(" after")) +
        P(R("plain"), "<w:del w:id=\"1\" w:author=\"A\"><w:r><w:delText>gone</w:delText></w:r></w:del>");

    [Test]
    public async Task AParagraph_BegunInAField_ReadsAsItDoesWalkedTo()
    {
        await Task.CompletedTask;
        var (indexed, walked) = Read(
            Build(body, header: P(R("header"))),
            document =>
            {
                var stories = SourceRuns.Stories(document);
                var index = new StoryIndex(stories);
                var paragraphs = stories.SelectMany(_ => _.Descendants<Paragraph>()).ToList();
                return (
                    paragraphs.Select((paragraph, ordinal) => $"{ReferenceEquals(index.ParagraphAt(ordinal), paragraph)} {Describe(index.Units(paragraph))}").ToList(),
                    paragraphs.Select(paragraph => $"True {Describe(ParagraphContent.Read(paragraph.Ancestors<DocumentFormat.OpenXml.OpenXmlPartRootElement>().First(), paragraph)!)}").ToList());
            });

        await Assert.That(indexed).IsEquivalentTo(walked);
        await Assert.That(string.Join('\n', indexed)).IsEqualTo(
            """
            True Text 'before ' | Field 'one'
            True Field 'showntwo'
            True Text 'boxed'
            True Field 'three' | Text ' after'
            True Text 'plain' | Deleted 'gone'
            True Text 'header'
            """.ReplaceLineEndings("\n"));
    }

    static string Describe(List<ParagraphContent.Unit> units) =>
        string.Join(" | ", units.Select(_ => $"{_.Kind} '{_.Text}'"));

    [Test]
    [MethodDataSource(typeof(EditCorpusTests), nameof(EditCorpusTests.Documents))]
    public async Task EveryDocument_IsReadAsTheViewerWasTold(string scenario)
    {
        var docx = await File.ReadAllBytesAsync(Path.Combine(ScenarioInputs.Root(ScenarioFormat.Word), scenario, "input.docx"));
        using (var stream = new MemoryStream(docx))
        {
            if (StrictToTransitional.IsStrict(stream))
            {
                return;
            }
        }

        var different = Read(
            docx,
            document =>
            {
                var index = new StoryIndex(SourceRuns.Stories(document));
                return DocumentOutline.Read(document, true).Paragraphs
                    .Where(paragraph => !index.Units(index.ParagraphAt(paragraph.Ordinal)!)
                        .Select(_ => (_.Kind, index.TryOrdinal(_.Run, out var run) ? run : -1, _.Start, _.Text))
                        .SequenceEqual(paragraph.Units.Select(_ => (_.Kind, _.Run, _.Start, _.Text))))
                    .Select(_ => _.Ordinal)
                    .ToList();
            });

        await Assert.That(different).IsEmpty();
    }
}
