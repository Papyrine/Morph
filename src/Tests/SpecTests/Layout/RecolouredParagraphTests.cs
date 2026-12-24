using static WrapDrawing;
using static WrapRows;

/// <summary>
/// Automatic text over a dark fill turns white, for which the parser makes the paragraph anew. What was known of
/// the first one is still known of it: which floats are anchored to it, and what a tracked change did to it.
/// </summary>
public class RecolouredParagraphTests
{
    const string dark = """<w:shd w:val="clear" w:color="auto" w:fill="000000"/>""";

    static readonly Place over = new()
    {
        X = 150,
        Y = 10,
        Wrap = "none"
    };

    [Test]
    // They stood at the end of the document, 160pt further down here
    public async Task Its_floats_stand_with_it()
    {
        foreach (var properties in (string[]) ["", dark])
        {
            var page = Page(Shape(100, 40, over) + Text(WrapProbe.Words), properties);

            await Assert.That(page.Items.OfType<PlacedShape>().Single(_ => _.Width == 100).Y).IsEqualTo(72 + WrapProbe.Line + 10).Within(0.01f);
        }
    }

    [Test]
    // A cell of the page's dark fill, whose paragraph a tracked change aligned and whose mark another put in
    public async Task What_a_tracked_change_did_to_it_is_kept()
    {
        const string changed = """
            <w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:ins w:id="1" w:author="A" w:date="2026-12-25T00:00:00Z"/></w:rPr>
            <w:pPrChange w:id="2" w:author="A" w:date="2026-12-25T00:00:00Z"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>cell</w:t></w:r></w:p>
            """;
        var body = $"""<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>{dark}</w:tcPr>{changed}</w:tc></w:tr></w:tbl>{WrapProbe.Paragraph("after")}""";
        using var stream = new MemoryStream(WrapProbe.Build(body));
        var paragraph = new DocumentParser().Parse(stream).Elements
            .OfType<TableElement>().Single()
            .Rows[0].Cells[0].Content
            .OfType<ParagraphElement>().Single();

        await Assert.That(paragraph.Runs[0].Properties.ColorHex).IsEqualTo("FFFFFF");
        await Assert.That(paragraph.PropertiesRevised).IsTrue();
        await Assert.That(paragraph.MarkRevised).IsTrue();
        await Assert.That(paragraph.MarkRevision).IsEqualTo(TrackedRevision.Inserted);
    }
}
