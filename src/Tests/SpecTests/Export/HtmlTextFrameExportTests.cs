/// <summary>
/// A text frame (<c>w:framePr</c>) that leaves room beside it is floated to the side it stands at, so the
/// page number of a footer stands at the end of the footer's line. It was a paragraph above it.
/// </summary>
public class HtmlTextFrameExportTests
{
    static string Html(ParagraphFrame frame, int paragraphs = 1) =>
        HtmlExporter.Export(
            Doc(
                new PositionedFrameElement
                {
                    Content = [.. Enumerable.Range(0, paragraphs).Select(_ => Para(TextRun("framed")))],
                    Frame = frame
                },
                Para(TextRun("beside"))),
            new()
            {
                EmitDocument = false
            });

    // Letter with inch margins: 468pt between them, 612pt of paper
    static IEnumerable<(ParagraphFrame Frame, string Style)> Places()
    {
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Right }, "float: right; clear: right");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Outside }, "float: right; clear: right");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Left }, "float: left; clear: left");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Inside, WidthPoints = 90 }, "float: left; clear: left; width: 90pt");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.None, XPoints = 180, WidthPoints = 90 }, "float: left; clear: left; width: 90pt");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.None, XPoints = 200, WidthPoints = 90 }, "float: right; clear: right; width: 90pt");
        yield return (new() { HorizontalAnchor = HorizontalAnchor.Page, HorizontalAlignment = FrameHorizontalAlignment.None, XPoints = 200, WidthPoints = 90 }, "float: left; clear: left; width: 90pt");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Right, HorizontalSpacePoints = 9, VerticalSpacePoints = 6 }, "float: right; clear: right; margin: 6pt 9pt");
        // CSS floats nothing in the middle
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Center }, "width: fit-content; margin: 0pt auto");
        yield return (new() { HorizontalAlignment = FrameHorizontalAlignment.Center, WidthPoints = 90 }, "width: 90pt; margin: 0pt auto");
        // Nothing stands beside these
        yield return (new() { Wrap = FrameWrap.NotBeside, WidthPoints = 90 }, "width: 90pt");
    }

    [Test]
    public async Task It_floats_to_the_side_it_stands_at()
    {
        foreach (var (frame, style) in Places())
        {
            await Assert.That(Html(frame)).Contains($"<div style=\"{style}\">");
        }
    }

    [Test]
    public async Task One_as_wide_as_the_column_is_a_block() =>
        await Assert.That(Html(new() { HorizontalAlignment = FrameHorizontalAlignment.Right }, paragraphs: 2)).Contains("<div>");

    [Test]
    public async Task A_footer_holds_its_frame()
    {
        const string number = """w:wrap="none" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1" """;
        var docx = WrapProbe.Build(WrapProbe.Paragraph("body"), footer: WrapProbe.Framed("7", number) + WrapProbe.Paragraph("footer text"));

        var html = HtmlExporter.Export(
            new DocumentParser().Parse(new MemoryStream(docx)),
            new()
            {
                EmitDocument = false
            });

        // The rule that ends the footer is below what floats in it
        await Assert.That(html).Contains("<footer class=\"doc-footer\" style=\"display: flow-root\">");
        await Assert.That(html).Contains("<div style=\"float: right; clear: right\">");
    }
}
