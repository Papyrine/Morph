using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A Word parse keeps one record of each run, paragraph and cell properties value and hands it to every
/// run, paragraph and cell that has that value (SharedRecords), rather than a record apiece: a document's
/// formatting is a handful of values over its runs, however many there are.
/// </summary>
public class SharedRecordsTests
{
    [Test]
    public async Task A_record_equal_to_one_kept_is_given_the_kept_one()
    {
        var shared = new SharedRecords();
        var first = new RunProperties
        {
            Bold = true
        };

        await Assert.That(shared.Share(first)).IsSameReferenceAs(first);
        await Assert.That(
                shared.Share(
                    new RunProperties
                    {
                        Bold = true
                    }))
            .IsSameReferenceAs(first);
        await Assert.That(shared.Count).IsEqualTo(1);
    }

    [Test]
    public async Task Records_of_other_values_are_kept_apart()
    {
        var shared = new SharedRecords();
        var bold = shared.Share(
            new RunProperties
            {
                Bold = true
            });
        var italic = new RunProperties
        {
            Italic = true
        };

        await Assert.That(shared.Share(italic)).IsSameReferenceAs(italic);
        await Assert.That(shared.Share(new ParagraphProperties())).IsNotSameReferenceAs(shared.Share(new RunProperties()));
        await Assert.That(shared.Count).IsEqualTo(4);
        await Assert.That(bold.Bold).IsTrue();
    }

    [Test]
    public async Task Runs_formatted_alike_share_one_properties_record()
    {
        var document = Parse(
            new W.Paragraph(
                Run("one ", new W.Bold()),
                Run("two ", new W.Italic()),
                Run("three", new W.Bold())),
            new W.Paragraph(
                Run("four", new W.Bold())));
        var paragraphs = document.Elements.Paragraphs().ToList();
        var one = paragraphs[0].Runs[0].Properties;

        await Assert.That(paragraphs[0].Runs[2].Properties).IsSameReferenceAs(one);
        await Assert.That(paragraphs[1].Runs[0].Properties).IsSameReferenceAs(one);
        await Assert.That(paragraphs[0].Runs[1].Properties).IsNotSameReferenceAs(one);
        await Assert.That(paragraphs[0].Runs[1].Properties.Italic).IsTrue();
        await Assert.That(one.Bold).IsTrue();
    }

    [Test]
    public async Task Runs_formatted_alike_are_drawn_as_one_segment()
    {
        // The measurer runs a segment on for as long as its pieces hold one record, so runs formatted
        // alike draw as one piece of text, and a run formatted otherwise starts another.
        var document = Parse(
            new W.Paragraph(
                Run("one ", new W.Bold()),
                Run("two ", new W.Bold()),
                Run("three", new W.Italic())));
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings);
        var drawn = laidOut.Pages[0].Items.OfType<PlacedLine>().Single().Runs.Select(_ => _.Text);

        await Assert.That(drawn).IsEquivalentTo(["one two ", "three"]);
    }

    [Test]
    public async Task Paragraphs_formatted_alike_share_one_properties_record()
    {
        var document = Parse(
            Paragraph("one", W.JustificationValues.Center),
            Paragraph("two", W.JustificationValues.Right),
            Paragraph("three", W.JustificationValues.Center));
        var paragraphs = document.Elements.Paragraphs().ToList();

        await Assert.That(paragraphs[2].Properties).IsSameReferenceAs(paragraphs[0].Properties);
        await Assert.That(paragraphs[1].Properties).IsNotSameReferenceAs(paragraphs[0].Properties);
        await Assert.That(paragraphs[0].Properties.Alignment).IsEqualTo(TextAlignment.Center);
        await Assert.That(paragraphs[1].Properties.Alignment).IsEqualTo(TextAlignment.Right);
    }

    [Test]
    public async Task A_right_to_left_paragraph_shares_its_mirrored_record()
    {
        // The parse mirrors a right-to-left paragraph's alignment and indents into a new record; it is
        // that one that is shared, so the second such paragraph has the first's.
        var document = Parse(
            RightToLeft("one"),
            RightToLeft("two"),
            Paragraph("three", W.JustificationValues.Right));
        var paragraphs = document.Elements.Paragraphs().ToList();

        await Assert.That(paragraphs[1].Properties).IsSameReferenceAs(paragraphs[0].Properties);
        await Assert.That(paragraphs[0].Properties.Alignment).IsEqualTo(TextAlignment.Right);
        await Assert.That(paragraphs[0].Properties.IsRightToLeft).IsTrue();
        await Assert.That(paragraphs[2].Properties).IsNotSameReferenceAs(paragraphs[0].Properties);
    }

    [Test]
    public async Task Display_math_paragraphs_share_their_centred_record()
    {
        // Display math centres its paragraph in a record of its own, after the paragraph's properties
        // are shared; that record is shared too.
        var document = Parse(
            DisplayMath("x"),
            DisplayMath("y"));
        var paragraphs = document.Elements.Paragraphs().ToList();

        await Assert.That(paragraphs[0].Properties.Alignment).IsEqualTo(TextAlignment.Center);
        await Assert.That(paragraphs[1].Properties).IsSameReferenceAs(paragraphs[0].Properties);
    }

    [Test]
    public async Task Cells_formatted_alike_share_one_properties_record()
    {
        var document = Parse(
            new W.Table(
                new W.TableRow(Cell("a", null), Cell("b", "FF0000")),
                new W.TableRow(Cell("c", null), Cell("d", "FF0000"))));
        var rows = document.Elements.OfType<TableElement>().Single().Rows;

        await Assert.That(rows[1].Cells[0].Properties).IsSameReferenceAs(rows[0].Cells[0].Properties);
        await Assert.That(rows[1].Cells[1].Properties).IsSameReferenceAs(rows[0].Cells[1].Properties);
        await Assert.That(rows[0].Cells[1].Properties).IsNotSameReferenceAs(rows[0].Cells[0].Properties);
        await Assert.That(rows[0].Cells[1].Properties.BackgroundColorHex).IsEqualTo("FF0000");
    }

    [Test]
    public async Task East_Asian_hinted_runs_share_their_switched_record()
    {
        // The hint switches a run of ☐ to its East Asian face in a record of its own, after the run's
        // properties are shared; that record is shared too.
        var document = Parse(
            new W.Paragraph(
                Run("☐", Hinted()),
                Run("x", new W.Bold()),
                Run("☐", Hinted())));
        var runs = document.Elements.FirstParagraph().Runs;

        await Assert.That(runs[0].Properties.FontFamily).IsEqualTo("MS Gothic");
        await Assert.That(runs[2].Properties).IsSameReferenceAs(runs[0].Properties);
    }

    static W.RunFonts Hinted() =>
        new()
        {
            Hint = W.FontTypeHintValues.EastAsia,
            EastAsia = "MS Gothic"
        };

    static W.Run Run(string text, OpenXmlElement formatting) =>
        new(
            new W.RunProperties(formatting),
            new W.Text(text)
            {
                Space = SpaceProcessingModeValues.Preserve
            });

    static W.Paragraph Paragraph(string text, W.JustificationValues alignment) =>
        new(
            new W.ParagraphProperties(
                new W.Justification
                {
                    Val = alignment
                }),
            new W.Run(new W.Text(text)));

    static W.Paragraph DisplayMath(string text) =>
        new(
            new DocumentFormat.OpenXml.Math.Paragraph(
                new DocumentFormat.OpenXml.Math.OfficeMath(
                    new DocumentFormat.OpenXml.Math.Run(
                        new DocumentFormat.OpenXml.Math.Text(text)))));

    static W.Paragraph RightToLeft(string text) =>
        new(
            new W.ParagraphProperties(new W.BiDi()),
            new W.Run(new W.Text(text)));

    static W.TableCell Cell(string text, string? fill)
    {
        var properties = new W.TableCellProperties(
            new W.TableCellWidth
            {
                Width = "2000",
                Type = W.TableWidthUnitValues.Dxa
            });
        if (fill != null)
        {
            properties.Append(
                new W.Shading
                {
                    Val = W.ShadingPatternValues.Clear,
                    Fill = fill
                });
        }

        return new(properties, new W.Paragraph(new W.Run(new W.Text(text))));
    }

    static ParsedDocument Parse(params OpenXmlElement[] content)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            main.Document = new(new W.Body(content));
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }
}
