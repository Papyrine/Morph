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

    [Test]
    public async Task A_bare_paragraph_in_a_cell_leaves_out_the_mark_one_outside_has()
    {
        // A paragraph with no w:pPr is resolved once for each style, mark and table it can have; a cell's
        // leaves its mark out, so it is not the record of the bare paragraph before it.
        var document = Parse(
            "",
            """
            <w:p><w:r><w:t>body</w:t></w:r></w:p>
            <w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
            """);

        await Assert.That(document.Elements.FirstParagraph().Properties.ParagraphMarkRunProperties).IsNotNull();
        await Assert.That(Cells(document)[0].Properties.ParagraphMarkRunProperties).IsNull();
    }

    [Test]
    public async Task A_bare_paragraph_in_a_styled_table_takes_its_spacing_after_one_in_a_plain_table()
    {
        var document = Parse(
            """
            <w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="200"/></w:pPr></w:pPrDefault></w:docDefaults>
            <w:style w:type="table" w:styleId="Tight"><w:pPr><w:spacing w:after="0"/></w:pPr></w:style>
            """,
            """
            <w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
            <w:tbl><w:tblPr><w:tblStyle w:val="Tight"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
            """);
        var cells = Cells(document);

        await Assert.That(cells[0].Properties.SpacingAfterPoints).IsEqualTo(10);
        await Assert.That(cells[1].Properties.SpacingAfterPoints).IsEqualTo(0);
    }

    [Test]
    public async Task A_bare_paragraph_takes_its_rows_table_style_run_size()
    {
        // The two rows' paragraphs differ only in the run properties their table style gives the row.
        var document = Parse(
            """
            <w:style w:type="table" w:styleId="Header">
              <w:tblStylePr w:type="firstRow"><w:rPr><w:sz w:val="40"/></w:rPr></w:tblStylePr>
            </w:style>
            """,
            """
            <w:tbl>
              <w:tblPr><w:tblStyle w:val="Header"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p/></w:tc></w:tr>
              <w:tr><w:tc><w:p/></w:tc></w:tr>
            </w:tbl>
            """);
        var cells = Cells(document);

        await Assert.That(cells[0].Properties.ParagraphMarkFontSizePoints).IsEqualTo(20);
        await Assert.That(cells[1].Properties.ParagraphMarkFontSizePoints).IsNotEqualTo(20);
    }

    [Test]
    public async Task Runs_of_a_style_with_an_automatic_colour_take_their_own_styles_size()
    {
        // A run with no w:rPr whose style chain says w:color w:val="auto" takes its style's record
        // recoloured, made once for each style.
        var document = Parse(
            """
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:color w:val="auto"/><w:sz w:val="22"/></w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Big"><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style>
            """,
            """
            <w:p><w:r><w:t>normal</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Big"/></w:pPr><w:r><w:t>big</w:t></w:r></w:p>
            <w:p><w:r><w:t>normal</w:t></w:r></w:p>
            """);
        var runs = document.Elements.Paragraphs().Select(_ => _.Runs[0].Properties).ToList();

        await Assert.That(runs[0].FontSizePoints).IsEqualTo(11);
        await Assert.That(runs[1].FontSizePoints).IsEqualTo(20);
        await Assert.That(runs[0].ColorHex).IsNull();
        await Assert.That(runs[2]).IsSameReferenceAs(runs[0]);
    }

    [Test]
    public async Task A_parser_given_a_second_document_resolves_its_plain_formatting_afresh()
    {
        // The formatting a run with no w:rPr or a paragraph with no w:pPr takes is made once per parse,
        // from that document's defaults.
        var parser = new DocumentParser();
        Parse(parser, """<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>""");
        var second = Parse(parser, """<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="40"/></w:rPr></w:rPrDefault></w:docDefaults>""");
        var paragraph = second.Elements.FirstParagraph();

        await Assert.That(paragraph.Runs[0].Properties.FontSizePoints).IsEqualTo(20);
        await Assert.That(paragraph.Properties.ParagraphMarkFontSizePoints).IsEqualTo(20);

        static ParsedDocument Parse(DocumentParser parser, string styles) =>
            SharedRecordsTests.Parse(styles, "<w:p><w:r><w:t>plain</w:t></w:r></w:p>", parser);
    }

    [Test]
    public async Task What_is_given_no_properties_has_a_record_of_its_own()
    {
        // The layout tells runs' formatting apart by record, so two runs given none are not one segment.
        var run = new Run
        {
            Text = "one"
        };
        var other = new Run
        {
            Text = "two"
        };
        var paragraph = new ParagraphElement
        {
            Runs = []
        };
        var cell = new TableCell
        {
            Content = []
        };

        await Assert.That(run.Properties).IsSameReferenceAs(run.Properties);
        await Assert.That(other.Properties).IsNotSameReferenceAs(run.Properties);
        await Assert.That(run.WithText("copy").Properties).IsSameReferenceAs(run.Properties);
        await Assert.That(paragraph.Properties).IsSameReferenceAs(paragraph.Properties);
        await Assert.That(cell.Properties).IsSameReferenceAs(cell.Properties);
    }

    static List<ParagraphElement> Cells(ParsedDocument document) =>
        document.Elements
            .OfType<TableElement>()
            .SelectMany(_ => _.Rows)
            .SelectMany(_ => _.Cells)
            .SelectMany(_ => _.Content.OfType<ParagraphElement>())
            .ToList();

    static ParsedDocument Parse(string styles, string body, DocumentParser? parser = null)
    {
        const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            main.Document = new(new W.Body($"<w:body {wNs}>{body}</w:body>"));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new($"<w:styles {wNs}>{styles}</w:styles>");
        }

        stream.Position = 0;
        return (parser ?? new DocumentParser()).Parse(stream);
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
