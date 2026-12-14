/// <summary>
/// A table's Alt Text (<c>w:tblCaption</c>, <c>w:tblDescription</c>) names it to a screen reader, its
/// header cells say which columns they head, and a look that sets the last row apart makes that row
/// the table's footer.
/// </summary>
public class HtmlTableAccessibilityTests
{
    const string wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static string Cell(string text) =>
        $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>";

    static string Row(params string[] texts) =>
        $"<w:tr>{string.Concat(texts.Select(Cell))}</w:tr>";

    static string HeaderRow(params string[] texts) =>
        $"<w:tr><w:trPr><w:tblHeader/></w:trPr>{string.Concat(texts.Select(Cell))}</w:tr>";

    static ParsedDocument Parse(string tableProperties, params string[] rows)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write(
                $"""
                 <w:document xmlns:w="{wordNamespace}"><w:body>
                 <w:tbl><w:tblPr>{tableProperties}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{string.Concat(rows)}</w:tbl>
                 <w:p/>
                 <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
                 </w:body></w:document>
                 """);
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    static string Html(ParsedDocument document) =>
        HtmlExporter.Export(document, new() {EmitDocument = false});

    [Test]
    public async Task AltText_NamesAndDescribesTheTable()
    {
        var html = Html(Parse("""<w:tblCaption w:val="Quarterly sales"/><w:tblDescription w:val="Sales &amp; costs by quarter"/>""", Row("A", "B")));

        await Assert.That(html).Contains("""<table aria-label="Quarterly sales" aria-description="Sales &amp; costs by quarter""");
    }

    [Test]
    public async Task ATableWithoutAltText_HasNoLabel() =>
        await Assert.That(Html(Parse("", Row("A", "B")))).DoesNotContain("aria-label");

    [Test]
    public async Task HeaderCells_HeadTheirColumns()
    {
        var html = Html(Parse("", HeaderRow("Name", "Age"), Row("Ann", "30")));

        await Assert.That(html).Contains("""<th scope="col" """);
        await Assert.That(html).DoesNotContain("""<td scope""");
    }

    [Test]
    public async Task ALastRowLook_MakesTheLastRowAFooter()
    {
        var html = Html(Parse("""<w:tblLook w:firstRow="1" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>""", Row("Apples", "3"), Row("Pears", "4"), Row("Total", "7")));

        await Assert.That(html).Contains("<tfoot>");
        var footer = html[html.IndexOf("<tfoot>", StringComparison.Ordinal)..];
        await Assert.That(footer).Contains("Total");
        await Assert.That(footer).DoesNotContain("Pears");
    }

    [Test]
    public async Task NoLastRowLook_KeepsEveryRowInTheBody() =>
        await Assert.That(Html(Parse("""<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>""", Row("Apples", "3"), Row("Total", "3")))).DoesNotContain("<tfoot>");

    [Test]
    public async Task ACellMergedIntoTheLastRow_KeepsItInTheBody()
    {
        const string merged = "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/><w:vMerge/></w:tcPr><w:p/></w:tc>";
        const string restart = "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/><w:vMerge w:val=\"restart\"/></w:tcPr><w:p><w:r><w:t>Tall</w:t></w:r></w:p></w:tc>";
        var html = Html(
            Parse(
                """<w:tblLook w:lastRow="1"/>""",
                Row("Top", "row"),
                $"<w:tr>{restart}{Cell("Middle")}</w:tr>",
                $"<w:tr>{merged}{Cell("Last")}</w:tr>"));

        await Assert.That(html).DoesNotContain("<tfoot>");
        await Assert.That(html).Contains("rowspan=\"2\"");
    }

    [Test]
    public async Task AOneRowTable_KeepsItsRowInTheBody() =>
        await Assert.That(Html(Parse("""<w:tblLook w:lastRow="1"/>""", Row("Only", "row")))).DoesNotContain("<tfoot>");
}
