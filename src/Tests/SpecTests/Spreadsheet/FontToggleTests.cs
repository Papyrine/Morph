using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A cell font's <c>b</c>, <c>i</c>, <c>strike</c> (CT_BooleanProperty) and <c>u</c> (CT_UnderlineProperty)
/// are read by their <c>val</c>, not by their presence: <c>&lt;b val="0"/&gt;</c> is NOT bold, and
/// <c>&lt;u val="none"/&gt;</c> is not underlined (ECMA-376 §18.8.2, §18.4.13). Absent <c>val</c> is on.
/// </summary>
public class FontToggleTests
{
    [Test]
    public async Task ExplicitOff_IsOff()
    {
        var properties = CellProperties(
            new S.Font(
                new S.Bold {Val = false},
                new S.Italic {Val = false},
                new S.Strike {Val = false},
                new S.Underline {Val = S.UnderlineValues.None}));

        await Assert.That(properties.Bold).IsFalse();
        await Assert.That(properties.Italic).IsFalse();
        await Assert.That(properties.Strikethrough).IsFalse();
        await Assert.That(properties.Underline).IsFalse();
    }

    [Test]
    public async Task NoVal_IsOn()
    {
        var properties = CellProperties(
            new S.Font(
                new S.Bold(),
                new S.Italic(),
                new S.Strike(),
                new S.Underline()));

        await Assert.That(properties.Bold).IsTrue();
        await Assert.That(properties.Italic).IsTrue();
        await Assert.That(properties.Strikethrough).IsTrue();
        await Assert.That(properties.Underline).IsTrue();
    }

    [Test]
    public async Task ExplicitOn_IsOn()
    {
        var properties = CellProperties(
            new S.Font(
                new S.Bold {Val = true},
                new S.Italic {Val = true},
                new S.Strike {Val = true},
                new S.Underline {Val = S.UnderlineValues.Double}));

        await Assert.That(properties.Bold).IsTrue();
        await Assert.That(properties.Italic).IsTrue();
        await Assert.That(properties.Strikethrough).IsTrue();
        await Assert.That(properties.Underline).IsTrue();
    }

    static RunProperties CellProperties(S.Font font)
    {
        using var stream = Workbook(font);
        var document = ExcelConverter.Parse(stream, new ImageExportOptions());
        var table = document.Elements.OfType<TableElement>().Single();
        return table.Rows[0].Cells[0].Content
            .Paragraphs()
            .Runs()
            .First()
            .Properties;
    }

    static MemoryStream Workbook(S.Font font)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            stylesPart.Stylesheet = new(
                new S.Fonts(
                    new S.Font(new S.FontSize {Val = 11}, new S.FontName {Val = "Calibri"}),
                    font),
                new S.Fills(new S.Fill(new S.PatternFill {PatternType = S.PatternValues.None})),
                new S.Borders(new S.Border()),
                new S.CellFormats(
                    new S.CellFormat(),
                    new S.CellFormat {FontId = 1, ApplyFont = true}));
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet =
            [
                with(new S.SheetData(
                    new S.Row(
                        new S.Cell
                        {
                            CellReference = "A1",
                            StyleIndex = 1,
                            DataType = S.CellValues.InlineString,
                            InlineString = [with(new S.Text("text"))]
                        })))
            ];
            workbookPart.Workbook =
            [
                with(new S.Sheets(
                    new S.Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = "Sheet1"
                    }))
            ];
        }

        stream.Position = 0;
        return stream;
    }
}
