using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A <c>sheet</c> whose <c>r:id</c> names no relationship of the workbook part. Excel repairs such a
/// file by dropping the tab; the parse must not fail on it, and the sheets that do resolve still render.
/// </summary>
public class DanglingSheetTests
{
    [Test]
    public async Task DanglingSheetId_IsSkipped()
    {
        using var stream = Workbook();

        var document = ExcelConverter.Parse(stream, new ImageExportOptions());
        var table = document.Elements.OfType<TableElement>().Single();
        var text = string.Concat(
            table.Rows[0].Cells[0].Content
                .Paragraphs()
                .Runs()
                .Select(_ => _.Text));

        await Assert.That(text).IsEqualTo("kept");
    }

    static MemoryStream Workbook()
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet =
            [
                with(new S.SheetData(
                    new S.Row(
                        new S.Cell
                        {
                            CellReference = "A1",
                            DataType = S.CellValues.InlineString,
                            InlineString = [with(new S.Text("kept"))]
                        })))
            ];
            workbookPart.Workbook =
            [
                with(new S.Sheets(
                    new S.Sheet
                    {
                        Id = "rIdMissing",
                        SheetId = 1,
                        Name = "Dangling"
                    },
                    new S.Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 2,
                        Name = "Kept"
                    }))
            ];
        }

        stream.Position = 0;
        return stream;
    }
}
