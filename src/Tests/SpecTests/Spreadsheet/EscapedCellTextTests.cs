using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Cell text is ST_Xstring (ECMA-376 §22.9.2.19): a character XML cannot hold is written
/// <c>_xHHHH_</c>, so Excel stores a Windows line end as <c>_x000D_</c> followed by a line feed, and a
/// literal <c>_x</c> sequence with its underscore escaped as <c>_x005F_</c>. Excel shows the decoded text,
/// breaking at the line feed and drawing nothing for the carriage return.
/// </summary>
public class EscapedCellTextTests
{
    [Test]
    public async Task SharedString_IsDecoded()
    {
        var text = CellText(new S.SharedStringItem(new S.Text("one_x000D_\ntwo")));

        await Assert.That(text).IsEqualTo("one\ntwo");
    }

    [Test]
    public async Task EscapedUnderscore_StaysLiteral()
    {
        var text = CellText(new S.SharedStringItem(new S.Text("_x005F_x000D_ and _x0041_")));

        await Assert.That(text).IsEqualTo("_x000D_ and A");
    }

    [Test]
    public async Task RichRuns_AreDecoded()
    {
        var text = CellText(
            new S.SharedStringItem(
                new S.Run(
                    new S.RunProperties(new S.Bold()),
                    new S.Text("one_x000D_\n")),
                new S.Run(
                    new S.Text("two"))));

        await Assert.That(text).IsEqualTo("one\ntwo");
    }

    [Test]
    public async Task Flatten_KeepsTheCarriageReturn()
    {
        // The formula engine reads the same text, and LEN counts the carriage return as Excel does
        var text = SharedStrings.Flatten(new S.SharedStringItem(new S.Text("one_x000D_\ntwo")));

        await Assert.That(text).IsEqualTo("one\r\ntwo");
    }

    static string CellText(S.SharedStringItem item)
    {
        using var stream = Workbook(item);
        var document = ExcelConverter.Parse(stream, new ImageExportOptions());
        var table = document.Elements.OfType<TableElement>().Single();
        return string.Concat(
            table.Rows[0].Cells[0].Content
                .Paragraphs()
                .Runs()
                .Select(_ => _.Text));
    }

    static MemoryStream Workbook(S.SharedStringItem item)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var stringsPart = workbookPart.AddNewPart<SharedStringTablePart>();
            stringsPart.SharedStringTable = [with(item)];
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet =
            [
                with(new S.SheetData(
                    new S.Row(
                        new S.Cell
                        {
                            CellReference = "A1",
                            DataType = S.CellValues.SharedString,
                            CellValue = [with("0")]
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
