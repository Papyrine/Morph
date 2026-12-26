using S = OfficeOpenXml.Spreadsheet;

/// <summary>
/// A cell with <c>alignment/@shrinkToFit</c>: text wider than the cell is set smaller until it fits,
/// where it would otherwise run on over its neighbours, and a number shrinks where it would otherwise
/// fill the cell with <c>#</c>.
///
/// Excel's own sizes, read off its PDF under Calibri 11, are in the comments. The size here is the cell
/// font's scaled by the text area over the text's width, which is Excel's to the printer pixel for 16
/// digits in 8 characters and 2% under it for 9.
/// </summary>
class ShrinkToFitTests
{
    [Test]
    // fits, so is left as it is
    [Arguments("00000000", 8, 11)]
    // Excel 9.96
    [Arguments("000000000", 8, 9.78)]
    // Excel 5.52
    [Arguments("0000000000000000", 8, 5.5)]
    // Excel 2.76
    [Arguments("0000000000000000", 4, 2.75)]
    public async Task TextShrinksToTheCell(string text, int characters, double expected)
    {
        var (shown, size) = Shrunk(characters, ExcelDateSystemTests.DateCell("A1", text, S.CellValues.String), "@");

        await Assert.That(shown).IsEqualTo(text);
        await Assert.That(size).IsEqualTo(expected).Within(0.01);
    }

    // A number shrinks where it would fill the cell with #.
    [Test]
    public async Task NumberShrinksRatherThanFillingWithHashes()
    {
        var (shown, size) = Shrunk(8, ExcelDateSystemTests.DateCell("A1", "123456789", null), "0");

        await Assert.That(shown).IsEqualTo("123456789");
        await Assert.That(size).IsEqualTo(9.78).Within(0.01);
    }

    // The cell's text and its size as at an 11pt sheet scale, read against an unshrunk 11pt cell below it.
    static (string Text, double Size) Shrunk(int characters, S.Cell cell, string formatCode)
    {
        // A width of n characters is stored with Calibri 11's padding, 7 of its 9px screen digits
        using var stream = ExcelDateSystemTests.Workbook(
            false,
            (characters * 9 + 7) / 9.0,
            formatCode,
            cell,
            ExcelDateSystemTests.DateCell("A2", "0", S.CellValues.String));

        using (var package = SpreadsheetDocument.Open(stream, true))
        {
            var format = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<S.CellFormat>().ElementAt(1);
            format.Alignment = new()
            {
                ShrinkToFit = true
            };
            format.ApplyAlignment = true;
        }

        stream.Position = 0;
        var parsed = ExcelConverter.Parse(stream, new ImageExportOptions());
        var rows = parsed.Elements.OfType<TableElement>().Single().Rows;
        var runs = rows[0].Cells[0].Content.Paragraphs().Runs().ToList();
        var reference = rows[1].Cells[0].Content.Paragraphs().Runs().First().Properties.FontSizePoints;
        return (
            string.Concat(runs.Select(_ => _.Text)),
            runs[0].Properties.FontSizePoints / reference * 11);
    }
}
