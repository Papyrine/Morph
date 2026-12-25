public partial class FormulaResultTests
{
    // The blank cells of a range count, those past the last cell of its sheet too, and two ranges as long as one
    // another stay so whatever sheets they are of. A whole column has 1,048,576 cells.
    [Test]
    [Arguments("SUMPRODUCT(--(A1:A300=\"\"))", "297")]
    [Arguments("SUMPRODUCT(--ISBLANK(A1:A300))", "297")]
    [Arguments("SUMPRODUCT((A1:A300=\"\")*(Other!A1:A300=\"\"))", "293")]
    [Arguments("SUMPRODUCT((A1:A300=2)*Other!A1:A300)", "20")]
    [Arguments("SUMPRODUCT((A:A=2)*Other!A:A)", "20")]
    [Arguments("SUMPRODUCT(A5:A300,Other!A5:A300)", "0")]
    [Arguments("INDEX(A:A,5000)", "0")]
    [Arguments("ISBLANK(INDEX(A1:A9000,5000))", "TRUE")]
    [Arguments("INDEX(A1:A9000,9001)", "#REF!")]
    [Arguments("MATCH(TRUE,INDEX(A1:A300=\"\",0),0)", "4")]
    [Arguments("COUNTIF(A:A,\"\")", "1048573")]
    [Arguments("COUNTIFS(A:A,\"\")", "1048573")]
    [Arguments("COUNTIFS(A:A,\"<>2\")", "1048575")]
    [Arguments("COUNTIFS(A:A,\"<>2\",Other!A:A,\"<>10\")", "1048574")]
    [Arguments("COUNTIFS(A:B,\"\")", "2097148")]
    [Arguments("COUNTIFS(1:1,\"\")", "16382")]
    [Arguments("COUNTIFS(A:A,\"\",Other!A:A,70)", "1")]
    [Arguments("SUMIFS(Other!A:A,A:A,\"\")", "220")]
    public async Task PastTheData(string formula, string expected)
    {
        var book = new FormulaWorkbook(new(2026, 11, 10));
        var sheet = book.AddSheet("Sheet1");
        var other = book.AddSheet("Other");
        for (var row = 1; row <= 7; row++)
        {
            other.Add(row, 1).Value = FormulaValue.FromNumber(row * 10);
            if (row <= 3)
            {
                sheet.Add(row, 1).Value = FormulaValue.FromNumber(row);
            }
        }

        sheet.Add(1, 2).Value = FormulaValue.FromText("one");
        var asked = sheet.Add(4, 40);
        asked.Formula = formula;
        book.Recalculate();

        await Assert.That(asked.Value.IsNumber ? asked.Value.Number.ToString("R", CultureInfo.InvariantCulture) : asked.Value.ToString()).IsEqualTo(expected);
    }
}
