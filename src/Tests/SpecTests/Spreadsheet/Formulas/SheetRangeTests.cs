using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// References to the same cells of a range of sheets, <c>Jan:Mar!A1</c>, when the sheets are renamed, deleted
/// and moved: what Excel made of the same workbook and the same step over COM (Excel 16, 2026-12-24).
/// </summary>
public class SheetRangeTests
{
    static readonly DateTime now = new(2026, 11, 17, 9, 0, 0);

    static readonly string[] sheets = ["Jan", "Feb", "Mar", "Apr 1", "Total"];

    // The sheets, and formulas over them on Total, each with a value of its own as Excel would have cached it.
    static byte[] Book()
    {
        string[] formulas =
        [
            "SUM(Jan:Mar!A1)",
            "SUM('Jan:Apr 1'!A2:B3)",
            "SUM(Jan:Mar!A5)+Mar!A5",
            "SUM(Jan:Feb!$A$1)",
            "SUM(Feb:Mar!A:A)",
            "SUM(Period)",
            "SUM(Jan!A1)",
            "\"Jan:Mar!A1\""
        ];
        var total = string.Concat(formulas.Select((_, index) =>
            $"<row r=\"{index + 1}\"><c r=\"A{index + 1}\"><f>{WrittenWorkbook.Escape(_)}</f><v>{700 + index}</v></c></row>"));
        return WrittenWorkbook.Create(
            [
                .. sheets[..4].Select(_ => (_, WrittenWorkbook.Cells(6, 3))),
                ("Total", $"<sheetData>{total}</sheetData>")
            ],
            ("Period", "Jan:Mar!$A$1"));
    }

    static List<string> Read(byte[] xlsx)
    {
        var last = WrittenWorkbook.Look(xlsx, _ => _.WorkbookPart!.Workbook!.Sheets!.Elements<S.Sheet>()
            .Select((sheet, index) => (sheet, index))
            .Single(found => found.sheet.Name == "Total").index);
        return
        [
            .. WrittenWorkbook.Formulas(xlsx, last).Split('\n'),
            .. WrittenWorkbook.Names(xlsx).Split('\n')
        ];
    }

    static async Task AssertChanged(byte[] xlsx, string changed) =>
        await Assert.That(string.Join('\n', Read(xlsx).Except(Read(Book())))).IsEqualTo(changed.ReplaceLineEndings("\n"));

    [Test]
    [Arguments("Jan", "January", """
        A1=SUM(January:Mar!A1)
        A2=SUM('January:Apr 1'!A2:B3)
        A3=SUM(January:Mar!A5)+Mar!A5
        A4=SUM(January:Feb!$A$1)
        A7=SUM(January!A1)
        Period=January:Mar!$A$1
        """)]
    [Arguments("Mar", "Mar 24", """
        A1=SUM('Jan:Mar 24'!A1)
        A3=SUM('Jan:Mar 24'!A5)+'Mar 24'!A5
        A5=SUM('Feb:Mar 24'!A:A)
        Period='Jan:Mar 24'!$A$1
        """)]
    [Arguments("Jan", "Bob's", """
        A1=SUM('Bob''s:Mar'!A1)
        A2=SUM('Bob''s:Apr 1'!A2:B3)
        A3=SUM('Bob''s:Mar'!A5)+Mar!A5
        A4=SUM('Bob''s:Feb'!$A$1)
        A7=SUM('Bob''s'!A1)
        Period='Bob''s:Mar'!$A$1
        """)]
    [Arguments("Jan", "2024", """
        A1=SUM('2024:Mar'!A1)
        A2=SUM('2024:Apr 1'!A2:B3)
        A3=SUM('2024:Mar'!A5)+Mar!A5
        A4=SUM('2024:Feb'!$A$1)
        A7=SUM('2024'!A1)
        Period='2024:Mar'!$A$1
        """)]
    [Arguments("Apr 1", "Apr", "A2=SUM(Jan:Apr!A2:B3)")]
    [Arguments("Feb", "F", """
        A4=SUM(Jan:F!$A$1)
        A5=SUM(F:Mar!A:A)
        """)]
    public async Task Renaming_RewritesAnEnd(string sheet, string name, string changed) =>
        await AssertChanged(WorkbookEditor.RenameSheet(Book(), System.Array.IndexOf(sheets, sheet), name), changed);

    // An end deleted, the range ends at the sheet next to it; a range of one sheet left is that sheet.
    [Test]
    [Arguments("Mar", """
        A1=SUM(Jan:Feb!A1)
        A3=SUM(Jan:Feb!A5)+#REF!
        A5=SUM(Feb!A:A)
        Period=Jan:Feb!$A$1
        """)]
    [Arguments("Jan", """
        A1=SUM(Feb:Mar!A1)
        A2=SUM('Feb:Apr 1'!A2:B3)
        A3=SUM(Feb:Mar!A5)+Mar!A5
        A4=SUM(Feb!$A$1)
        A7=SUM(#REF!)
        Period=Feb:Mar!$A$1
        """)]
    [Arguments("Feb", """
        A4=SUM(Jan!$A$1)
        A5=SUM(Mar!A:A)
        """)]
    [Arguments("Apr 1", "A2=SUM(Jan:Mar!A2:B3)")]
    [Arguments("Mar, Feb", """
        A1=SUM(Jan!A1)
        A3=SUM(Jan!A5)+#REF!
        A4=SUM(Jan!$A$1)
        A5=SUM(#REF!)
        Period=Jan!$A$1
        """)]
    [Arguments("Mar, Feb, Jan", """
        A1=SUM(#REF!)
        A2=SUM('Apr 1'!A2:B3)
        A3=SUM(#REF!)+#REF!
        A4=SUM(#REF!)
        A5=SUM(#REF!)
        A7=SUM(#REF!)
        Period=#REF!
        """)]
    public async Task Deleting_MovesAnEndIn(string deleted, string changed)
    {
        var xlsx = Book();
        foreach (var sheet in deleted.Split(", "))
        {
            xlsx = WorkbookEditor.DeleteSheet(xlsx, System.Array.IndexOf(sheets, sheet), now);
        }

        await AssertChanged(xlsx, changed);
    }

    // An end moved past the other: the range ends at the sheet that was next to it.
    [Test]
    [Arguments("Jan", 4, """
        A1=SUM(Feb:Mar!A1)
        A2=SUM('Feb:Apr 1'!A2:B3)
        A3=SUM(Feb:Mar!A5)+Mar!A5
        A4=SUM(Feb!$A$1)
        Period=Feb:Mar!$A$1
        """)]
    [Arguments("Mar", 0, """
        A1=SUM(Jan:Feb!A1)
        A3=SUM(Jan:Feb!A5)+Mar!A5
        A5=SUM(Feb!A:A)
        Period=Jan:Feb!$A$1
        """)]
    [Arguments("Mar", 1, "A5=SUM(Feb!A:A)")]
    [Arguments("Feb", 4, "A5=SUM(Mar!A:A)")]
    [Arguments("Jan", 1, "A4=SUM(Feb!$A$1)")]
    [Arguments("Jan", 2, """
        A1=SUM(Feb:Mar!A1)
        A3=SUM(Feb:Mar!A5)+Mar!A5
        A4=SUM(Feb!$A$1)
        Period=Feb:Mar!$A$1
        """)]
    [Arguments("Mar", 4, "")]
    [Arguments("Total", 2, "")]
    public async Task Moving_KeepsTheEndsInOrder(string sheet, int to, string changed) =>
        await AssertChanged(WorkbookEditor.MoveSheet(Book(), System.Array.IndexOf(sheets, sheet), to, now), changed);

    // Rows, columns and cells moved on one of the sheets are not moved on the others, so the reference stays.
    [Test]
    public async Task AnEditOfOneSheet_LeavesTheRange()
    {
        await AssertChanged(WorkbookEditor.InsertRows(Book(), 2, 1, 1, now), "A3=SUM(Jan:Mar!A5)+Mar!A6");
        await AssertChanged(WorkbookEditor.DeleteRows(Book(), 2, 1, 1, now), "A3=SUM(Jan:Mar!A5)+Mar!A4");
        await AssertChanged(WorkbookEditor.Copy(Book(), 0, new(1, 1, 1, 1), 0, 6, 3, cut: true, now), "A7=SUM(Jan!C6)");
    }

    static (string? Value, bool? OnLoad) Total(byte[] xlsx, int sheet, int row) =>
        WrittenWorkbook.Look(xlsx, _ => (
            WrittenWorkbook.Sheet(_, sheet).Descendants<S.Cell>().Single(cell => cell.CellReference == $"A{row}").CellValue?.Text,
            _.WorkbookPart!.Workbook!.CalculationProperties?.FullCalculationOnLoad?.Value));

    // The engine has no ranges of sheets: Excel's value is kept, and Excel asked to work it out again.
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    [Arguments(6)]
    public async Task AnEdit_KeepsExcelsValue(int row)
    {
        var xlsx = WorkbookEditor.SetCells(Book(), 0, [new(1, 1, "5")], now);

        await Assert.That(Total(xlsx, 4, row)).IsEqualTo(($"{700 + row - 1}", (bool?) true));
    }

    // Which sheets a range takes in changes with their order, though the formula does not.
    [Test]
    public async Task AMove_AsksForNewValues()
    {
        var xlsx = WorkbookEditor.MoveSheet(Book(), 1, 4, now);

        await Assert.That(Total(xlsx, 3, 1)).IsEqualTo(("700", (bool?) true));
        // SUM(Feb:Mar!A:A) is SUM(Mar!A:A) now, which the engine works out: 10, 20 and on to 60.
        await Assert.That(Total(xlsx, 3, 5).Value).IsEqualTo("210");
    }

    // A name qualified by its sheet, and a reference already lost, spell the new name before the ! alone.
    [Test]
    public async Task Renaming_RewritesAQualifiedName()
    {
        var xlsx = WrittenWorkbook.Create(
            [
                ("Data", WrittenWorkbook.Cells(2, 2)),
                ("Other", WrittenWorkbook.Cells(1, 3, ("A1", "Data!Rate*2+Data!A1"), ("B1", "SUM(Data!#REF!)"), ("C1", "'Data'!Rate")))
            ],
            ("Rate", "Data!$A$2"));

        await Assert.That(WrittenWorkbook.Formulas(WorkbookEditor.RenameSheet(xlsx, 0, "New data"), 1))
            .IsEqualTo("A1='New data'!Rate*2+'New data'!A1\nB1=SUM('New data'!#REF!)\nC1='New data'!Rate");
        await Assert.That(WrittenWorkbook.Formulas(WorkbookEditor.DeleteSheet(xlsx, 0, now), 0))
            .IsEqualTo("A1=#REF!*2+#REF!\nB1=SUM(#REF!)\nC1=#REF!");
    }
}
