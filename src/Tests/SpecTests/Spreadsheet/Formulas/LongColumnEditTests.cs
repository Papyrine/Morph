using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// An edit of many cells costs in proportion to them. Each cell used to be looked for from the top of the
/// sheet, so that 40,000 took 15 seconds, and four times as many sixteen times as long.
/// </summary>
public class LongColumnEditTests
{
    const int rows = 10_000;

    static readonly DateTime now = new(2026, 11, 17, 9, 0, 0);

    static List<CellEdit> Column(string text) =>
        Enumerable.Range(1, rows).Select(_ => new CellEdit(_, 3, text)).ToList();

    // Held against reading the same file, working it out and writing it, which every one of these edits does
    // besides and which the machine's other work slows alike. They take two to five times that; looking for each
    // cell from the top took forty times it and up at this many rows.
    [Test]
    [NotInParallel]
    public async Task EditsOfALongColumn_CostLittleMoreThanReadingIt()
    {
        var xlsx = WrittenWorkbook.Create([("Data", WrittenWorkbook.Cells(rows, 2))]);
        var tall = WorkbookEditor.SetRowHeight(xlsx, 0, 1, 1, 30);
        (string Name, Func<byte[]> Edit)[] edits =
        [
            ("cells set on an empty sheet", () => WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, Column("7"), now)),
            ("text set beside numbers", () => WorkbookEditor.SetCells(xlsx, 0, Column("note"), now)),
            ("cells set from the bottom up", () => WorkbookEditor.SetCells(xlsx, 0, Enumerable.Reverse(Column("7")).ToList(), now)),
            ("cells made bold", () => WorkbookEditor.Format(xlsx, 0, new(1, 1, rows, 2), new()
            {
                Bold = true
            })),
            ("cells copied", () => WorkbookEditor.Copy(xlsx, 0, new(1, 1, rows, 1), 0, 1, 4, false, now)),
            ("cells cut", () => WorkbookEditor.Copy(xlsx, 0, new(1, 1, rows, 1), 0, 1, 4, true, now)),
            ("rows made taller", () => WorkbookEditor.SetRowHeight(xlsx, 0, 1, rows, 30)),
            ("rows deleted", () => WorkbookEditor.DeleteRows(xlsx, 0, 2, rows - 2, now)),
            ("rows inserted", () => WorkbookEditor.InsertRows(tall, 0, 2, rows, now))
        ];
        var slow = new List<string>();
        var read = Fastest(() => WorkbookEditor.Recalculate(xlsx, now));
        foreach (var (name, edit) in edits)
        {
            var taken = Fastest(edit);
            if (taken > read * 15)
            {
                slow.Add($"{name}: {taken:0} ms, and {read:0} ms to read");
            }
        }

        await Assert.That(slow).IsEmpty();
    }

    // The fastest of a few goes, which is the one the rest of the machine disturbed least.
    static double Fastest(Func<byte[]> edit)
    {
        var fastest = double.MaxValue;
        for (var go = 0; go < 3; go++)
        {
            var watch = Stopwatch.StartNew();
            edit();
            fastest = Math.Min(fastest, watch.Elapsed.TotalMilliseconds);
        }

        return fastest;
    }

    [Test]
    public async Task CellsSetOutOfOrder_StandInOrder()
    {
        var edited = WorkbookEditor.SetCells(
            WorkbookEditor.Blank(),
            0,
            [
                new(5, 3, "1"),
                new(2, 2, "2"),
                new(5, 1, "3"),
                new(9, 1, "4"),
                new(2, 4, "5"),
                new(5, 2, "6"),
                new(1, 1, "7"),
                new(5, 2, "8"),
                new(2, 3, "9")
            ],
            now);
        var cells = WrittenWorkbook.Look(edited, _ => string.Join(' ', WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>().Select(cell => $"{cell.CellReference!.Value}={cell.CellValue!.Text}")));
        await Assert.That(cells).IsEqualTo("A1=7 B2=2 C2=9 D2=5 A5=3 B5=8 C5=1 A9=4");
    }

    [Test]
    public async Task RowsDeleted_LeaveTheRestInOrder()
    {
        var edited = WorkbookEditor.DeleteRows(WrittenWorkbook.Create([("Data", WrittenWorkbook.Cells(9, 1))]), 0, 3, 4, now);
        var cells = WrittenWorkbook.Look(edited, _ => string.Join(' ', WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>().Select(cell => $"{cell.CellReference!.Value}={cell.CellValue!.Text}")));
        await Assert.That(cells).IsEqualTo("A1=10 A2=20 A3=70 A4=80 A5=90");
    }

    // Four thousand shared formulas of two cells each, every one written out as its cells are set.
    [Test]
    [NotInParallel]
    public async Task ManySharedFormulas_AreEachWrittenOut()
    {
        var shared = new StringBuilder("<sheetData>");
        const int groups = 4000;
        for (var row = 1; row <= groups; row++)
        {
            shared.Append($"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"B{row}\"><f t=\"shared\" si=\"{row}\" ref=\"B{row}:C{row}\">A{row}*2</f></c><c r=\"C{row}\"><f t=\"shared\" si=\"{row}\"/></c></row>");
        }

        var xlsx = WrittenWorkbook.Create([("Data", shared.Append("</sheetData>").ToString())]);
        byte[] edited = [];
        var taken = Fastest(() => edited = WorkbookEditor.SetCells(xlsx, 0, Enumerable.Range(1, groups).Select(_ => new CellEdit(_, 2, "5")).ToList(), now));
        await Assert.That(WrittenWorkbook.Formulas(edited, 0).Split('\n')[^1]).IsEqualTo($"C{groups}=B{groups}*2");
        await Assert.That(taken).IsLessThan(Fastest(() => WorkbookEditor.Recalculate(xlsx, now)) * 15);
    }
}
