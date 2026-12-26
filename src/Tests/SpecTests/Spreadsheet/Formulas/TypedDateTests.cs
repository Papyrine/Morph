/// <summary>
/// What Excel 16 makes of a date, a time or a fraction as it is typed, asked over COM in 2026, which is the year of a day
/// typed without one. <c>TypedDates.txt</c> has some four thousand typed in cells of no format: what was typed; the number
/// the cell then held, or nothing where it was a text; and the format the cell was given. VALUE reads every one of them as
/// the cell does. <c>TypedAmongNumbers.txt</c> has fifty typed in cells of twenty formats: the format, what was typed, the
/// number, and the format the cell then had, or nothing where it had kept its own.
///
/// Left out are a day and a time with more after them, which Excel passes over (<c>1/2 1:00 3</c>), and a time ending in a
/// point before a day (<c>1:30. 1/2/2024</c>), which it reads as neither: both are text here. So is a plus typed before a
/// day, which is asked about below.
/// </summary>
public class TypedDateTests
{
    static readonly DateTime now = new(2026, 12, 26, 9, 30, 0);

    static readonly DateReading reading = new(DateSystem.From1900, now.Year);

    [Test]
    public async Task EveryDate_IsReadAsExcelReadsIt()
    {
        var wrong = new List<string>();
        var lines = await Lines("TypedDates.txt");
        foreach (var line in lines)
        {
            var parts = line.Split('\t');
            var (typed, expected, format) = (parts[0], parts[1], parts[2]);
            var entry = CellEntry.Read(typed, reading);
            var value = FormulaCoercion.ParseNumber(typed, reading);
            if (expected.Length == 0)
            {
                if (entry.Kind == CellEntryKind.Number ||
                    value != null)
                {
                    wrong.Add($"{typed}: a text but was {entry.Number} and {value}");
                }

                continue;
            }

            if (entry.Kind != CellEntryKind.Number ||
                !Same(entry.Number, expected) ||
                value is not { } read ||
                !Same(read, expected))
            {
                wrong.Add($"{typed}: {expected} but was {entry.Kind} {entry.Number} and {value}");
            }
            else if ((entry.ImpliedFormat ?? "General") != format)
            {
                wrong.Add($"{typed}: {format} but was {entry.ImpliedFormat}");
            }
        }

        await Assert.That(lines.Length).IsGreaterThan(4_000);
        AssertNone(wrong);
    }

    // 1/2 is the second of January, but a half in a cell that shows numbers.
    [Test]
    public async Task ADayTypedAmongNumbers_IsAFraction()
    {
        var typed = (await Lines("TypedAmongNumbers.txt"))
            .Select(_ => _.Split('\t'))
            .GroupBy(_ => _[0])
            .Select(_ => _.ToList())
            .ToList();
        var xlsx = WorkbookEditor.Blank();
        var edits = new List<CellEdit>();
        for (var index = 0; index < typed.Count; index++)
        {
            var column = index + 1;
            xlsx = WorkbookEditor.Format(xlsx, 0, new(1, column, typed[index].Count, column), new()
            {
                NumberFormat = typed[index][0][0]
            });
            edits.AddRange(typed[index].Select((_, row) => new CellEdit(row + 1, column, _[1])));
        }

        var sheet = WorkbookGrid.Read(WorkbookEditor.SetCells(xlsx, 0, edits, now), ProjectFonts.Directory).Sheets[0];
        var wrong = new List<string>();
        for (var index = 0; index < typed.Count; index++)
        {
            for (var row = 0; row < typed[index].Count; row++)
            {
                var (own, input, expected, then) = (typed[index][row][0], typed[index][row][1], typed[index][row][2], typed[index][row][3]);
                var cell = sheet.Cell(row + 1, index + 1)!;
                var isRead = expected.Length == 0 ? cell.Number == null : cell.Number is { } number && Same(number, expected);
                if (!isRead ||
                    (cell.Look.NumberFormat ?? "General") != (then.Length > 0 ? then : own))
                {
                    wrong.Add($"{input} in {own}: {expected} {then} but was {cell.Number} {cell.Look.NumberFormat}");
                }
            }
        }

        await Assert.That(edits.Count).IsGreaterThan(1_000);
        AssertNone(wrong);
    }

    // What this started from: 1 1/2 and 1/2 stayed text, and Jan 2024 was shown as the first of it.
    [Test]
    [Arguments("1 1/2", "1 1/2", "1.5")]
    // The top is as wide as the format has it: a space for its second digit.
    [Arguments("-2 3/16", "-2  3/16", "-2.1875")]
    [Arguments("1/2", "2-Jan", "1/2/2026")]
    [Arguments("1/32", "Jan-32", "1/1/1932")]
    [Arguments("Jan 2024", "Jan-24", "1/1/2024")]
    [Arguments("Jan 2, 2024", "2-Jan-24", "1/2/2024")]
    [Arguments("1:30:15", "1:30:15", "1:30:15 AM")]
    public async Task ItsCell_ShowsItAsExcelDoes(string typed, string shown, string input)
    {
        var xlsx = WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, [new(1, 1, typed)], now);

        var cell = WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0].Cell(1, 1)!;
        await Assert.That(cell.Display).IsEqualTo(shown);
        await Assert.That(cell.Input).IsEqualTo(input);
    }

    [Test]
    [Arguments(2026, "46024 47150 46024 1")]
    [Arguments(2028, "46754 46812 46754 1")]
    public async Task ADayWithoutAYear_IsOfTheYearItIsReadIn(int year, string expected)
    {
        List<CellEdit> edits =
        [
            new(1, 1, "1/2"),
            // February 2029 where the year has no such day.
            new(2, 1, "2/29"),
            new(3, 1, "=VALUE(\"1/2\")"),
            new(4, 1, "=COUNTIF(A1:A2,\"1/2\")")
        ];
        var xlsx = WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, edits, new(year, 6, 30));

        var sheet = WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0];
        await Assert.That(string.Join(' ', Enumerable.Range(1, 4).Select(_ => sheet.Cell(_, 1)!.Number))).IsEqualTo(expected);
    }

    // Over COM each is a text, but +1/2 typed at the keyboard is the formula =+1/2, as +A1 is one.
    [Test]
    public async Task APlusBeforeADay_IsAFormulaWhereItCanBeOne()
    {
        var read = new[] {"+1/2", "+1/2/2024", "+1:00", "+Jan 2", "+3 PM", "+1 1/2", "+(5)"}
            .Select(_ => CellEntry.Read(_, reading))
            .Select(_ => $"{_.Kind} {_.Text}{(_.Kind == CellEntryKind.Number ? _.Number : null)}");

        await Assert.That(string.Join(", ", read)).IsEqualTo("Formula 1/2, Formula 1/2/2024, Text +1:00, Text +Jan 2, Text +3 PM, Number 1.5, Formula (5)");
    }

    // The 1904 system starts in 1904, and has no 29 February 1900.
    [Test]
    [Arguments("1/1/1904", 0d)]
    [Arguments("1/2", 44562d)]
    [Arguments("12/31/1903", null)]
    [Arguments("2/29/1900", null)]
    public async Task ADay_IsCountedInTheWorkbooksDateSystem(string typed, double? serial) =>
        await Assert.That(FormulaCoercion.ParseNumber(typed, new(DateSystem.From1904, 2026))).IsEqualTo(serial);

    static Task<string[]> Lines(string name) =>
        File.ReadAllLinesAsync(ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + name);

    static bool Same(double number, string expected)
    {
        var other = double.Parse(expected, CultureInfo.InvariantCulture);
        return Math.Abs(number - other) <= 1e-14 * Math.Abs(other);
    }

    static void AssertNone(List<string> wrong)
    {
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Take(40).Prepend(wrong.Count.ToString())));
        }
    }
}
