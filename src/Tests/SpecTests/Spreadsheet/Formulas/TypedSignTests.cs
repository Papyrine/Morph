/// <summary>
/// What Excel 16 makes of what is typed with a sign before it, which starts a formula as <c>=</c> does unless it is a
/// number: asked in 2026 by posting the characters to Excel's own window, as COM makes a text of each.
/// <c>TypedSigns.txt</c> has some 2,400: what was typed; what the cell then held, which is a formula, a number, or
/// nothing but the text; and what it held where Excel read the same from a text file, which it does as it does a paste.
/// <c>refused</c> is what Excel does not take, or takes only once it has put it right, as <c>-(5</c>.
///
/// Left out are what Excel writes another way (<c>--.5</c> as <c>=--0.5</c>, <c>-+5</c> as <c>=-5</c>), and what is read
/// otherwise here after a <c>=</c> as well: a union, an intersection (<c>-A1 A2</c>), <c>SUM (A1)</c>, and the names R
/// and C, which Excel has not got.
/// </summary>
public class TypedSignTests
{
    static readonly DateTime now = new(2026, 12, 26, 9, 30, 0);

    static readonly DateReading reading = new(DateSystem.From1900, now.Year);

    [Test]
    public async Task EveryEntry_IsWhatExcelMakesOfIt()
    {
        var entries = await Entries();
        var wrong = new List<string>();
        foreach (var (typed, held, _) in entries.Where(_ => _.Held == "refused"))
        {
            if (!IsRefused(typed))
            {
                wrong.Add($"{typed}: {held}");
            }
        }

        Compare(
            wrong,
            [.. entries.Where(_ => _.Held != "refused").Select(_ => (_.Typed, _.Held))],
            _ => _);

        await Assert.That(entries.Count).IsGreaterThan(2_000);
        AssertNone(wrong);
    }

    // Pasted, one line that is no formula does not keep the others out: it is text.
    [Test]
    public async Task EveryEntry_Pasted_IsWhatExcelMakesOfIt()
    {
        var entries = await Entries();
        var wrong = new List<string>();
        Compare(
            wrong,
            [.. entries.Select(_ => (_.Typed, _.Pasted))],
            _ => _ with {IsPasted = true});

        await Assert.That(entries.Count(_ => _.Held == "refused" && _.Pasted == "text")).IsGreaterThan(500);
        AssertNone(wrong);
    }

    [Test]
    [Arguments("-A1", "=-A1", -7d)]
    [Arguments("+A1", "=+A1", 7d)]
    [Arguments("-1/2", "=-1/2", -0.5)]
    [Arguments("+1/2", "=1/2", 0.5)]
    [Arguments("-5-3", "=-5-3", -8d)]
    // A sign goes before a power in Excel.
    [Arguments("-A1^2", "=-A1^2", 49d)]
    [Arguments("-SUM(A1:A2)", "=-SUM(A1:A2)", -10d)]
    [Arguments("--A1", "=--A1", 7d)]
    [Arguments("-A1 ", "=-A1", -7d)]
    public async Task AFormula_IsWorkedOut(string typed, string input, double value)
    {
        var cell = Cell([new(1, 1, "7"), new(2, 1, "3"), new(5, 3, typed)]);

        await Assert.That(cell.Input).IsEqualTo(input);
        await Assert.That(cell.Number).IsEqualTo(value);
    }

    // -1/2 is a number where the cell shows numbers, as 1/2 is, and nothing is a formula where it shows text.
    [Test]
    [Arguments("0.00", "-1/2", "-0.5", "0.00")]
    [Arguments("# ?/?", "- 1/2", "-0.5", "# ?/?")]
    [Arguments("0.00E+00", "-1/2%", "-0.005", "0.00%")]
    [Arguments("d-mmm", "-1/2", "=-1/2", "d-mmm")]
    [Arguments("h:mm", "+1/2", "=1/2", "h:mm")]
    [Arguments("0.00", "-1/2/2024", "=-1/2/2024", "0.00")]
    [Arguments("0.00E+00", "-TODAY()", "=-TODAY()", "m/d/yyyy")]
    [Arguments("0.00", "-TODAY()", "=-TODAY()", "0.00")]
    [Arguments("@", "-A1", "-A1", "@")]
    [Arguments("@", "+A1", "+A1", "@")]
    public async Task ACellsFormat_SaysWhatItIsAndGivesWay(string own, string typed, string input, string then)
    {
        var xlsx = WorkbookEditor.Format(WorkbookEditor.Blank(), 0, new(5, 3, 5, 3), new()
        {
            NumberFormat = own
        });

        var cell = Cell([new(5, 3, typed)], xlsx);
        await Assert.That(cell.Number is { } number && !cell.HasFormula ? number.ToString(CultureInfo.InvariantCulture) : cell.Input).IsEqualTo(input);
        await Assert.That(cell.Look.NumberFormat).IsEqualTo(then);
    }

    [Test]
    [Arguments("m/d/yyyy", "-A1", "m/d/yyyy")]
    [Arguments("m/d/yyyy", "+A1+1", "m/d/yyyy")]
    [Arguments("0%", "-SUM(A1:A3)", "0%")]
    [Arguments("0%", "+A1*2", "General")]
    [Arguments("0%", "-5%*2", "General")]
    public async Task ACellOfNoFormat_IsAsTheCellsItReads(string beside, string typed, string then)
    {
        var xlsx = WorkbookEditor.Format(WorkbookEditor.Blank(), 0, new(1, 1, 3, 1), new()
        {
            NumberFormat = beside
        });

        await Assert.That(Cell([new(5, 3, typed)], xlsx).Look.NumberFormat ?? "General").IsEqualTo(then);
    }

    // Excel refuses some of these, and leaves the others as they are.
    [Test]
    [Arguments("-")]
    [Arguments("+")]
    [Arguments("--")]
    [Arguments("- -")]
    [Arguments("=")]
    [Arguments("==")]
    [Arguments("-=")]
    public async Task SignsAlone_AreText(string typed)
    {
        var cell = Cell([new(5, 3, typed)]);

        await Assert.That(cell.Input).IsEqualTo(typed);
        await Assert.That(cell.HasFormula).IsFalse();
    }

    // What starts with a sign may be no formula at all, so its refusal says how to keep it as it is.
    [Test]
    public async Task WhatIsNoFormula_IsRefused_AndKeptAsTextAfterAnApostrophe()
    {
        await Assert.That(() => Cell([new(5, 3, "-5 apples")]))
            .Throws<InvalidOperationException>()
            .WithMessage("There's a problem with this formula: 'apples' is not expected here. To keep it as text, type ' before it.");
        await Assert.That(() => Cell([new(5, 3, "=5 apples")]))
            .Throws<FormulaSyntaxException>()
            .WithMessage("There's a problem with this formula: 'apples' is not expected here.");

        await Assert.That(Cell([new(5, 3, "'-5 apples")]).Display).IsEqualTo("-5 apples");
        await Assert.That(Cell([new(5, 3, "-5 apples") {IsPasted = true}]).Display).IsEqualTo("-5 apples");
    }

    // Ctrl+Enter: each cell's formula reads as far from it as the one it was typed for, and what is no formula stays.
    [Test]
    [Arguments("-A1", "=-A1 =-B1 =-A2 -A1")]
    [Arguments("=A1+$A$1", "=A1+$A$1 =B1+$A$1 =A2+$A$1 =A1+$A$1")]
    [Arguments("-5", "-5 -5 -5 -5")]
    [Arguments("A1", "A1 A1 A1 A1")]
    public async Task WhatIsTypedInSeveralCells_IsMovedToEach(string typed, string expected)
    {
        // The last of the four shows text.
        var xlsx = WorkbookEditor.Format(WorkbookEditor.Blank(), 0, new(6, 4, 6, 4), new()
        {
            NumberFormat = "@"
        });
        (int Row, int Column)[] cells = [(5, 3), (5, 4), (6, 3), (6, 4)];

        xlsx = WorkbookEditor.SetCells(xlsx, 0, [.. cells.Select(_ => new CellEdit(_.Row, _.Column, typed) {TypedFor = (5, 3)})], now);

        var sheet = WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0];
        await Assert.That(string.Join(' ', cells.Select(_ => sheet.Cell(_.Row, _.Column)!.Input))).IsEqualTo(expected);
    }

    // Excel makes a header the text 0 of any formula. Here it is the column's name as it was typed.
    [Test]
    [Arguments("-Cost")]
    [Arguments("- Cost, net")]
    [Arguments("=Cost")]
    public async Task ATablesHeader_IsNoFormula(string typed)
    {
        var xlsx = await File.ReadAllBytesAsync(ProjectFiles.ProjectDirectory + "Inputs" + "excel" + "back-to-school-planner" + "input.xlsx");
        var table = Read(xlsx).Tables.First(_ => _.Name == "Checklist");
        var quantity = table.Range.FirstColumn + table.ColumnIndex("Qty");

        var book = Read(WorkbookEditor.SetCells(xlsx, table.Sheet, [new(table.Range.FirstRow, quantity, typed)], now));

        await Assert.That(book.Tables.First(_ => _.Name == "Checklist").ColumnIndex(typed)).IsEqualTo(table.ColumnIndex("Qty"));
        await Assert.That(book.Cell(table.Sheet, table.Range.FirstRow, quantity)!.Formula).IsNull();
    }

    // Neither a time nor a duration is a range of rows. What names rows that no sheet has was a fault, and a range to a
    // number went into the file, which Excel reads as text.
    [Test]
    [Arguments("1:00")]
    [Arguments("1:1048577")]
    [Arguments("$1:$0")]
    [Arguments("1:30:15")]
    [Arguments("A1:5")]
    [Arguments("5:A1")]
    [Arguments("A1:-5")]
    [Arguments("A1:(5)")]
    [Arguments("A1:\"a\"")]
    [Arguments("TRUE:A1")]
    [Arguments("A1:{1,2}")]
    [Arguments("SUM(A1:5)")]
    public async Task ARange_GoesFromOneReferenceToAnother(string formula) =>
        await Assert.That(() => FormulaText.ForFile(formula, new(), 0)).Throws<FormulaSyntaxException>();

    [Test]
    [Arguments("5:30")]
    [Arguments("1:30:A5")]
    [Arguments("#REF!:A1")]
    [Arguments("A1:B2%")]
    [Arguments("A1:INDEX(A1:A9,3)")]
    public async Task ARangeOfReferences_IsRead(string formula) =>
        await Assert.That(FormulaText.ForFile(formula, new(), 0).Text).IsEqualTo(formula);

    // Each entry in a row of its own, all in one edit, beside what Excel's cell held.
    static void Compare(List<string> wrong, List<(string Typed, string Held)> entries, Func<CellEdit, CellEdit> change)
    {
        var edits = entries.Select((entry, index) => change(new(index + 1, 5, entry.Typed))).ToList();
        var sheet = WorkbookGrid.Read(WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, edits, now), ProjectFonts.Directory).Sheets[0];
        for (var index = 0; index < entries.Count; index++)
        {
            var (typed, held) = entries[index];
            var cell = sheet.Cell(index + 1, 5)!;
            var isHeld = held switch
            {
                "text" => !cell.HasFormula && cell.Number == null && cell.Input == typed,
                ['=', ..] => cell.HasFormula && Spelled(cell.Input) == Spelled(held),
                _ => !cell.HasFormula && cell.Number is { } number && Same(number, held)
            };
            if (!isHeld)
            {
                wrong.Add($"{typed}: {held} but was {cell.Input} {cell.Number}");
            }
        }
    }

    // Excel writes a name as it first saw it, and takes out some of the spaces.
    static string Spelled(string formula) =>
        formula.Replace(" ", string.Empty).ToUpperInvariant();

    static bool Same(double number, string expected)
    {
        var other = double.Parse(expected, CultureInfo.InvariantCulture);
        return Math.Abs(number - other) <= 1e-14 * Math.Abs(other);
    }

    static bool IsRefused(string typed)
    {
        if (CellEntry.Read(typed, reading) is not {Kind: CellEntryKind.Formula} entry)
        {
            return false;
        }

        try
        {
            FormulaText.ForFile(entry.Text, new(), 0);
            return false;
        }
        catch (FormulaSyntaxException)
        {
            return true;
        }
    }

    static GridCell Cell(List<CellEdit> edits, byte[]? xlsx = null) =>
        WorkbookGrid.Read(WorkbookEditor.SetCells(xlsx ?? WorkbookEditor.Blank(), 0, edits, now), ProjectFonts.Directory).Sheets[0].Cell(5, 3)!;

    static FormulaWorkbook Read(byte[] xlsx)
    {
        using var stream = new MemoryStream(xlsx);
        using var document = SpreadsheetDocument.Open(stream, false);
        return FormulaWorkbook.Read(document.WorkbookPart!, now);
    }

    static async Task<List<(string Typed, string Held, string Pasted)>> Entries()
    {
        var lines = await File.ReadAllLinesAsync(ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "TypedSigns.txt");
        return [.. lines.Select(_ => _.Split('\t')).Select(_ => (_[0], _[1], _[2]))];
    }

    static void AssertNone(List<string> wrong)
    {
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Take(40).Prepend(wrong.Count.ToString())));
        }
    }
}
