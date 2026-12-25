/// <summary>
/// What Excel 16 keeps a formula as when it is typed, and what it shows of it, asked over COM of some three and a half
/// thousand formulas (<c>TypedFormulas.txt</c>, a line for a formula). A line has the formula as it was typed; whether
/// the file has it as an array formula; its text in the file; what the formula bar shows; and the same two of the
/// formula entered as an older Excel has one (<c>Range.Formula</c>). A text that is the one typed is left empty, as is
/// one of the older formula's that is the typed one's, and a formula Excel would not enter so has a dash.
/// </summary>
public class TypedFormulaTests
{
    // What is kept otherwise, all of it ways of writing the same.
    static readonly HashSet<string> writtenOtherwise =
    [
        // Excel writes a number out again as it has read it, to 15 digits and without an E up to 20 of them.
        "ROWS(UNIQUE({1;1.0000000000000009}))",
        "ROWS(UNIQUE({0.3;0.30000000000000004}))",
        "(-1)^(9007199254740993)",
        "(-1)^(1E15)",
        "(-1)^(1E16)",
        "(-1)^(3E9)",
        "(-2)^(3E9)",

        // And takes off a + before a number.
        "SUMPRODUCT(IFERROR(+1/C1:C5,7)*1)",
        "SUM(IFERROR(+1/C1:C5,7)*1)",
        "IFERROR(+1/C1:C5,7)*1",
        "INDEX(E1:E5,+2)",

        // A function there is none of is written as it was the first time, which was in small letters.
        "NOSUCH(@E1:E5)",
        "NOSUCH(E1)*2",
        "SUM(NOSUCH(E1))",
        "SUM(NOSUCH(E1:E5)*2)"
    ];

    // Older formulas in which Excel shows an @ before what is one value anyway, or a list that one is not taken of.
    static readonly HashSet<string> shownOtherwise =
    [
        "SUM(VLOOKUP(N(IF(1,{1,4})),E1:F5,1,FALSE))",
        "SUM(HLOOKUP(T(IF(1,{\"a\",\"x\"})),{\"a\",\"x\";1,2},2,FALSE))",
        "SUM(IFERROR(CHOOSE({1,2},E1:E5,C1:C2),100))",
        "SUM(VLOOKUP(T(IF(1,{\"a\",\"b\"})),D1:E5,2,FALSE))",
        "SUM(VLOOKUP(T(IF({1},D1:D5)),D1:E5,2,FALSE))",
        "SUM(VLOOKUP(T(IF({1},{\"a\",\"b\"})),D1:E5,2,FALSE))",
        "SUMPRODUCT(INDEX(OFFSET(E1,0,0,{3,4,5}),1))",
        "IF({1,0},E1:E5,2)",
        "CHOOSE({1,2},E1:E5,C1:C5)"
    ];

    static readonly DateTime now = new(2026, 12, 25);

    [Test]
    public async Task EveryFormula_IsKeptAsExcelKeepsIt()
    {
        var names = Names();
        var wrong = new List<string>();
        var asked = 0;
        foreach (var (typed, isArray, stored, _, _, _) in await Read())
        {
            if (IsRefused(typed))
            {
                continue;
            }

            asked++;
            var kept = FormulaText.ForFile(typed, names, 1);
            if (kept != (stored, isArray) &&
                !writtenOtherwise.Contains(typed))
            {
                wrong.Add($"{typed}: {(stored, isArray)} but was {kept}");
            }
        }

        await Assert.That(asked).IsGreaterThan(3500);
        AssertNone(wrong);
    }

    [Test]
    public async Task EveryFormula_IsShownAsExcelShowsIt()
    {
        var names = Names();
        var wrong = new List<string>();
        foreach (var (typed, isArray, stored, shown, older, olderShown) in await Read())
        {
            if (IsRefused(typed))
            {
                continue;
            }

            var was = isArray ? FormulaText.ForDisplay(stored) : FormulaText.ForDisplay(stored, names, 1);
            if (was != "=" + shown)
            {
                wrong.Add($"{typed}: ={shown} but was {was}");
            }

            if (older != null &&
                !shownOtherwise.Contains(older) &&
                FormulaText.ForDisplay(older, names, 2) is var asOlder &&
                asOlder != "=" + olderShown)
            {
                wrong.Add($"{older}, an older one: ={olderShown} but was {asOlder}");
            }
        }

        AssertNone(wrong);
    }

    // The fault that this started from: some 200 formulas came to #VALUE! or to one row's answer when typed.
    [Test]
    public async Task EveryFormulaTyped_IsWhatExcelGives()
    {
        const int apart = 40;
        const int column = 40;
        var formulas = (await File.ReadAllLinesAsync(Path("ExcelAnswers.txt")))
            .Select(_ => _.Split('\t'))
            .Where(_ => _.Length > 4 && _[4].Length > 0 && _[2] != _[4] && !ExcelAnswersTests.known.Contains(_[1]))
            .Select(_ => (Formula: _[1], Answer: _[4]))
            .DistinctBy(_ => _.Formula)
            .ToList();

        var edits = new List<CellEdit>
        {
            new(1, 2, "apple pie"), new(2, 2, "Banana"), new(3, 2, "cherry"), new(4, 2, "'12"), new(5, 2, "x-ray"),
            new(1, 3, "10"), new(2, 3, "-20"), new(3, 3, "30.5"), new(4, 3, "-8"), new(5, 3, "0"),
            new(1, 4, "a"), new(2, 4, "b"), new(3, 4, "a"), new(4, 4, "c"), new(5, 4, "b"),
            new(1, 5, "1"), new(2, 5, "2"), new(3, 5, "4"), new(4, 5, "8"), new(5, 5, "16"),
            new(1, 6, "TRUE"), new(2, 6, "3"), new(3, 6, "word"),
            new(1, 1, "45292"), new(2, 1, "45322"), new(3, 1, "45323"), new(4, 1, "45350.75"), new(5, 1, "45658")
        };
        edits.AddRange(formulas.Select((_, index) => new CellEdit(200 + index * apart, column, "=" + _.Formula)));
        var xlsx = WorkbookEditor.SetCells(WorkbookEditor.Blank(), 0, edits, now);

        var book = WrittenWorkbook.Look(xlsx, _ => FormulaWorkbook.Read(_.WorkbookPart!, now));
        var wrong = new List<string>();
        for (var index = 0; index < formulas.Count; index++)
        {
            var (formula, answer) = formulas[index];
            var value = book.Sheets[0].Find(200 + index * apart, column)?.Value ?? default;
            var was = value.IsText ? $"\"{value.Text}\"" : value.IsNumber ? value.Number.ToString("R", CultureInfo.InvariantCulture) : value.ToString();
            if (was != answer)
            {
                wrong.Add($"{formula}: {answer} but was {was}");
            }
        }

        await Assert.That(formulas.Count).IsGreaterThan(200);
        AssertNone(wrong);
    }

    // A LET or a LAMBDA whose names are none, or not one for each value, is not kept.
    [Test]
    [Arguments("LET(x,5)")]
    [Arguments("LET(x,1,y,2)")]
    [Arguments("LET(5,1,2)")]
    [Arguments("LET(A1,1,A1)")]
    [Arguments("LET(x,1,X,2,x)")]
    [Arguments("LET([x],1,x)")]
    [Arguments("LET(x.y,1,2)")]
    [Arguments("LAMBDA(x,x,x+1)(1,2)")]
    [Arguments("LAMBDA(1,2)")]
    [Arguments("SUM(LET(x+1,2,x))")]
    public async Task AValueWithoutANameOfItsOwn_IsRefused(string typed) =>
        await Assert.That(() => FormulaText.ForFile(typed, Names(), 1)).Throws<FormulaSyntaxException>();

    static void AssertNone(List<string> wrong)
    {
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Prepend(wrong.Count.ToString())));
        }
    }

    // A union and an intersection, which the parser does not read.
    static bool IsRefused(string typed)
    {
        try
        {
            FormulaParser.Parse(typed);
            return false;
        }
        catch (FormulaSyntaxException)
        {
            return true;
        }
    }

    static string Path(string file) =>
        ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + file;

    static async Task<List<(string Typed, bool IsArray, string Stored, string Shown, string? Older, string OlderShown)>> Read()
    {
        var formulas = new List<(string, bool, string, string, string?, string)>();
        foreach (var line in await File.ReadAllLinesAsync(Path("TypedFormulas.txt")))
        {
            var parts = line.Split('\t');
            var typed = parts[0];
            string Told(int place, string otherwise) =>
                parts.Length > place && parts[place].Length > 0 ? parts[place] : otherwise;

            var stored = Told(2, typed);
            var shown = Told(3, typed);
            var older = Told(4, stored);
            formulas.Add((typed, parts[1] == "array", stored, shown, older == "-" ? null : older, Told(5, shown)));
        }

        return formulas;
    }

    // The workbook that Excel was asked in.
    static FormulaNames Names()
    {
        var names = new FormulaNames();
        names.AddSheet("Sheet1", 0);
        names.AddSheet("Typed", 1);
        names.AddSheet("Older", 2);
        names.AddSheet("Data", 3);
        names.AddTable(new("Stock", 3, CellReference.ParseRange("A1:C4")!.Value, 1, 0, ["Item", "Unit Price", "Count"]));
        names.AddName(-1, "one", "Sheet1!$E$1");
        names.AddName(-1, "many", "Sheet1!$E$1:$E$5");
        names.AddName(-1, "made", "Sheet1!$E$1:$E$5*2");
        names.AddName(-1, "rate", "0.2");
        names.AddName(-1, "listed", "{1,2,3}");
        names.AddName(-1, "summed", "SUM(Sheet1!$E$1:$E$5)");
        names.AddName(-1, "moved", "OFFSET(Sheet1!$E$1,0,0,3,1)");
        return names;
    }
}
