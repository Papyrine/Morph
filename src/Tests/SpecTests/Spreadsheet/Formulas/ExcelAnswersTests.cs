/// <summary>
/// What Excel 16 gave for a couple of thousand formulas with a range or a list where a function takes one value,
/// asked over COM: nearly every function, in SUMPRODUCT, in SUM and alone. The answers are in
/// <c>ExcelAnswers.txt</c>, a line for a formula: the cell it was asked in, the formula, and what it comes to
/// written as it is (<c>Range.Formula</c>), as an array formula (<c>Range.FormulaArray</c>) and as Excel 365 keeps
/// one typed there (<c>Range.Formula2</c>). One that was not asked, or that Excel refused, is left empty. After
/// those, for some, are the cells that the one typed fills and what is in them.
/// </summary>
public class ExcelAnswersTests
{
    static readonly (string Cell, object Value)[] cells =
    [
        ("A1", 45292), ("A2", 45322), ("A3", 45323), ("A4", 45350.75), ("A5", 45658),
        ("B1", "apple pie"), ("B2", "Banana"), ("B3", "cherry"), ("B4", "12"), ("B5", "x-ray"),
        ("C1", 10), ("C2", -20), ("C3", 30.5), ("C4", -8), ("C5", 0),
        ("D1", "a"), ("D2", "b"), ("D3", "a"), ("D4", "c"), ("D5", "b"),
        ("E1", 1), ("E2", 2), ("E3", 4), ("E4", 8), ("E5", 16),
        ("F1", true), ("F2", 3), ("F3", "word")
    ];

    // What the engine is known to answer otherwise.
    internal static readonly HashSet<string> known =
    [
        // Several ranges at once where a function takes them whole: Excel reads the first alone, or the first cell of
        // each, or none, by which function it is and how deep it stands.
        "SUM(OFFSET(E1,{0,2},0))",
        "SUM(OFFSET(E1,{0;2},0))",
        "SUM(INDIRECT({\"E1:E2\",\"E3\"}))",
        "SUM(OFFSET(E1,0,0,E1:E5))",
        "SUMPRODUCT(COUNT(OFFSET(E1,ROW(E1:E5)-1,0)))",
        "SUMPRODUCT(LARGE(OFFSET(E1,ROW(E1:E5)-1,0),1))",
        "SUMPRODUCT(LARGE(OFFSET(E1,0,0,{3,4,5}),1))",
        "SUMPRODUCT(VLOOKUP(4,OFFSET(E1,0,0,{3,4,5}),1,FALSE))",
        "SUM(OFFSET(E1,{0,1},0,2))",
        "OFFSET(E1,{0,1},0,2)",
        "SUBTOTAL(9,INDEX(C1:E5,0,{1,3}))",

        // An operator at the top of an array formula takes the first of several ranges, and #VALUE! anywhere else.
        "INDIRECT({\"E3\",\"E4\"})*1",
        "OFFSET(E1,E1:E3,0)*1",
        "OFFSET(E1,+E1:E3,0)*1",
        "OFFSET(E1,{1,2,3},0)*1",
        "OFFSET(E1,1,{0,-2})*1",

        // A range that IFS or SWITCH answers with is read whole within a function, and IF's is not.
        "SUM(IFS(E1>0,E1:E5,TRUE,E3)*1)",
        "SUM(SWITCH(E2,2,C1:C5,9)*1)",
        "SUM(IFS(TRUE,E1:E5)+0)",
        "SUM(IFERROR(CHOOSE({1,2},E1:E5,C1:C2),100))",

        // How to match, given as a range.
        "SUMPRODUCT(MATCH(4,E1:E5,E1:E2)*1)",
        "SUM(MATCH(4,E1:E5,E1:E2)*1)",
        "MATCH(4,E1:E5,E1:E2)*1",

        // An array of one is the value in it, and text in it is taken for a number.
        "SUM({\"5\"})",
        "SUM(INDEX({\"5\",\"6\"},0,1))",
        "SUM(INDEX({\"5\";\"6\"},1,0))",

        // The last that is not past the one sought, in a column that is in no order.
        "VLOOKUP(\"a\",D1:E5,2,{FALSE,TRUE})",

        // A whole column is worked cell by cell only as far as there are cells.
        "SUMPRODUCT(--(E:E=\"\"))",
        "SUMPRODUCT(ROW(E:E))",

        // 1 over 1.9999999999999998, rounded twice.
        "8^(-1/3)",
        "(-8)^(-1/3)",

        // A format too long by some other measure than its characters.
        "LEN(TEXT(1,\"0\"&REPT(\"\\x\",127)))",
        "LEN(TEXT(1,\"0\"&REPT(\"\\x\",100)))"
    ];

    [Test]
    [Arguments(0, "plain")]
    [Arguments(1, "array")]
    [Arguments(2, "typed")]
    public async Task EveryFormula_IsWhatExcelGives(int way, string name)
    {
        var wrong = new List<string>();
        var asked = 0;
        foreach (var line in await File.ReadAllLinesAsync(ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "ExcelAnswers.txt"))
        {
            var parts = line.Split('\t');
            if (parts.Length <= way + 2 ||
                parts[way + 2].Length == 0 ||
                known.Contains(parts[1]))
            {
                continue;
            }

            asked++;
            var answer = Answer(parts[0], parts[1], way);
            if (answer != parts[way + 2])
            {
                wrong.Add($"{name} {parts[0]} {parts[1]}: {parts[way + 2]} but was {answer}");
            }
        }

        await Assert.That(asked).IsGreaterThan(400);
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Prepend($"{wrong.Count} of {asked}")));
        }
    }

    // A formula typed is as many cells as Excel makes it, and what each of them is.
    [Test]
    public async Task EveryFormulaTyped_FillsAsManyCells()
    {
        var wrong = new List<string>();
        var asked = 0;
        foreach (var line in await File.ReadAllLinesAsync(ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "ExcelAnswers.txt"))
        {
            if (line.Split('\t') is not [var at, var formula, _, _, _, var filled] ||
                known.Contains(formula))
            {
                continue;
            }

            asked++;
            var (book, cell) = Worked(at, formula, 2);
            var block = cell.ArrayRange!.Value;
            var values = Enumerable.Range(block.FirstRow, block.RowCount)
                .SelectMany(_ => Enumerable.Range(block.FirstColumn, block.ColumnCount).Select(column => Show(book.Sheets[0].Find(_, column)!.Value)));
            var answer = $"{CellReference.Format(block.FirstColumn, block.FirstRow)}:{CellReference.Format(block.LastColumn, block.LastRow)} {string.Join(' ', values)}";
            if (answer != filled)
            {
                wrong.Add($"{formula}: {filled} but was {answer}");
            }
        }

        await Assert.That(asked).IsGreaterThan(40);
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong));
        }
    }

    // An array formula entered over five cells, one under the other, where it is more than one of its own is.
    [Test]
    [Arguments("VLOOKUP(D1:D5,D1:E5,2,FALSE)", "1 2 1 8 2")]
    [Arguments("VLOOKUP(D1:D5&\"\",D1:E5,2,FALSE)", "1 2 1 8 2")]
    [Arguments("VLOOKUP(D1:D5,D1:E5,2,FALSE)*10", "10 20 10 80 20")]
    [Arguments("INDEX(C1:C5,E1:E5)", "10 -20 -8 #REF! #REF!")]
    [Arguments("INDEX(C1:C5,ROW(E1:E5))", "10 -20 30.5 -8 0")]
    [Arguments("INDEX(E1:E5,MATCH(D1:D5,D1:D5,0))", "1 2 1 8 2")]
    [Arguments("XLOOKUP(D1:D5,D1:D5,E1:E5)", "1 2 1 8 2")]
    [Arguments("SUM(VLOOKUP(D1:D5,D1:E5,2,FALSE))", "14 14 14 14 14")]
    [Arguments("CHOOSE(E1:E5,1,2,3,4)", "1 2 4 #VALUE! #VALUE!")]
    [Arguments("IF(E1:E5>2,C1:C5,0)", "0 0 30.5 -8 0")]
    [Arguments("MATCH(E1:E5,E1:E5,0)", "1 2 3 4 5")]
    [Arguments("EDATE(A1:A5,1)", "#VALUE! #VALUE! #VALUE! #VALUE! #VALUE!")]
    [Arguments("EDATE(+A1:A5,1)", "45323 45351 45352 45379 45689")]
    [Arguments("N(E1:E5)", "1 1 1 1 1")]
    [Arguments("T(D1:D5)", "\"a\" \"a\" \"a\" \"a\" \"a\"")]
    [Arguments("ROW(E1:E5)", "1 2 3 4 5")]
    [Arguments("FREQUENCY(E1:E5,{2;5})", "2 1 2 #N/A #N/A")]
    [Arguments("LOOKUP(D1:D5,{\"a\",\"b\",\"c\"},{1,2,3})", "1 2 1 3 2")]
    [Arguments("OFFSET(E1,E1:E5,0)", "#VALUE! #VALUE! #VALUE! #VALUE! #VALUE!")]
    [Arguments("N(OFFSET(E1,ROW(E1:E5)-1,0))", "1 2 4 8 16")]
    [Arguments("OFFSET(E1,ROW(E1:E5)-1,0)", "#VALUE! #VALUE! #VALUE! #VALUE! #VALUE!")]
    [Arguments("INDIRECT(\"E\"&ROW(E1:E5))", "#VALUE! #VALUE! #VALUE! #VALUE! #VALUE!")]
    [Arguments("UNIQUE(D1:D5)", "\"a\" \"b\" \"c\" #N/A #N/A")]
    [Arguments("TRANSPOSE(E1:E5)", "1 1 1 1 1")]
    [Arguments("IFERROR(VLOOKUP(D1:D5,D1:E5,2,FALSE),0)", "1 2 1 8 2")]
    [Arguments("INDEX(E1:E5,N(IF(1,{5;4;3;2;1})))", "16 8 4 2 1")]
    [Arguments("INDEX(A1:E5,E1:E5,5)", "1 2 8 #REF! #REF!")]
    [Arguments("HLOOKUP(D1:D5,{\"a\",\"b\",\"c\";1,2,3},2,FALSE)", "1 2 1 3 2")]
    [Arguments("SUMIF(D1:D5,D1:D5,E1:E5)", "5 18 5 8 18")]
    [Arguments("LEFT(B1:B5,2)", "\"ap\" \"Ba\" \"ch\" \"12\" \"x-\"")]
    [Arguments("SWITCH(D1:D5,\"a\",1,\"b\",2,3)", "1 2 1 3 2")]
    [Arguments("IFS(E1:E5>2,1,TRUE,0)", "0 0 1 1 1")]
    public async Task ABlock_IsFilledAsExcelFillsIt(string formula, string expected)
    {
        var book = Book();
        var master = book.Sheets[0].Add(1, 40);
        master.Formula = formula;
        master.ArrayRange = CellReference.ParseRange("AN1:AN5");
        book.Recalculate();

        await Assert.That(string.Join(' ', Enumerable.Range(1, 5).Select(_ => Show(book.Sheets[0].Find(_, 40)!.Value)))).IsEqualTo(expected);
    }

    // And over three rows of three cells, row by row.
    [Test]
    [Arguments("5", "5 5 5 5 5 5 5 5 5")]
    [Arguments("E2", "2 2 2 2 2 2 2 2 2")]
    [Arguments("{1,2}", "1 2 #N/A 1 2 #N/A 1 2 #N/A")]
    [Arguments("{1;2}", "1 1 1 2 2 2 #N/A #N/A #N/A")]
    [Arguments("E1:E2", "1 1 1 2 2 2 #N/A #N/A #N/A")]
    [Arguments("SUM(E1:E3)", "7 7 7 7 7 7 7 7 7")]
    [Arguments("E1:E2*2", "2 2 2 4 4 4 #N/A #N/A #N/A")]
    [Arguments("OFFSET(E1,{0,1},0)", "#VALUE! #VALUE! #N/A #VALUE! #VALUE! #N/A #VALUE! #VALUE! #N/A")]
    [Arguments("{1,2;3,4}", "1 2 #N/A 3 4 #N/A #N/A #N/A #N/A")]
    [Arguments("J50", "0 0 0 0 0 0 0 0 0")]
    public async Task AWideBlock_IsFilledAsExcelFillsIt(string formula, string expected)
    {
        var book = Book();
        var master = book.Sheets[0].Add(1, 13);
        master.Formula = formula;
        master.ArrayRange = CellReference.ParseRange("M1:O3");
        book.Recalculate();

        var shown = Enumerable.Range(0, 9).Select(_ => Show(book.Sheets[0].Find(1 + _ / 3, 13 + _ % 3)!.Value));
        await Assert.That(string.Join(' ', shown)).IsEqualTo(expected);
    }

    static FormulaWorkbook Book()
    {
        var book = new FormulaWorkbook(new(2026, 11, 10, 15, 30, 0));
        var sheet = book.AddSheet("Sheet1");
        foreach (var (reference, value) in cells)
        {
            var range = CellReference.ParseRange(reference)!.Value;
            sheet.Add(range.FirstRow, range.FirstColumn).Value = value switch
            {
                string text => FormulaValue.FromText(text),
                bool logical => FormulaValue.FromBoolean(logical),
                _ => FormulaValue.FromNumber(Convert.ToDouble(value, CultureInfo.InvariantCulture))
            };
        }

        return book;
    }

    static string Answer(string at, string formula, int way)
    {
        var (_, asked) = Worked(at, formula, way);
        if (asked.Unsupported)
        {
            return "unsupported";
        }

        return Show(asked.Value);
    }

    static (FormulaWorkbook Book, FormulaCell Cell) Worked(string at, string formula, int way)
    {
        var book = Book();
        var place = CellReference.ParseRange(at)!.Value;
        var asked = book.Sheets[0].Add(place.FirstRow, place.FirstColumn);
        asked.Formula = formula;
        if (way > 0)
        {
            asked.ArrayRange = place;
            asked.Dynamic = way == 2;
        }

        book.Recalculate();
        return (book, asked);
    }

    // The answer as the file has it: a number to its last digit, text in quotes and long text by its length.
    static string Show(FormulaValue value) =>
        value switch
        {
            {IsNumber: true, Number: var number} => number.ToString("R", CultureInfo.InvariantCulture),
            {IsText: true, Text: {Length: > 60} text} => $"text of {text.Length} ending {text[^3..]}",
            {IsText: true, Text: var text} => $"\"{text}\"",
            _ => value.ToString()
        };
}
