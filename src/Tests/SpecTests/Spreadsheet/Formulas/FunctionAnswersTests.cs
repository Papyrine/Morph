/// <summary>
/// What Excel 16 gave for some thousands of formulas that ask one function each, or a few within one another, asked
/// over COM on the cells of <c>FunctionAnswers/Cells.txt</c>, and those of <c>DatabasesCells.txt</c> beside them for
/// DSUM and its like. The other files there hold the answers, a line for a formula: the formula, and what it comes to
/// in AA50 written as it is (<c>Range.Formula</c>), as an array formula (<c>Range.FormulaArray</c>) and as Excel 365
/// keeps one typed (<c>Range.Formula2</c>), then the cells that the one typed fills and what is in them. One that
/// Excel refused is left empty.
/// </summary>
public class FunctionAnswersTests
{
    static readonly string directory = ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "FunctionAnswers";

    // What the engine is known to answer otherwise, however it is written.
    static readonly HashSet<string> known =
    [
        // In the last digits.
        "MULTINOMIAL(C2:C5)",

        // Excel stops looking after some seven digits, so far out.
        "T.INV(1E-10,60)",
        "T.INV(1E-10,1000)",
        "T.INV.2T(1E-10,1000)",
        "TINV(1E-10,1000)",
        "CHISQ.INV.RT(1E-10,1)",
        "CHISQ.INV.RT(1E-10,1.9)",
        "CHIINV(1E-10,1)",
        "CHIINV(1E-10,1.9)",

        // What is left over of a line that goes through every number, or of one with nothing to go by.
        "LINEST(D2:D9,C2:D9,TRUE,TRUE)",
        "LINEST({1,2,3},{1,1,1},TRUE,TRUE)",
        "LOGEST({1,2,3},{1,1,1},TRUE,TRUE)",

        // What is left of a payment that is nearly all interest.
        "PPMT(G2:G4,1,12,1000)",

        // Longer than its life before it is used.
        "AMORDEGRC(100,39679,40813,30,1,0.15,1)",

        // Excel has these a day out, or a few.
        "ACCRINT(39508,39691,39569,0.1,1000,4,0,)",
        "ACCRINT(39508,39691,39569,0.1,1000,4,0,FALSE)",
        "ACCRINT(39508,40400,39900,0.1,1000,2,1)",
        "ACCRINT(39508,40400,40300,0.1,1000,4,3)",
        "ACCRINT(39508,39691,39569,0.1,1000,4,0,0)",
        "ACCRINT(39509,39691,39569,0.1,1000,4,0)",
        "ACCRINT(39508,39691,39568,0.1,1000,4,0)",
        "ACCRINT(39508,39691,39570,0.1,1000,4,0)",
        "ACCRINT(39508,39691,39540,0.1,1000,4,0)",
        "ACCRINT(39508,40600,39900,0.1,1000,2,3,FALSE)",

        // The days between payments at the end of a month that ends on February's last, which Excel has several ways.
        "COUPDAYS(45350,46812,4,1)",
        "COUPDAYS(45322,46812,1,1)",
        "COUPDAYS(45322,46812,2,1)",
        "COUPDAYS(45322,46812,4,1)",
        "COUPDAYS(45351,46812,2,1)",
        "COUPDAYS(45351,46812,4,1)",
        "COUPDAYS(45900,46081,4,1)",
        "COUPDAYS(45350,46081,4,1)",
        "COUPDAYS(45535,46081,4,1)",
        "COUPDAYS(36585,36950,2,1)",
        "COUPDAYS(36585,36950,4,1)",
        "COUPDAYS(45716,46812,2,1)",
        "COUPDAYS(45930,46812,4,1)",

        // Where Excel stops looking, with nothing found yet in the third.
        "RATE(12,-100,1200)",
        "IRR({-100,50,50})",
        "XIRR(M1:M5,N1:N5,-0.5)",
        "XIRR({-100,100},{45000,45365})",
        "XIRR({-1,1.0001},{45000,55365})",
        "XIRR({0,-100,110},{45000,45001,45365})",
        "XIRR({-100,110},{45000,45365},)",

        // Day 0 of January 1900.
        "DAYS360(45292,)",

        // One holiday on a day of an ordinary weekend is worked to Excel, whatever days are said to be off.
        "NETWORKDAYS.INTL(45292,45322,11,45304)",
        "NETWORKDAYS.INTL(45292,45322,\"0000001\",45304)",
        "NETWORKDAYS.INTL(45292,45322,2,45297)",
        "MINVERSE({1,2;3,4})",
        "MINVERSE({1,2,3;4,5,6;7,8,10})",

        // SUM of a list of cells that INDIRECT finds is of the first where the formula is no dynamic array.
        "SUM(INDIRECT(\"C\"&{2,3}))",
        "SUM(INDIRECT(\"C\"&{2,3},TRUE))",
        "SUM(INDIRECT(\"C\"&{2,3},))",
        "SUM(INDIRECT({\"C2\",\"C3\"}))",
        "SUM(INDIRECT({\"C2\",\"C3\"},1))",
        "SUM(INDIRECT({\"R2C3\",\"R3C3\"},0))",
        "SUM(INDIRECT({\"R2C3\",\"R3C3\"},FALSE))",
        "SUM(INDIRECT(\"R\"&{2,3}&\"C3\",FALSE))",
        "SUM(INDIRECT(\"C2 :C5\"))",

        // A row that has the formula itself in it, which Excel stops at.
        "INDIRECT(\"R\",FALSE)",

        // A whole column is put in order only as far as there are cells.
        "ROWS(SORT(A:A))",
        "ROWS(HSTACK(A:A,1))",
        "ROWS(TOCOL(A:A))",

        // A name that is a cell's too, which Excel's own window refuses.
        "LET(a1,5,a1)",
        "LET(y,5,f,LAMBDA(x,x+y),y2,6,f(1))",

        // IF makes a blank cell in an array something that is neither blank nor 0.
        "SUM(--ISBLANK(IF({1;1;1;1;1;1;1;1},I2:I9)))",

        // One of the two letters that stand for one is before the two.
        "SORT({\"ß\";\"ss\";\"sz\";\"st\"})",
        "SORT({\"æ\";\"ae\";\"af\";\"ad\"})",

        // As many times #VALUE! as there are values, where the engine has it once.
        "LET(x,C2:C9*1,ROW(x))",
        "LET(x,C2:C9*1,COLUMN(x))",
        "LET(x,C2:C9*1,OFFSET(x,1,0))",
        "MAP(P1:Q1,IF)",

        // A range where AGGREGATE takes one number is an error but in an older array formula, where its first cell is taken.
        "AGGREGATE(14,6,C2:C9,C2:C3)",

        // The error that one end of a range is.
        "COUNTIF(XLOOKUP(\"Cat\",A2:A9,C2:C9):C9,\">5\")",

        // A day and a month where the day comes first, and the sign of another money.
        "NUMBERVALUE(\"1/2\")",
        "NUMBERVALUE(\"1 1/2\")",
        "NUMBERVALUE(\"€5\")",

        // In brackets where Windows has it so, as it does in the United States.
        "USDOLLAR(-1234.567,2)",
        "USDOLLAR(-0.001)",
        "DOLLAR(-1234.567,2)",
        "DOLLAR(-1234.567,-2)",
        "DOLLAR(-0.001)",

        // Letters that are of both cases where case does not count, and a long s.
        "REGEXTEST(\"A\",\"[[:lower:]]\",1)",
        "REGEXTEST(\"ſ\",\"[a-z]\",1)",

        // Excel comes to a stop halfway through a character.
        "REGEXREPLACE(\"😀\",\"\",\"-\")",
        "REGEXREPLACE(\"a😀b\",\"\",\"-\")",

        // Longer than what a file can hold in a cell, which Excel lets pass here alone.
        "LEN(REGEXREPLACE(REPT(\"a\",20000),\"a\",\"bb\"))",
        "LEN(REGEXREPLACE(REPT(\"a\",20000),\"a\",\"bbb\"))"
    ];

    // What is left to Excel: how a cell looks, what machine it is on, several ranges at once, and what its regular
    // expressions have and .NET's have not.
    static readonly HashSet<string> left =
    [
        "CELL(\"format\",A2)",
        "CELL(\"width\",A2)",
        "INFO(\"osversion\")",
        "AREAS((A1,B2))",
        "VALUETOTEXT(LAMBDA(x,x))",
        "REGEXTEST(\"(a(b)c)\",\"\\((?:[^()]|(?R))*\\)\")",
        "REGEXTEST(\"abcabc\",\"(abc)(?1)\")",
        "REGEXTEST(\"α\",\"\\p{Greek}\")",
        "REGEXTEST(\"a\",\"\\p{Greek}\")",
        "REGEXTEST(\"a\",\"\\p{Nosuch}\")",
        "REGEXTEST(\"a\",\"[a-z-[aeiou]]\")",
        "REGEXTEST(\"b\",\"[a-z-[aeiou]]\")",
        "REGEXTEST(\"b]\",\"[a-z-[aeiou]]\")",
        "REGEXTEST(\"ab\",\"(?|(a)|(b))\\1\")",
        "REGEXTEST(\"aa\",\"(?|(a)|(b))\\1\")",
        "REGEXTEST(\"ab\",\"(?U)a\")",
        "REGEXTEST(\"a\",\"[a--b]\")",
        "REGEXTEST(\"a\",\"[a&&b]\")",
        "REGEXTEST(\"a\",\"[a||b]\")",
        "REGEXTEST(\"a\",\"\\p{Letter}\")",
        "REGEXTEST(\"a\",\"\\p{Alphabetic}\")",
        "REGEXTEST(\"a\",\"\\p{IsGreek}\")",
        "REGEXTEST(\"a\",\"\\p{Lowercase_Letter}\")",
        "REGEXTEST(\"a\",\"\\p{Latin}\")",
        "REGEXTEST(\"a\",\"(*FAIL)|a\")",
        "REGEXTEST(\"a\",\"(*ACCEPT)\")",
        "REGEXTEST(\"a\",\"(*LIMIT_MATCH=1)a\")",
        "REGEXTEST(\"a\",\"(*nosuch)a\")",
        "REGEXTEST(\"😀\",\"\\p{So}\")",
        "REGEXTEST(\"😀\",\"^\\P{L}$\")"
    ];

    // And written as an older Excel has it, which no Excel that knows these functions writes in a cell.
    static readonly HashSet<string> knownPlain =
    [
        "MAP(P1:R1,LAMBDA(x,ROW(x)))",
        "BYROW(P1:R3,LAMBDA(r,ROW(r)))",
        "LAMBDA(x,ROW(x))(C5)",
        "SUM(--ISBLANK(TAKE(I2:I9,8)))"
    ];

    [Test]
    [Arguments("Arrays", 15)]
    [Arguments("Lambdas", 15)]
    [Arguments("TextOrder", 15)]
    [Arguments("Maths", 14)]
    [Arguments("Engineering", 13)]
    [Arguments("Units", 14)]
    [Arguments("Statistics", 12)]
    [Arguments("Distributions", 12)]
    [Arguments("Finance", 11)]
    [Arguments("Securities", 11)]
    [Arguments("Rates", 7)]
    [Arguments("Dates", 13)]
    [Arguments("Texts", 14)]
    [Arguments("Patterns", 14)]
    [Arguments("Workbook", 14)]
    [Arguments("Databases", 14)]
    [Arguments("Empties", 12)]
    public async Task EveryFormula_IsWhatExcelGives(string file, int digits)
    {
        var cells = await File.ReadAllLinesAsync(directory + "/Cells.txt");
        if (File.Exists($"{directory}/{file}Cells.txt"))
        {
            cells = [.. cells, .. await File.ReadAllLinesAsync($"{directory}/{file}Cells.txt")];
        }

        var wrong = new List<string>();
        var asked = 0;
        foreach (var line in await File.ReadAllLinesAsync($"{directory}/{file}.txt"))
        {
            var parts = line.Split('\t');
            for (var way = 0; way < 3; way++)
            {
                if (parts.Length <= way + 1 ||
                    parts[way + 1].Length == 0 ||
                    known.Contains(parts[0]) ||
                    (way == 0 && knownPlain.Contains(parts[0])))
                {
                    continue;
                }

                asked++;
                var (answer, filled) = Answer(cells, parts[0], way);
                if (left.Contains(parts[0]))
                {
                    if (answer != "unsupported")
                    {
                        wrong.Add($"{ways[way]} {parts[0]}: left to Excel but was {answer}");
                    }

                    continue;
                }

                if (!IsSame(parts[way + 1], answer, digits))
                {
                    wrong.Add($"{ways[way]} {parts[0]}: {parts[way + 1]} but was {answer}");
                }
                else if (way == 2 &&
                         parts.Length > 4 &&
                         !IsSame(parts[4], filled, digits))
                {
                    wrong.Add($"filled {parts[0]}: {parts[4]} but was {filled}");
                }
            }
        }

        await Assert.That(asked).IsGreaterThan(50);
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Prepend($"{wrong.Count} of {asked}")));
        }
    }

    static readonly string[] ways = ["plain", "array", "typed"];

    // A number on its own or in a text, as a complex number has two.
    static readonly Regex number = new(@"(?<![A-Za-z\d.])-?\d+(\.\d+)?(E[+-]?\d+)?(?![A-Z:])");

    // The same but for numbers that part after so many digits. In a text a number has to be written alike too, with an
    // E or without, and one short enough to be written whole has to be the very same: $5 is not $5.00.
    static bool IsSame(string expected, string answer, int digits)
    {
        if (expected == answer)
        {
            return true;
        }

        var isText = expected.Contains('"');
        var left = number.Matches(expected);
        var right = number.Matches(answer);
        return left.Count == right.Count &&
               number.Replace(expected, "0") == number.Replace(answer, "0") &&
               left.Zip(right).All(
                   pair =>
                   {
                       var (was, now) = (pair.First.Value, pair.Second.Value);
                       if (isText &&
                           (was.Contains('E') != now.Contains('E') ||
                            (was != now && was.Count(char.IsAsciiDigit) < 10)))
                       {
                           return false;
                       }

                       var first = double.Parse(was, CultureInfo.InvariantCulture);
                       var second = double.Parse(now, CultureInfo.InvariantCulture);
                       return Math.Abs(first - second) <= Math.Max(Math.Abs(first) * Math.Pow(10, -digits), 1e-15);
                   });
    }

    static (string Answer, string Filled) Answer(string[] cells, string formula, int way)
    {
        var book = new FormulaWorkbook(new(2026, 11, 10, 15, 30, 0));
        var sheet = book.AddSheet("Sheet1");
        foreach (var line in cells)
        {
            var parts = line.Split('\t');
            var place = CellReference.ParseRange(parts[0])!.Value;
            var cell = sheet.Add(place.FirstRow, place.FirstColumn);
            if (parts[1].StartsWith('='))
            {
                cell.Formula = parts[1][1..];
            }
            else
            {
                cell.Value = Value(parts[1]);
            }
        }

        // A parameter a LAMBDA can do without is typed in brackets, and a file has it with a prefix.
        var asked = sheet.Add(50, 27);
        asked.Formula = Regex.Replace(formula, @"(?<=[(,])\[(\w+)\]", "_xlop.$1");
        if (way > 0)
        {
            asked.ArrayRange = CellReference.ParseRange("AA50");
            asked.Dynamic = way == 2;
        }

        book.Recalculate();
        if (asked.Unsupported)
        {
            return ("unsupported", "");
        }

        if (way < 2)
        {
            return (Show(asked.Value), "");
        }

        var block = asked.ArrayRange!.Value;
        var values = Enumerable.Range(block.FirstRow, block.RowCount)
            .SelectMany(_ => Enumerable.Range(block.FirstColumn, block.ColumnCount).Select(column => Show(sheet.Find(_, column)!.Value)));
        return (
            Show(asked.Value),
            $"{CellReference.Format(block.FirstColumn, block.FirstRow)}:{CellReference.Format(block.LastColumn, block.LastRow)} {string.Join(' ', values)}");
    }

    static FormulaValue Value(string text) =>
        text switch
        {
            "TRUE" => FormulaValue.True,
            "FALSE" => FormulaValue.False,
            ['\'', .. var rest] => FormulaValue.FromText(rest),
            _ when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) => FormulaValue.FromNumber(number),
            _ => FormulaValue.FromText(text)
        };

    static string Show(FormulaValue value) =>
        value.IsNumber ? value.Number.ToString("R", CultureInfo.InvariantCulture) :
        value.IsText ? $"\"{value.Text.Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t")}\"" :
        value.ToString();
}
