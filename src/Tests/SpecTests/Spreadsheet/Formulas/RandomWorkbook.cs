/// <summary>
/// A sheet of formulas made at random, the same for the same seed: columns of numbers, keys and odds and
/// ends, and columns of a formula filled down that reads them and each other over ranges that grow, shrink,
/// slide and stay, with array formulas, OFFSET and INDIRECT among them. It is for finding where two ways of
/// working a workbook out part, not for knowing what the values should be.
/// </summary>
sealed class RandomWorkbook
{
    // Of a range and a number that says how much of it.
    static readonly string[] parts = ["PERCENTILE", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.EXC", "TRIMMEAN"];

    // Of the numbers of two ranges in pairs.
    static readonly string[] pairs = ["CORREL", "SLOPE", "INTERCEPT", "RSQ", "STEYX", "COVARIANCE.P", "COVARIANCE.S"];

    static readonly string[] summaries =
    [
        "SUM", "SUM", "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "PRODUCT", "SUMSQ", "STDEV", "VAR.P",
        "MEDIAN", "MODE"
    ];

    static readonly string[] comparisons = ["", "", "", "=", "<>", "<", ">", "<=", ">="];

    static readonly string[] operators = ["=", "<>", "<", ">", "<=", ">="];

    static readonly string[] literals =
    [
        "\"\"", "\"=\"", "\"<>\"", "\"k*\"", "\"<>k*\"", "\"?3\"", "5", "\"<>5\"", "\"TRUE\"", "\"<k3\"", "\"#N/A\"", "\">=0.3\"", "0.3",
        "\"k3*\"", "\"*K3\"", "\"*abc*\"", "\"~~*\"", "\"*?/2024\""
    ];

    static readonly string[] oddments = ["5", " 5 ", "", "5%", "é", "É", "e\u0301", "k3", "K3", "abc", "1/2/2024", "~", "0.3"];

    readonly Random random;
    readonly FormulaSheet sheet;
    readonly int rows;
    readonly int columns;

    // Whether a formula may read any column's rows above it, or any row of the columns before it: either
    // way none can read itself, unless it may read anything at all.
    readonly bool downward;
    readonly bool cycles;
    readonly bool ordered;
    readonly bool each;
    readonly bool together;

    RandomWorkbook(FormulaWorkbook book, int seed, RandomWorkbookKind kind)
    {
        ordered = kind == RandomWorkbookKind.Ordered;
        each = kind == RandomWorkbookKind.Each;
        together = kind == RandomWorkbookKind.Together;
        random = new(seed);
        cycles = kind == RandomWorkbookKind.Circular || ((each || together) && random.Next(6) == 0);
        sheet = book.AddSheet("Sheet1");
        // Those together are slow over many rows, where nothing is remembered.
        rows = together ? 60 + random.Next(70)
            : ordered || each ? 80 + random.Next(200)
            : 10 + random.Next(random.Next(4) == 0 ? 400 : 120);
        columns = 5 + random.Next(6);
        downward = !ordered && !each && !together && random.Next(3) == 0;
        book.AddName(-1, "Rates", $"Sheet1!$A$1:$A${rows}");
    }

    /// <summary>Fills a workbook that has no sheet yet.</summary>
    public static void Fill(FormulaWorkbook book, int seed, RandomWorkbookKind kind) =>
        new RandomWorkbook(book, seed, kind).Fill();

    /// <summary>What every cell of a sheet holds, a line each.</summary>
    public static string Describe(FormulaSheet sheet)
    {
        var text = new StringBuilder();
        foreach (var cell in sheet.Cells.OrderBy(_ => _.Row).ThenBy(_ => _.Column))
        {
            var value = cell.Value.IsNumber ? cell.Value.Number.ToString("R", CultureInfo.InvariantCulture) : cell.Value.ToString();
            text.Append(CultureInfo.InvariantCulture, $"{CellReference.Format(cell.Column, cell.Row)} {value}");
            if (cell.HasFormula)
            {
                text.Append(CultureInfo.InvariantCulture, $"   ={cell.Formula}");
            }

            text.Append('\n');
        }

        return text.ToString();
    }

    void Fill()
    {
        for (var column = 1; column <= columns; column++)
        {
            if (column <= 2 ||
                random.Next(4) == 0)
            {
                FillConstants(column);
            }
            else if (!downward && random.Next(12) == 0)
            {
                FillArray(column);
            }
            else
            {
                FillFormulas(column);
            }
        }

        for (var hidden = random.Next(6); hidden > 0; hidden--)
        {
            sheet.HiddenRows.Add(1 + random.Next(rows));
        }
    }

    void FillConstants(int column)
    {
        var flavour = random.Next(9);
        var errors = random.Next(5) == 0;
        var gaps = random.Next(3) == 0;
        for (var row = 1; row <= rows; row++)
        {
            if (gaps &&
                random.Next(4) == 0)
            {
                continue;
            }

            var cell = sheet.Add(row, column);
            cell.Value = Constant(flavour, row);
            if (errors &&
                random.Next(40) == 0)
            {
                cell.Value = FormulaValue.FromError((FormulaError) random.Next(7));
            }

            cell.Cached = cell.Value;
        }
    }

    FormulaValue Constant(int flavour, int row)
    {
        switch (flavour)
        {
            case 0:
                return FormulaValue.FromNumber(random.Next(-5, 11));
            case 1:
                return FormulaValue.FromNumber(random.Next(-20, 100) / 10d);
            case 2:
                return FormulaValue.FromText((random.Next(2) == 0 ? "k" : "K") + random.Next(9));
            case 3:
                return FormulaValue.FromNumber(row / 3);
            case 4:
                // Numbers that are the same to fifteen digits and not to the last bit, and that cancel.
                double[] close = [0.3, 0.1 + 0.2, 1 / 3d, 1e15, 1e15 + 0.125, -1e15, 4.35 * 100, 435, 1e-12, 0, -0d, 1e200, -0.3];
                return FormulaValue.FromNumber(close[random.Next(close.Length)]);
            case 5:
                return FormulaValue.FromNumber(random.Next(1000));
            case 6:
                // Amounts of money, which come to something else added up in another order.
                return FormulaValue.FromNumber(random.Next(-20_000, 100_000) / 100d);
            case 7:
                // Days, some with a time of day.
                return FormulaValue.FromNumber(46_000 + random.Next(90) + (random.Next(4) == 0 ? random.Next(1440) / 1440d : 0));
            default:
                return random.Next(4) switch
                {
                    0 => FormulaValue.FromText(oddments[random.Next(oddments.Length)]),
                    1 => FormulaValue.FromBoolean(random.Next(2) == 0),
                    2 => FormulaValue.FromNumber(random.Next(8)),
                    _ => FormulaValue.FromText("k" + random.Next(5))
                };
        }
    }

    // An array formula over some of the rows, with constants beneath it.
    void FillArray(int column)
    {
        var last = 2 + random.Next(rows - 2);
        var master = sheet.Add(1, column);
        master.Formula = $"{Name(1 + random.Next(column - 1))}1:{Name(1 + random.Next(column - 1))}{last}*2";
        master.ArrayRange = new SheetRange(1, column, last, column);
        for (var row = last + 1; row <= rows; row++)
        {
            sheet.Add(row, column).Value = FormulaValue.FromNumber(random.Next(20));
        }
    }

    void FillFormulas(int column)
    {
        // Array formulas of one cell, one below the other, and some that are only written as one.
        var arrays = random.Next(8) == 0;
        var formula = ordered || (random.Next(4) == 0 && (cycles || !downward))
            ? Ordered(column)
            : Formula(column);
        if (random.Next(ordered ? 24 : 8) == 0)
        {
            arrays = true;
            formula = Array(column);
        }

        if (each)
        {
            arrays = random.Next(2) == 0;
            formula = Each(column, arrays);
        }

        if (together)
        {
            arrays = random.Next(2) == 0;
            formula = Together(column, arrays);
        }

        for (var row = 1; row <= rows; row++)
        {
            var chance = random.Next(30);
            if (chance == 0)
            {
                continue;
            }

            var cell = sheet.Add(row, column);
            cell.Cached = FormulaValue.FromNumber(random.Next(100));
            cell.Value = cell.Cached;
            if (chance == 1 ||
                formula(row) is not { } text)
            {
                continue;
            }

            cell.Formula = text;
            if (arrays)
            {
                cell.ArrayRange = new SheetRange(row, column, row, column);
            }
        }
    }

    // A formula to be filled down a column: its text in a row, null where it would read a row there is none of.
    Func<int, string?> Formula(int column)
    {
        var range = Range(column);
        var second = range.Beside(Read(column), OtherShape());
        var third = range.Beside(Read(column), null);
        var value = Value(column);
        var other = Value(column);
        var criterion = Criterion(value);
        var otherCriterion = Criterion(other);
        var kind = random.Next(40);
        var number = random.Next(1, 12);
        var summary = summaries[random.Next(summaries.Length)];
        var otherSummary = summaries[random.Next(summaries.Length)];
        var comparison = operators[random.Next(operators.Length)];
        var otherComparison = operators[random.Next(operators.Length)];
        var hidden = random.Next(2) * 100;
        var name = Name(Read(column));
        var exact = random.Next(3) == 0 ? "TRUE" : "FALSE";
        var mode = random.Next(-1, 3);
        var search = random.Next(2) == 0 ? 1 : -1;
        string? Of(int row)
        {
            if (range.At(row) is not { } cells ||
                second.At(row) is not { } beside ||
                third.At(row) is not { } further)
            {
                return null;
            }

            var one = value(row);
            var two = other(row);
            return kind switch
            {
                < 8 => $"{summary}({cells})",
                8 => $"{summary}({cells},{one})",
                9 => $"{summary}({one},{cells})",
                10 => $"{summary}({cells},{beside})",
                11 => $"{one}-{summary}({cells})",
                12 => $"{summary}({cells})+{otherSummary}({beside})",
                13 => $"SUBTOTAL({number + hidden},{cells})",
                14 => $"COUNTIF({cells},{criterion(row)})",
                15 => $"COUNTIF({cells},{criterion(row)})+{one}",
                16 => $"SUMIF({cells},{criterion(row)},{beside})",
                17 => $"AVERAGEIF({cells},{criterion(row)},{beside})",
                18 => $"SUMIFS({further},{cells},{criterion(row)},{beside},{otherCriterion(row)})",
                19 => $"COUNTIFS({cells},{criterion(row)},{beside},{otherCriterion(row)})",
                20 => $"{(number % 2 == 0 ? "MINIFS" : "MAXIFS")}({beside},{cells},{criterion(row)})",
                21 => $"AVERAGEIFS({beside},{cells},{criterion(row)})",
                22 => $"VLOOKUP({one},{cells},{range.Width},{exact})",
                23 => $"MATCH({one},{cells},{number % 3 - 1})",
                24 => $"IFERROR(INDEX({beside},MATCH({one},{cells},0)),0)",
                25 => $"XLOOKUP({one},{cells},{beside},\"none\",{mode},{search})",
                26 => $"{(number % 2 == 0 ? "RANK" : "RANK.AVG")}({one},{cells},{number % 3 / 2})",
                27 => $"{(number % 2 == 0 ? "LARGE" : "SMALL")}({cells},{number})",
                28 => $"SUMPRODUCT(({cells}{comparison}{one})*{beside})",
                29 => $"SUMPRODUCT({cells},{beside})",
                30 => $"SUMPRODUCT(--({cells}{comparison}{one}),{beside})",
                31 => $"SUMPRODUCT(({cells}{comparison}{one})*({beside}{otherComparison}{two})*{further})",
                32 => number switch
                {
                    // Every cell against every other, in every row: slow over many.
                    1 when rows < 100 => $"SUMPRODUCT(1/COUNTIF({cells},{cells}&\"\"))",
                    2 => $"SUMPRODUCT(({cells}+{one})^2/{number})",
                    3 => $"SUMPRODUCT(-{cells}%,{beside}-{one})",
                    4 => $"SUMPRODUCT(({cells}<>\"\")*1)",
                    5 => $"SUMPRODUCT(({cells}={beside})*{further})",
                    6 => $"SUM(Rates)+{one}",
                    7 => $"SUMPRODUCT(Rates*{number})",
                    _ => $"SUMPRODUCT({cells})"
                },
                33 => number switch
                {
                    < 4 => $"SUM(OFFSET({name}$1,0,0,{Reach(row)},1))",
                    < 7 => $"SUM(INDIRECT(\"{name}1:{name}\"&{Reach(row)}))",
                    < 9 => $"COUNTIF(OFFSET({name}$1,0,0,{Reach(row)},1),{criterion(row)})",
                    < 11 => $"MATCH({one},INDIRECT(\"{name}1:{name}{Reach(row)}\"),0)",
                    _ => $"NOSUCH({one})"
                },
                34 => number switch
                {
                    < 3 => $"{one}+{two}",
                    < 5 => $"{one}*2",
                    < 7 => $"IF({one}>3,{two},\"\")",
                    < 8 => $"{one}&\"\"",
                    < 9 => $"1/{one}",
                    < 10 => $"{one}={two}",
                    _ => $"{one}/3-{two}"
                },
                35 => $"{parts[number % parts.Length]}({cells},{number}/{(number % 2 == 0 ? 12 : 4)})",
                36 => $"{(number % 2 == 0 ? "PERCENTRANK" : "PERCENTRANK.EXC")}({cells},{one})",
                37 => $"{(number % 2 == 0 ? "FORECAST" : "FORECAST.LINEAR")}({two},{cells},{beside})",
                38 => $"{pairs[number % pairs.Length]}({cells},{beside})",
                _ => $"SUM({cells})/COUNT({cells})-AVERAGE({cells})"
            };
        }

        return Of;
    }

    // A formula to be filled down a column that looks for the rows where a column is over or under what is in
    // its own row, mostly in the same rows whichever row reads them, or in the rows down to its own, and mostly
    // in that very column.
    Func<int, string?> Ordered(int column)
    {
        var first = Read(column);
        var width = random.Next(12) == 0 && first < column - 1 ? 2 : 1;
        var most = cycles ? columns : column - 1;
        var shape = random.Next(6) switch
        {
            0 => Shape(),
            1 => RandomRangeShape.Running,
            _ => RandomRangeShape.Fixed
        };
        var range = new RandomRange(first, width, most, shape, rows, 1 + random.Next(12), false);
        var second = random.Next(5) == 0 ? range : range.Beside(Read(column), OtherShape());
        var third = range.Beside(Read(column), null);
        var beneath = random.Next(3) == 0 ? "+0.1" : "";
        var value = random.Next(4) == 0 ? Value(column) : _ => $"{Name(first)}{_}{beneath}";
        var other = Value(column);
        var table = Table(column, shape);
        var kind = random.Next(41);
        var number = random.Next(1, 12);
        var order = operators[random.Next(2, operators.Length)];
        var otherOrder = operators[random.Next(2, operators.Length)];
        var comparison = operators[random.Next(operators.Length)];
        string? Of(int row)
        {
            if (range.At(row) is not { } cells ||
                second.At(row) is not { } beside ||
                third.At(row) is not { } further ||
                table(row) is not var (under, heads, head))
            {
                return null;
            }

            var one = value(row);
            var two = other(row);
            return kind switch
            {
                0 => $"SUMPRODUCT(({cells}{order}{one})*1)",
                1 => $"SUMPRODUCT(--({one}{order}{cells}))+1",
                2 => $"SUMPRODUCT(({cells}{order}{one})*{beside})",
                3 => $"SUMPRODUCT(--({cells}{order}{one}),{beside})",
                4 => $"SUMPRODUCT(({cells}{order}{one})*({beside}{comparison}{two})*{further})",
                5 => $"SUMPRODUCT(({beside}={two})*({cells}{order}{one}))+1",
                6 => $"SUMPRODUCT(({cells}{order}{one})*({beside}{otherOrder}{two}))",
                7 => $"SUMPRODUCT(({cells}{order}{one})*({cells}{otherOrder}{two})*{beside})",
                // Slow over many rows, where nothing is remembered.
                8 when rows < 150 => $"SUMPRODUCT(({cells}{order}{one})/COUNTIF({cells},{cells}{(number % 2 == 0 ? "&\"\"" : "")}))+1",
                9 => $"SUMPRODUCT(-({cells}{order}{one}),{beside}*{number}%,{further})",
                10 => $"SUMPRODUCT(({cells}{order}{one})+0,({beside}<>{number})*{further})",
                11 => $"SUMPRODUCT(({cells}{order}{one})*({beside}-{two}))",
                12 => $"SUMIF({cells},\"{order}\"&{one},{beside})",
                13 => $"SUMIF({cells},\"{order}\"&{one})",
                14 => $"AVERAGEIF({cells},\"{order}\"&{one},{beside})",
                15 => $"COUNTIF({cells},\"{order}\"&{one})",
                16 => $"SUMIFS({further},{cells},\"{order}\"&{one},{beside},{two})",
                17 => $"SUMIFS({further},{cells},\"{order}\"&{one},{beside},\"{otherOrder}\"&{two})",
                18 => $"SUMIFS({further},{cells},\"{order}\"&{one},{cells},\"{otherOrder}\"&{two})",
                19 => $"COUNTIFS({cells},\"{order}\"&{one},{beside},\"{comparison}\"&{two})",
                20 => $"COUNTIFS({cells},\"{order}\"&{one},{beside},\"{otherOrder}\"&{two},{further},\"<>\")",
                21 => $"AVERAGEIFS({further},{cells},\"{order}\"&{one},{beside},{two})",
                22 => $"{(number % 2 == 0 ? "MINIFS" : "MAXIFS")}({further},{cells},\"{order}\"&{one},{beside},\"{otherOrder}\"&{two})",
                23 => $"{(number % 2 == 0 ? "MINIFS" : "MAXIFS")}({further},{cells},\">\"&{one}-{number},{cells},\"<=\"&{one})",
                24 => $"SUMIFS({further},{cells},\">\"&{one}-{number},{cells},\"<=\"&{one})",
                25 => $"AVERAGEIFS({further},{cells},\"{order}\"&{one},{beside},\"{otherOrder}\"&{two},{further},\"<\"&{one}+{number})",
                26 => $"COUNTIFS({cells},\"{order}\"&{one},{beside},\"{otherOrder}\"&{two},{further},\">\"&{one}-{number})",
                27 => $"{(number % 2 == 0 ? "MINIFS" : "MAXIFS")}({cells},{cells},\"{order}\"&{one},{beside},\"{otherOrder}\"&{two},{further},\"<\"&{one}+{number})",
                28 => $"SUMPRODUCT(({cells}{order}{one})*{beside}*{two})",
                29 => $"SUMPRODUCT(({cells}{order}{one})*{two}*-{beside}*{number})",
                30 => $"SUMPRODUCT(({cells}={one})*{two},{beside},{further})+1",
                31 => $"SUMPRODUCT(({cells}{order}{one})*({two}+{number}))",
                32 => $"SUMPRODUCT({cells}*{two}*({beside}{comparison}{number})*{further})",
                33 => $"SUMPRODUCT(({cells}={one})*({heads}={head})*{under})",
                34 => $"SUMPRODUCT(({cells}{order}{one})*({heads}{comparison}{head})*{under})",
                35 => $"SUMPRODUCT(({cells}{(number % 2 == 0 ? "=" : order)}{one})*{under})",
                36 => $"SUMPRODUCT(({cells}{order}{one})*({heads}={head}),{under})",
                37 => $"SUMPRODUCT(({cells}={one})*({beside}{comparison}{two})*{under}*{heads}*{two})",
                38 => $"SUMPRODUCT(({cells}={one})*({heads}{otherOrder}{head})*({under}{comparison}{number})*{further}/{number})",
                _ => $"{(number % 2 == 0 ? "MINIFS" : "MAXIFS")}({further},{cells},\"{order}\"&{one},{beside},\"{comparison}\"&{number})"
            };
        }

        return Of;
    }

    // A table of a few columns to be read beside a range: its cells in a row, the ones that stand above it, or
    // somewhere else in its columns, and one of those.
    Func<int, (string Under, string Heads, string Head)?> Table(int column, RandomRangeShape shape)
    {
        var most = cycles ? columns : column - 1;
        var width = 1 + random.Next(Math.Min(5, most));
        var from = 1 + random.Next(most - width + 1);
        var under = new RandomRange(from, width, most, shape, rows, 1 + random.Next(12), false);
        var head = 1 + random.Next(random.Next(2) == 0 ? 1 : 10);
        var along = random.Next(3);
        return _ => under.At(_) is { } cells
            ? (cells, $"{Name(from)}${head}:{Name(from + width - 1)}${head}", $"{Name(from + (_ * along + head) % width)}${head}")
            : null;
    }

    // An array formula to be filled down a column that picks rows by what is in its own.
    Func<int, string?> Array(int column)
    {
        var range = Range(column);
        var second = range.Beside(Read(column), OtherShape());
        var third = range.Beside(Read(column), null);
        var value = Value(column);
        var other = Value(column);
        var comparison = comparisons[3 + random.Next(comparisons.Length - 3)];
        var otherComparison = random.Next(2) == 0 ? "=" : operators[random.Next(operators.Length)];
        string[] functions = ["SUM", "MAX", "MIN", "AVERAGE", "COUNT", "MEDIAN", "STDEV", "SUMSQ"];
        var function = functions[random.Next(functions.Length)];
        var kind = random.Next(20);
        var number = random.Next(1, 5);
        var search = random.Next(2) == 0 ? 1 : -1;
        var table = Table(column, RandomRangeShape.Fixed);
        string? Of(int row)
        {
            if (range.At(row) is not { } cells ||
                second.At(row) is not { } beside ||
                third.At(row) is not { } further ||
                table(row) is not var (under, heads, head))
            {
                return null;
            }

            var one = value(row);
            var two = other(row);
            return kind switch
            {
                < 3 => $"{function}(IF({cells}{comparison}{one},{beside}))",
                3 => $"{function}(IF(({cells}{comparison}{one})*({beside}{otherComparison}{two}),{further}))",
                4 => $"{function}(IF({cells}={one},IF({beside}{otherComparison}{two},{further},\"\"),\"\"))",
                5 => $"{function}(IF({cells}{comparison}{one},{beside},0))",
                6 => $"SUM(IF({cells}{comparison}{one},1,0))",
                7 => $"IFERROR(LARGE(IF({cells}{comparison}{one},{beside}),{number}),0)",
                8 => $"{function}(({cells}{comparison}{one})*{beside})",
                9 => $"{function}(({cells}={one})*({beside}{otherComparison}{two})*{further})",
                10 => $"IFERROR(MATCH(1,({cells}={one})*({beside}{otherComparison}{two}),0),0)",
                11 => $"IFERROR(MATCH(TRUE,{cells}{comparison}{one},0),0)",
                12 => $"IFERROR(INDEX({further},MATCH({one}&{two},{cells}&{beside},0)),0)",
                13 => $"XLOOKUP(1,({cells}={one})*({beside}{otherComparison}{two}),{further},\"none\",0,{search})",
                14 => $"XLOOKUP({one}&{two},{cells}&{beside},{further},\"none\",{number % 2},{search})",
                15 => $"{function}((A$1:A${rows}{comparison}{one})*({heads}{otherComparison}{head})*{under})",
                16 => $"{function}((A$1:A${rows}={one})*{under})",
                // Cut short, or texts of texts of texts come to more than there is memory for.
                17 => $"RIGHT(TEXTJOIN(\",\",{(number > 1 ? "TRUE" : "FALSE")},IF({cells}{comparison}{one},{beside},\"\")),40)",
                18 => $"{function}(IF(({cells}>{one}-{number})*({cells}<={one}),{beside}))",
                _ => $"{function}(IF({cells}{comparison}{one},{beside}*{further}))"
            };
        }

        return Of;
    }

    // A formula to be filled down a column that gives a function a range where it takes one value.
    Func<int, string?> Each(int column, bool arrays)
    {
        var shape = random.Next(5) switch
        {
            0 => Shape(),
            1 => RandomRangeShape.Running,
            _ => RandomRangeShape.Fixed
        };
        var most = cycles ? columns : column - 1;
        var first = Read(column);
        var range = new RandomRange(first, random.Next(12) == 0 && first < most ? 2 : 1, most, shape, rows, 1 + random.Next(12), false);
        var second = range.Beside(Read(column), OtherShape());
        var third = range.Beside(Read(column), null);
        var value = random.Next(3) > 0 ? _ => $"{Name(first)}{_}" : Value(column);
        var other = Value(column);
        var worked = Worked();
        var otherWorked = Worked();
        var isLogical = operators[random.Next(operators.Length)];
        var comparison = random.Next(3) > 0 ? "=" : isLogical;
        string[] functions = ["SUM", "MAX", "MIN", "AVERAGE", "COUNT", "MEDIAN"];
        var function = functions[random.Next(functions.Length)];
        var kind = random.Next(arrays ? 22 : 15);
        var number = random.Next(1, 6);
        var mode = random.Next(-1, 2);
        var search = random.Next(2) == 0 ? 1 : -1;
        string? Of(int row)
        {
            if (range.At(row) is not { } cells ||
                second.At(row) is not { } beside ||
                third.At(row) is not { } further)
            {
                return null;
            }

            var one = value(row);
            var two = other(row);
            var made = worked(cells, beside);
            var same = worked(one, two);
            return kind switch
            {
                < 3 => $"SUMPRODUCT(({made}{comparison}{same})*{further})",
                3 => $"SUMPRODUCT(--({made}{comparison}{same}))",
                4 => $"SUMPRODUCT(({made}={same})*({otherWorked(beside, cells)}={otherWorked(two, one)})*{further})",
                5 => $"SUMPRODUCT({made})",
                6 => $"SUMPRODUCT({made},{further})",
                7 => $"SUMPRODUCT(({made}{comparison}{number})*({beside}{isLogical}{two}))",
                8 => $"SUMPRODUCT(--ISNUMBER(SEARCH({two},{cells})),{further})",
                9 => $"IFERROR(LOOKUP(2,1/(({made}={same})*({beside}{isLogical}{two})),{further}),\"none\")",
                10 => $"IFERROR(LOOKUP({one},{cells},{beside}),\"none\")",
                11 => $"SUM({(number % 2 == 0 ? "COUNTIFS(" : $"SUMIFS({further},")}{cells},{{\"k1\",\"k2\",3}},{beside},{two}))",
                12 => $"IFERROR(XMATCH({one},{cells},{mode},{search}),0)",
                13 => $"COUNTIFS({cells},\"{isLogical}\"&{one},{beside},\"<>\"&{two})",
                14 => $"SUMPRODUCT(({made}{comparison}{same})*{further}*{two})",
                15 => $"{function}(IF({made}{comparison}{same},{further}))",
                16 => $"{function}(({made}={same})*{further})",
                17 => $"IFERROR(MATCH({same},{made},0),0)",
                18 => $"IFERROR(MATCH(1,({made}={same})*({beside}{isLogical}{two}),0),0)",
                19 => $"IFERROR(SMALL(IF({made}={same},ROW({cells})),{number}),0)",
                20 => $"IFERROR(INDEX(UNIQUE({cells}),{number}),0)",
                _ => $"IFERROR({function}(FREQUENCY({cells},{beside})),0)"
            };
        }

        return Of;
    }

    // A formula to be filled down a column that works a range together with what is in its own row, looks in a table
    // of several columns, or counts how many different values there are.
    Func<int, string?> Together(int column, bool arrays)
    {
        var shape = random.Next(3) == 0 ? RandomRangeShape.Fixed : random.Next(3) == 0 ? Shape() : RandomRangeShape.Running;
        var most = cycles ? columns : column - 1;
        var first = Read(column);
        var range = new RandomRange(first, 1, most, shape, rows, 1 + random.Next(12), false);
        var second = random.Next(4) == 0 ? range : range.Beside(Read(column), OtherShape());
        var third = range.Beside(Read(column), null);
        var width = 2 + random.Next(2);
        var table = new RandomRange(1 + random.Next(Math.Max(1, most - width + 1)), Math.Min(width, most), most, shape, rows, 1 + random.Next(12), false);
        var otherTable = table.Beside(1 + random.Next(Math.Max(1, most - width + 1)), null);
        var value = random.Next(4) > 0 ? _ => $"{Name(first)}{_}" : Value(column);
        var other = Value(column);
        var criterion = Criterion(value);
        var otherCriterion = Criterion(other);
        var comparison = random.Next(2) == 0 ? "=" : operators[random.Next(operators.Length)];
        var order = operators[random.Next(2, operators.Length)];
        var otherOrder = operators[random.Next(2, operators.Length)];
        string[] functions = ["SUM", "MAX", "MIN", "AVERAGE", "COUNT", "MEDIAN", "STDEV", "MODE", "SUMSQ"];
        var function = functions[random.Next(functions.Length)];
        string[] spreads = ["STDEV", "VAR", "STDEV.P", "VAR.P", "MODE", "MEDIAN"];
        var spread = spreads[random.Next(spreads.Length)];
        var spreadShape = new RandomRange(first, random.Next(6) == 0 && first < most ? 2 : 1, most, Shape(), rows, 1 + random.Next(30), false);
        var held = Held();
        var number = random.Next(1, 6);
        var made = Made(number);
        var kind = random.Next(arrays ? 34 : 22);
        string? Of(int row)
        {
            if (range.At(row) is not { } cells ||
                second.At(row) is not { } beside ||
                third.At(row) is not { } further ||
                table.At(row) is not { } under ||
                otherTable.At(row) is not { } values ||
                spreadShape.At(row) is not { } all)
            {
                return null;
            }

            var one = value(row);
            var two = other(row);
            var from = $"ROW({cells})-ROW(INDEX({cells},1))+1";
            return kind switch
            {
                < 2 => $"{spread}({all})",
                2 => $"SUBTOTAL({(number % 2 == 0 ? 7 : 10)},{all})",
                3 => $"SUMIF({under},{criterion(row)},{values})",
                4 => $"COUNTIFS({under},{criterion(row)},{values},{otherCriterion(row)})",
                5 => $"SUMIFS({values},{under},{criterion(row)})",
                6 => $"SUMPRODUCT(({under}{comparison}{one})*{further})",
                7 => $"SUMPRODUCT(({under}{comparison}{one})*({values}{otherOrder}{two}))",
                8 => $"SUMPRODUCT(({cells}{order}{one})*{under})",
                9 => $"SUMPRODUCT(({cells}{order}{one})*({beside}{otherOrder}{two})*{under})",
                10 => $"SUMPRODUCT(--({made(cells, one)}<{number}),{further})",
                11 => $"SUMPRODUCT({made(cells, one)}*{further})",
                12 => $"SUMPRODUCT(--{held(cells, one)},{further})",
                13 => $"SUMPRODUCT({held(cells, one)}*({beside}{comparison}{two})*{further})",
                14 => $"SUMPRODUCT(--NOT({held(cells, one)}))",
                15 => $"SUMPRODUCT(({cells}<>\"\")/COUNTIF({cells},{cells}&\"\"))",
                16 => $"SUMPRODUCT(({cells}{comparison}{one})/COUNTIFS({cells},{cells},{beside},{beside}))",
                17 => $"SUMPRODUCT(--(FREQUENCY({cells},{(number % 2 == 0 ? cells : beside)})>0))",
                18 => $"SUM(IF(FREQUENCY({cells},{(number % 2 == 0 ? cells : beside)})>0,1))",
                19 => $"SUMPRODUCT(--(FREQUENCY(MATCH({cells},{cells},0),{from})>0))",
                20 => $"SUMPRODUCT(--(MATCH({cells},{(number % 2 == 0 ? cells : beside)},0)={from}))",
                21 => $"COUNTA(UNIQUE({(number % 2 == 0 ? cells : under)}))",
                22 => $"{function}(IF({made(cells, one)}<{number},{further}))",
                23 => $"{function}(IF({held(cells, one)},{further},0))",
                24 => $"{function}(IF({made(cells, one)}{order}{number},IF({beside}<>\"\",{made(further, two)})))",
                25 => $"{function}({made(cells, one)})",
                26 => $"MATCH(MIN(ABS({cells}-{one})),ABS({cells}-{one}),0)",
                27 => $"IFERROR(LARGE(({cells}{comparison}{one})*{further},{number}),-1)",
                28 => $"SUM(IF({cells}<>\"\",1/COUNTIF({cells},{cells})))",
                29 => $"SUM(IF(FREQUENCY(IF(LEN({cells})>0,MATCH({cells},{cells},0),\"\"),IF(LEN({cells})>0,MATCH({cells},{cells},0),\"\"))>0,1))",
                30 => $"SUM(IF(FREQUENCY(MATCH({cells},{cells},0),{from})>0,{further}))",
                31 => $"{function}(IF({cells}{comparison}{one},{further}/({cells}-{one})))",
                32 => $"MATCH(TRUE,{held(cells, one)},0)",
                _ => $"{function}(IF({cells}{comparison}{one},MATCH({cells},{beside},0),\"\"))"
            };
        }

        return Of;
    }

    // Whether a text is that of each value of a range, or in it.
    Func<string, string, string> Held() =>
        random.Next(6) switch
        {
            0 => (cells, one) => $"EXACT({cells},{one})",
            1 => (cells, one) => $"EXACT({one},{cells})",
            2 => (cells, one) => $"ISNUMBER(SEARCH({one},{cells}))",
            3 => (cells, one) => $"ISNUMBER(FIND({one},{cells}))",
            4 => (cells, one) => $"ISERROR(SEARCH({one},{cells}))",
            _ => (cells, one) => $"ISNUMBER(SEARCH({cells},{one}))"
        };

    // What a function makes of a range and one value together.
    Func<string, string, string> Made(int number) =>
        random.Next(11) switch
        {
            0 or 1 or 2 => (cells, one) => $"ABS({cells}-{one})",
            3 => (cells, one) => $"INT({cells}/({one}+1))",
            4 => (cells, one) => $"SQRT(ABS({cells}-{one}))",
            5 => (cells, one) => $"SIGN({cells}-{one})",
            6 => (cells, one) => $"ROUND({cells}*{one},{number - 3})",
            7 => (cells, one) => $"MOD({cells}-{one},{number})",
            8 => (cells, one) => $"POWER({cells}-{one},2)",
            9 => (cells, one) => $"ROUNDDOWN({one}-{cells},{number - 1})",
            _ => (cells, one) => $"EVEN({cells}*{one})"
        };

    // What a function or an operator makes of one value, or two, and of a range what it makes of each.
    Func<string, string, string> Worked()
    {
        var number = random.Next(1, 4);
        return random.Next(26) switch
        {
            0 => (one, _) => $"LEFT({one},{number})",
            1 => (one, _) => $"RIGHT({one})",
            2 => (one, _) => $"UPPER({one})",
            3 => (one, _) => $"LEN({one})",
            4 => (one, _) => $"TRIM({one})",
            5 => (one, _) => $"MONTH({one})",
            6 => (one, _) => $"TEXT({one},\"yyyymm\")",
            7 => (one, _) => $"ROUND({one},{number - 1})",
            8 => (one, _) => $"INT({one})",
            9 => (one, _) => $"ABS({one})",
            10 => (one, _) => $"MOD({one},{number})",
            11 => (one, _) => $"ISNUMBER({one})",
            12 => (one, _) => $"IFERROR({one},0)",
            13 => (one, other) => $"IFERROR({one}/{other},{number})",
            14 => (one, other) => $"{one}&{other}",
            15 => (one, other) => $"{one}*{other}",
            16 => (one, other) => $"{one}+{other}*{number}",
            17 => (one, other) => $"EXACT({one},{other})",
            18 => (one, _) => $"COUNTIF(A$1:A${rows},{one})",
            19 => (one, _) => $"ISNUMBER(MATCH({one},B$1:B${rows},0))",
            20 => (one, _) => $"MOD(ROW({(char.IsLetter(one[0]) ? one : "A1")}),{number})",
            21 => (one, _) => $"SUBSTITUTE({one},\"k\",\"x\")",
            22 => (one, other) => $"MAX($A$1,2)*{one}-{other}",
            23 => (one, other) => $"LEFT({one},1)&LEN({other})",
            24 => (one, _) => $"DATE(2026,{one},1)",
            _ => (one, _) => $"N(+{one})"
        };
    }

    // The last row a formula in a row may read of any column it may read.
    int Reach(int row)
    {
        if (downward &&
            !cycles)
        {
            return Math.Max(1, row - 1);
        }

        return row;
    }

    // A column a formula in one may read.
    int Read(int column)
    {
        if (cycles ||
            downward)
        {
            return 1 + random.Next(columns);
        }

        return 1 + random.Next(column - 1);
    }

    // What a formula compares with or looks for: a cell of its row, or one number.
    Func<int, string> Value(int column)
    {
        var read = Name(1 + random.Next(column - 1));
        var number = random.Next(10);
        return random.Next(8) switch
        {
            0 => _ => number.ToString(CultureInfo.InvariantCulture),
            1 => _ => $"${read}$1",
            2 => _ => $"\"k{_ % 9}\"",
            _ => _ => $"{read}{_}"
        };
    }

    Func<int, string> Criterion(Func<int, string> value)
    {
        var comparison = comparisons[random.Next(comparisons.Length)];
        var literal = literals[random.Next(literals.Length)];
        if (random.Next(4) == 0)
        {
            return _ => literal;
        }

        if (random.Next(8) == 0)
        {
            return random.Next(2) == 0 ? _ => $"{value(_)}&\"*\"" : _ => $"\"*\"&{value(_)}";
        }

        if (comparison.Length == 0)
        {
            return value;
        }

        return _ => $"\"{comparison}\"&{value(_)}";
    }

    // Now and then a range that is not the size of the one beside it.
    RandomRangeShape? OtherShape()
    {
        if (downward ||
            random.Next(10) > 0)
        {
            return null;
        }

        return Shape();
    }

    RandomRangeShape Shape() =>
        (RandomRangeShape) random.Next((int) RandomRangeShape.Above + 1);

    RandomRange Range(int column)
    {
        var read = Read(column);
        var width = 1;
        var most = cycles || downward ? columns : column - 1;
        if (random.Next(5) == 0)
        {
            width = 1 + random.Next(Math.Max(1, Math.Min(4, most - read + 1)));
        }

        // Its own column above it, as a running total over running totals.
        if (!downward &&
            random.Next(10) == 0)
        {
            return new(column, 1, column, RandomRangeShape.Above, rows, 1, true);
        }

        return new(read, width, most, Shape(), rows, 1 + random.Next(12), downward && !cycles);
    }

    static string Name(int column) =>
        CellReference.Format(column, 1)[..^1];
}
