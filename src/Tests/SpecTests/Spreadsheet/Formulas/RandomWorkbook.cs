/// <summary>
/// A sheet of formulas made at random, the same for the same seed: columns of numbers, keys and odds and
/// ends, and columns of a formula filled down that reads them and each other over ranges that grow, shrink,
/// slide and stay, with array formulas, OFFSET and INDIRECT among them. It is for finding where two ways of
/// working a workbook out part, not for knowing what the values should be.
/// </summary>
sealed class RandomWorkbook
{
    static readonly string[] summaries =
    [
        "SUM", "SUM", "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "PRODUCT", "SUMSQ", "STDEV", "VAR.P",
        "MEDIAN", "MODE"
    ];

    static readonly string[] comparisons = ["", "", "", "=", "<>", "<", ">", "<=", ">="];

    static readonly string[] operators = ["=", "<>", "<", ">", "<=", ">="];

    static readonly string[] literals =
    [
        "\"\"", "\"=\"", "\"<>\"", "\"k*\"", "\"<>k*\"", "\"?3\"", "5", "\"<>5\"", "\"TRUE\"", "\"<k3\"", "\"#N/A\"", "\">=0.3\"", "0.3"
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

    RandomWorkbook(FormulaWorkbook book, int seed, bool cycles)
    {
        this.cycles = cycles;
        random = new(seed);
        sheet = book.AddSheet("Sheet1");
        rows = 10 + random.Next(random.Next(4) == 0 ? 400 : 120);
        columns = 5 + random.Next(6);
        downward = random.Next(3) == 0;
        book.AddName(-1, "Rates", $"Sheet1!$A$1:$A${rows}");
    }

    /// <summary>Fills a workbook that has no sheet yet; with <paramref name="cycles"/> its formulas may read themselves.</summary>
    public static void Fill(FormulaWorkbook book, int seed, bool cycles) =>
        new RandomWorkbook(book, seed, cycles).Fill();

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
        var flavour = random.Next(7);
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
                double[] close = [0.3, 0.1 + 0.2, 1 / 3d, 1e15, 1e15 + 0.125, -1e15, 4.35 * 100, 435, 1e-12, 0, 1e200, -0.3];
                return FormulaValue.FromNumber(close[random.Next(close.Length)]);
            case 5:
                return FormulaValue.FromNumber(random.Next(1000));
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
        var formula = Formula(column);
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
        var kind = random.Next(36);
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
                _ => $"SUM({cells})/COUNT({cells})-AVERAGE({cells})"
            };
        }

        return Of;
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
