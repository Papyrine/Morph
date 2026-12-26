/// <summary>
/// The columns of a table that a SUMPRODUCT picks by what stands above them,
/// <c>SUMPRODUCT((A2:A9=A2)*(B1:M1=D15)*B2:M9)</c>. All that is in the others comes to 0, so the formula is worked
/// out as if the table were those alone, <c>SUMPRODUCT((A2:A9=A2)*D2:D9)</c>, for which
/// <see cref="OrderedProduct"/> goes through no rows.
///
/// That is so only where the others would not make an error of it: there is none in the table, nor text that is
/// multiplied, nor numbers that might come to more than Excel holds. And it is so only where the columns stand
/// beside one another, being added up along the rows. Where it is not, the formula is left as it is.
/// </summary>
sealed class HeadedColumns(FormulaEvaluator evaluator, ProductNumbers numbers, FunctionArguments args)
{
    // More than which some numbers multiplied might be no number.
    const double large = 1e300;

    readonly Comparisons comparisons = new(evaluator, numbers);
    readonly List<(FormulaNode Node, FormulaArea Area)> ranges = [];

    // The rows and columns that everything in an argument comes to together, being stretched to each other.
    int rows;
    int columns;

    // What the largest of all that is multiplied come to.
    double size = 1;

    /// <summary>How many cells of the table are left out, each of them a 0.</summary>
    public int LeftOut { get; private set; }

    /// <summary>Whether the last cell of the table is one of those.</summary>
    public bool IsLastLeftOut { get; private set; }

    /// <summary>Leaves the other columns out of the formula, where it is such a one.</summary>
    public void Pick()
    {
        if (!Read() ||
            !AreSafe() ||
            Held() is not var (first, last, isHeld))
        {
            return;
        }

        // Of two arguments each has to have the table in it to be of one size, and with none in the only one, what
        // is left would be so many times too small.
        if (last > first &&
            (args.Count > 1 || !(ranges.Exists(_ => IsTable(_.Area)) || comparisons.All.Any(_ => IsTable(_.Area)))))
        {
            return;
        }

        foreach (var (node, area) in ranges)
        {
            Narrow(node, area, first, last);
        }

        foreach (var condition in comparisons.All)
        {
            if (condition.Area.Rows == 1)
            {
                numbers.Pick(condition.Node, ProductOperand.Of(FormulaValue.FromNumber(isHeld ? 1 : 0)));
                continue;
            }

            Narrow(condition.Side, condition.Area, first, last);
        }

        LeftOut = rows * (columns - (last - first + 1));
        IsLastLeftOut = last < columns - 1;
    }

    void Narrow(FormulaNode node, FormulaArea area, int first, int last)
    {
        if (IsTable(area))
        {
            numbers.Pick(
                node,
                ProductOperand.Of(
                    area with
                    {
                        FirstColumn = area.FirstColumn + first,
                        LastColumn = area.FirstColumn + last
                    }));
        }
    }

    bool IsTable(FormulaArea area) =>
        area.Rows == rows &&
        area.Columns == columns;

    // Reads all of it, down to what is multiplied. There has to be a comparison along one row, and the arguments
    // have to be of one size. A row of numbers to multiply by is not gone into.
    bool Read()
    {
        for (var index = 0; index < args.Count; index++)
        {
            var (rowsBefore, columnsBefore) = (rows, columns);
            (rows, columns) = (0, 0);
            var node = args.Node(index);
            if (!(ProductNumbers.IsOperation(node) ? Read(node) : ReadRange(node, numbers.Argument(args, index), false)) ||
                (index > 0 && (rows != rowsBefore || columns != columnsBefore)))
            {
                return false;
            }
        }

        return rows > 1 &&
               columns > 1 &&
               comparisons.All.Any(_ => _.Area.Rows == 1) &&
               comparisons.All.All(_ => IsPart(_.Area)) &&
               ranges.TrueForAll(_ => _.Area.Rows > 1 && IsPart(_.Area));
    }

    bool IsPart(FormulaArea area) =>
        (area.Rows == rows || area.Rows == 1) &&
        (area.Columns == columns || area.Columns == 1);

    bool Read(FormulaNode node)
    {
        switch (node)
        {
            case UnaryNode {Operator: "+" or "-"} unary:
                return Read(unary.Operand);
            case PercentNode percent:
                return Read(percent.Operand);
            case BinaryNode {Operator: "*"} times:
                return Read(times.Left) && Read(times.Right);
            case BinaryNode {Operator: "/"} over:
                return Read(over.Left) && ReadValue(over.Right, true);
            case BinaryNode {Operator: "+" or "-", Right: NumberNode {Value: 0}} nothing:
                return Read(nothing.Left);
            case BinaryNode binary when ProductCondition.TestOf(binary.Operator) != null:
                return comparisons.TryRead(binary) && Take(comparisons.All[^1].Area);
            case CallNode call when comparisons.TryRead(call):
                return comparisons.All[^1].Area is {Rows: > 1} area && Take(area);
            case ReferenceNode or NameNode or StructuredNode:
                return ReadRange(node, numbers.Work(node), true);
            default:
                return ReadValue(node, false);
        }
    }

    bool Take(FormulaArea area)
    {
        rows = Math.Max(rows, area.Rows);
        columns = Math.Max(columns, area.Columns);
        return true;
    }

    bool ReadRange(FormulaNode node, ProductOperand? operand, bool isMultiplied)
    {
        if (operand is not {Area: { } area})
        {
            return isMultiplied && ReadValue(node, false);
        }

        ranges.Add((node, area));
        return Take(area);
    }

    // Reads one value that all is multiplied or divided by, without working anything out over a range.
    bool ReadValue(FormulaNode node, bool isDivided)
    {
        if (!comparisons.IsSingle(node) ||
            numbers.Work(node) is not {IsSingle: true} single ||
            FormulaCoercion.ToNumber(single.Single, evaluator.Book.DateReading) is not {IsNumber: true} number ||
            (isDivided && number.Number == 0))
        {
            return false;
        }

        return Grow(isDivided ? 1 / number.Number : number.Number);
    }

    bool Grow(double number)
    {
        size *= Math.Max(Math.Abs(number), 1);
        return size < large;
    }

    // Whether no cell makes an error, those of the other columns among them.
    bool AreSafe()
    {
        foreach (var condition in comparisons.All)
        {
            if (condition.Value.IsError ||
                evaluator.Tally(condition.Area, RangePart.Counts).Error != null)
            {
                return false;
            }
        }

        foreach (var (node, area) in ranges)
        {
            // Text that is an argument of its own is a 0.
            var tally = evaluator.Tally(area, RangePart.Counts);
            if (tally.Error != null ||
                (tally.Numbers != tally.Filled && !IsArgument(node)) ||
                !Grow(tally.Least) ||
                !Grow(tally.Most))
            {
                return false;
            }
        }

        return true;
    }

    bool IsArgument(FormulaNode node)
    {
        for (var index = 0; index < args.Count; index++)
        {
            if (ReferenceEquals(args.Node(index), node))
            {
                return true;
            }
        }

        return false;
    }

    // The columns every heading holds for, counted from 0, or the first where there is none; null where they do not
    // stand beside one another.
    (int First, int Last, bool IsHeld)? Held()
    {
        evaluator.WentThrough(columns);
        var (first, last, count) = (0, 0, 0);
        for (var column = 0; column < columns; column++)
        {
            if (!comparisons.All.All(_ => _.Area.Rows > 1 || _.Holds(OrderedConditions.Value(evaluator.Book, _.Area, column))))
            {
                continue;
            }

            first = count == 0 ? column : first;
            last = column;
            count++;
        }

        return count > 0 && last - first + 1 != count ? null : (first, last, count > 0);
    }
}
