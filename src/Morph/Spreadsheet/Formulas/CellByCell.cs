/// <summary>
/// A part of a formula that is worked out cell by cell from some ranges, <c>MONTH(A2:A9)</c> or
/// <c>A2:A9&amp;B2:B9</c>, read down to those and the values beside them. What it comes to goes by them alone, and
/// not by the cell the formula is in, so that formulas with the same ones can share it
/// (<see cref="FormulaEvaluator.Derived"/>, <see cref="FormulaEvaluator.Remembered"/>).
/// </summary>
sealed class CellByCell(FormulaEvaluator evaluator)
{
    // The ranges that are gone along cell by cell, and those that ROW gives the rows of, by what is written there.
    readonly Dictionary<FormulaNode, FormulaArea> ranges = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<FormulaNode, FormulaArea> rows = new(ReferenceEqualityComparer.Instance);

    // The ranges that are looked in whole for each cell of the others, as COUNTIF's is.
    readonly List<FormulaArea> looked = [];

    /// <summary>What it is, as parts of a key: each operator and function after what it is of.</summary>
    public List<OrderedKey.Part> Parts { get; } = [];

    /// <summary>The ranges whose cells it reads.</summary>
    public IEnumerable<FormulaArea> Read => ranges.Values.Concat(looked);

    /// <summary>Whether something is worked out cell by cell where it has ranges in it.</summary>
    public static bool Is(FormulaEvaluator evaluator, FormulaNode node) =>
        ProductNumbers.IsOperation(node) ||
        (node is CallNode call && Is(evaluator, call));

    // A function is, in a SUMPRODUCT or an array formula, that takes one value of what it is given, and looks in cells
    // for it or does not. One that makes ranges, or says something else each time, is not.
    static bool Is(FormulaEvaluator evaluator, CallNode call)
    {
        if (evaluator.Work != ArrayWork.All ||
            !FormulaFunctions.TryGet(call.Name, out var function) ||
            call.Arguments.Count < function.Least ||
            call.Arguments.Count > function.Most ||
            function.Volatile ||
            function.MakesReferences)
        {
            return false;
        }

        if (IsRow(call))
        {
            return true;
        }

        var takesEach = false;
        for (var index = 0; index < call.Arguments.Count; index++)
        {
            var isEach = function.Kind(index) == ArgumentKind.Each;
            if (!isEach &&
                !IsLookedIn(call, function, index))
            {
                return false;
            }

            takesEach |= isEach;
        }

        return takesEach;
    }

    static bool IsRow(CallNode call) =>
        call is {Name: "ROW", Arguments: [ReferenceNode or StructuredNode]};

    static bool IsLookedIn(CallNode call, FormulaFunction function, int index) =>
        function.Kind(index) == ArgumentKind.Cells ||
        (call.Name == "MATCH" && index == 1);

    /// <summary>Reads it; false where there is something else in it, or an array that is written out.</summary>
    public bool TryRead(FormulaNode node)
    {
        switch (node)
        {
            case UnaryNode {Operator: not "@"} unary:
                return TryRead(unary.Operand) && Add(unary.Operator, 1);
            case PercentNode percent:
                return TryRead(percent.Operand) && Add("%", 1);
            case BinaryNode {Operator: not ":"} binary:
                return TryRead(binary.Left) && TryRead(binary.Right) && Add(binary.Operator, 2);
            case MissingNode:
                return Add("missing", 0);
            case CallNode call when Is(evaluator, call):
                return IsRow(call) ? TryReadRow(call) : TryReadCall(call);
            default:
                return TryReadCells(node);
        }
    }

    bool TryReadCall(CallNode call)
    {
        FormulaFunctions.TryGet(call.Name, out var function);
        for (var index = 0; index < call.Arguments.Count; index++)
        {
            var argument = call.Arguments[index];
            if (!IsLookedIn(call, function!, index))
            {
                if (!TryRead(argument))
                {
                    return false;
                }

                continue;
            }

            if (evaluator.Evaluate(argument) is not {IsReference: true, Area: var area})
            {
                return false;
            }

            looked.Add(area);
            Parts.Add(new(OrderedKey.Part.LookedIn, area));
        }

        return Add(call.Name, call.Arguments.Count);
    }

    bool TryReadRow(CallNode call)
    {
        if (evaluator.Evaluate(call.Arguments[0]) is not {IsReference: true, Area: var area})
        {
            return false;
        }

        if (area.IsSingleCell)
        {
            Parts.Add(OrderedKey.Part.Of("value", FormulaValue.FromNumber(area.FirstRow)));
            return true;
        }

        // The rows are one column of numbers, however many columns are named.
        area = evaluator.Bounded(area) with {LastColumn = area.FirstColumn};
        rows.Add(call, area);
        Parts.Add(new("rows of", area));
        return true;
    }

    bool TryReadCells(FormulaNode node)
    {
        var value = evaluator.Evaluate(node);
        if (value.IsReference)
        {
            var area = evaluator.Bounded(value.Area);
            if (!area.IsSingleCell)
            {
                ranges.Add(node, area);
                Parts.Add(new("cells", area));
                return true;
            }

            value = evaluator.CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
        }

        Parts.Add(OrderedKey.Part.Of("value", value));
        return value is
        {
            IsArray: false,
            IsReferences: false
        };
    }

    bool Add(string name, int count)
    {
        Parts.Add(new(name, Number: count));
        return true;
    }

    /// <summary>
    /// The rows it is of, where each range that is gone along is one column of them; null where they are of others, so
    /// that a row of what it comes to does not go by the same row of each.
    /// </summary>
    public (int First, int Last)? Rows
    {
        get
        {
            (int First, int Last)? all = null;
            foreach (var area in ranges.Values.Concat(rows.Values))
            {
                if (area.FirstColumn != area.LastColumn ||
                    (all is { } known && known != (area.FirstRow, area.LastRow)))
                {
                    return null;
                }

                all = (area.FirstRow, area.LastRow);
            }

            return all;
        }
    }

    /// <summary>What it is, but for which rows it is of, down to the last that it could be asked for in.</summary>
    public OrderedKey Down(int last) =>
        new([
            .. Parts.Select(_ => _.Role is "cells" or "rows of" ? _ with {Area = _.Area with {FirstRow = 1, LastRow = last}} : _)
        ]);

    /// <summary>
    /// What it comes to in every row from the first until one, null where that is not a value for each.
    /// </summary>
    public FormulaValue[,]? Values(FormulaNode node, int last)
    {
        var value = evaluator.Evaluate(Down(node, last));
        return value.IsArray &&
               value.Array.GetLength(0) == last &&
               value.Array.GetLength(1) == 1
            ? value.Array
            : null;
    }

    // The same with its ranges taken for the values of so many rows.
    FormulaNode Down(FormulaNode node, int last)
    {
        if (ranges.TryGetValue(node, out var area))
        {
            var values = new FormulaValue[last, 1];
            foreach (var cell in evaluator.Book.Sheets[area.Sheet].In(1, area.FirstColumn, last, area.FirstColumn))
            {
                values[cell.Row - 1, 0] = cell.Value;
            }

            return new ArrayNode(values);
        }

        if (rows.ContainsKey(node))
        {
            var numbers = new FormulaValue[last, 1];
            for (var row = 1; row <= last; row++)
            {
                numbers[row - 1, 0] = FormulaValue.FromNumber(row);
            }

            return new ArrayNode(numbers);
        }

        return node switch
        {
            UnaryNode unary => unary with {Operand = Down(unary.Operand, last)},
            PercentNode percent => percent with {Operand = Down(percent.Operand, last)},
            BinaryNode binary => binary with {Left = Down(binary.Left, last), Right = Down(binary.Right, last)},
            CallNode call when Is(evaluator, call) => call with {Arguments = [.. call.Arguments.Select(_ => Down(_, last))]},
            _ => node
        };
    }
}
