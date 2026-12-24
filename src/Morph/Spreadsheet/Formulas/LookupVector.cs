/// <summary>
/// The row or column of values a lookup goes along, of cells or of an array. One down a column of cells is
/// found in by what is remembered of the column (<see cref="RangeMemory"/>) once there is anything, and
/// any other is gone along a value at a time, but for an array that others have looked in
/// (<see cref="RememberedArray"/>).
/// </summary>
sealed class LookupVector(FormulaEvaluator evaluator, FormulaValue source, int count, bool down, RememberedArray? remembered = null)
{
    public int Count { get; } = count;

    FormulaValue At(int index)
    {
        var row = down ? index : 0;
        var column = down ? 0 : index;
        if (source.IsReference)
        {
            var area = source.Area;
            return evaluator.CellValue(area.Sheet, area.FirstRow + row, area.FirstColumn + column);
        }

        if (source.IsArray)
        {
            return source.Array[row, column];
        }

        return source;
    }

    // The cells gone along, where they are down a column.
    FormulaArea? Cells
    {
        get
        {
            if (!source.IsReference ||
                !down)
            {
                return null;
            }

            var area = source.Area;
            return area with
            {
                LastRow = area.FirstRow + Count - 1,
                LastColumn = area.FirstColumn
            };
        }
    }

    /// <summary>
    /// Where an exact VLOOKUP, HLOOKUP or MATCH finds something: the first match of a pattern, or the very
    /// same thing; -1 for nowhere. They take numbers to the last bit, where = takes them to fifteen digits,
    /// and text letter by letter, so an e and an accent written apart is not the é that = says it is.
    /// </summary>
    public int Exact(FormulaValue wanted)
    {
        if (Pattern(wanted) is { } pattern)
        {
            return First(pattern);
        }

        if (Cells is { } cells)
        {
            if (wanted.IsNumber &&
                evaluator.Index(cells) is { } numbers)
            {
                return Found(cells, numbers.Numbers(wanted.Number, cells.FirstRow, cells.LastRow), false);
            }

            if (wanted.IsText &&
                evaluator.Index(cells) is { } texts)
            {
                return Found(cells, texts.Texts(wanted.Text, cells.FirstRow, cells.LastRow), false);
            }
        }

        if (remembered != null &&
            wanted.IsNumber | wanted.IsText)
        {
            return wanted.IsNumber ? remembered.Number(wanted.Number, false) : remembered.Text(wanted.Text, false);
        }

        if (wanted.IsText)
        {
            return First(_ => _.IsText && _.Text.Equals(wanted.Text, StringComparison.OrdinalIgnoreCase));
        }

        return First(_ => _.Kind == wanted.Kind && _.Number == wanted.Number);
    }

    // The place of the first of some rows, or the last, -1 when there are none.
    static int Found(FormulaArea cells, ReadOnlySpan<int> rows, bool last)
    {
        if (rows.IsEmpty)
        {
            return -1;
        }

        return (last ? rows[^1] : rows[0]) - cells.FirstRow;
    }

    int First(Func<FormulaValue, bool> matches)
    {
        for (var index = 0; index < Count; index++)
        {
            if (matches(At(index)))
            {
                return index;
            }
        }

        return -1;
    }

    /// <summary>
    /// Where an approximate lookup over sorted values stops: at the last that is not past the one wanted,
    /// of the same kind, before the first that is past it. The last of equal values, as a binary search
    /// over sorted data finds.
    /// </summary>
    public int Approximate(FormulaValue wanted, bool descending)
    {
        if (wanted.IsNumber &&
            Cells is { } cells &&
            evaluator.Run(cells) is { } run)
        {
            var row = run.LastBefore(wanted.Number, evaluator.Tally(run, cells.LastRow).Numbers, descending);
            return row == 0 ? -1 : row - cells.FirstRow;
        }

        var found = -1;
        for (var index = 0; index < Count; index++)
        {
            var value = At(index);
            if (value.Kind != wanted.Kind)
            {
                continue;
            }

            var order = Order(value, wanted);
            if (descending)
            {
                order = -order;
            }

            if (order > 0)
            {
                break;
            }

            found = index;
        }

        return found;
    }

    /// <summary>
    /// Where XLOOKUP finds something, from the start or with <paramref name="backwards"/> the end: what is
    /// the same, or where nothing is and <paramref name="side"/> is -1 the next smaller, 1 the next larger.
    /// Text is the same here as = has it, and a blank cell found where one is looked for.
    /// </summary>
    public int Nearest(FormulaValue wanted, int side, bool wildcards, bool backwards)
    {
        var pattern = wildcards ? Pattern(wanted) : null;
        if (pattern == null &&
            remembered != null &&
            wanted.IsNumber | wanted.IsText)
        {
            var same = wanted.IsNumber ? remembered.Number(wanted.Number, backwards) : remembered.Word(wanted.Text, backwards);
            if (same >= 0 ||
                side == 0)
            {
                return same;
            }
        }

        if (pattern == null &&
            Cells is { } cells &&
            wanted.IsNumber | wanted.IsText &&
            evaluator.Index(cells) is { } index)
        {
            var rows = wanted.IsNumber
                ? index.Numbers(wanted.Number, cells.FirstRow, cells.LastRow)
                : index.Words(wanted.Text, cells.FirstRow, cells.LastRow);
            var same = Found(cells, rows, backwards);
            if (same >= 0 ||
                side == 0)
            {
                return same;
            }
        }

        var matches = pattern ?? (_ => _.Kind == wanted.Kind && Order(_, wanted) == 0);
        var found = -1;
        var best = FormulaValue.Blank;
        for (var step = 0; step < Count; step++)
        {
            var place = backwards ? Count - 1 - step : step;
            var value = At(place);
            if (matches(value))
            {
                return place;
            }

            if (side != 0 &&
                value.Kind == wanted.Kind &&
                Math.Sign(Order(value, wanted)) == side &&
                (found < 0 || Math.Sign(Order(value, best)) == -side))
            {
                found = place;
                best = value;
            }
        }

        return found;
    }

    static Func<FormulaValue, bool>? Pattern(FormulaValue wanted)
    {
        if (wanted.IsText &&
            wanted.Text.AsSpan().ContainsAny('*', '?', '~'))
        {
            var pattern = FormulaCriterion.Wildcard(wanted.Text);
            return _ => _.IsText && pattern.IsMatch(_.Text);
        }

        return null;
    }

    // Which comes first of two values of a kind: numbers to the last bit, and text as < has it.
    static int Order(FormulaValue left, FormulaValue right)
    {
        if (left.IsNumber &&
            right.IsNumber)
        {
            return left.Number.CompareTo(right.Number);
        }

        return FormulaCoercion.Compare(left, right);
    }
}
