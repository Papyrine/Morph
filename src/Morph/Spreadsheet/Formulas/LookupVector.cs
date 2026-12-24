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
            return Alike(wanted.Text, pattern, false) ?? First(_ => _.IsText && pattern.IsMatch(_.Text));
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

        return Remembered("exact", wanted, () => First(_ => _.Kind == wanted.Kind && _.Number == wanted.Number));
    }

    // The place of the first text that matches a pattern, or the last, -1 for none; null where all have to be
    // looked at.
    int? Alike(string text, Regex pattern, bool last)
    {
        if (Cells is not { } cells ||
            evaluator.Index(cells) is not { } index)
        {
            return null;
        }

        var before = index.Work;
        var row = index.OneAlike(text, pattern, cells.FirstRow, cells.LastRow, last);
        evaluator.WentThrough(index.Work - before);
        return row > 0 ? row - cells.FirstRow : row;
    }

    // The place found among some cells for a value that no index knows, a blank one or a logical, by looking
    // once for all the formulas that look for the same.
    int Remembered(string how, FormulaValue wanted, Func<int> find)
    {
        if (Cells is { } cells &&
            evaluator.Index(cells) != null)
        {
            return evaluator.Book.Memory.Place(new([new(how, cells), OrderedKey.Part.Of("value", wanted)]), find);
        }

        return find();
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
                evaluator.WentThrough(index);
                return index;
            }
        }

        evaluator.WentThrough(Count);
        return -1;
    }

    /// <summary>
    /// Where an approximate lookup over sorted values stops: at the last that is not past the one wanted,
    /// of the same kind, before the first that is past it. The last of equal values, as a binary search
    /// over sorted data finds.
    /// </summary>
    public int Approximate(FormulaValue wanted, bool descending)
    {
        if (wanted.IsNumber | wanted.IsText &&
            Cells is { } cells &&
            evaluator.Run(cells) is { } run)
        {
            var numbers = evaluator.Tally(run, cells.LastRow).Numbers;
            var row = wanted.IsNumber
                ? run.LastBefore(wanted.Number, numbers, descending)
                : run.Texts.LastBefore(wanted.Text, cells.LastRow, descending);
            return row == 0 ? -1 : row - cells.FirstRow;
        }

        return Remembered(descending ? "descending" : "ascending", wanted, () => Last(wanted, descending));
    }

    int Last(FormulaValue wanted, bool descending)
    {
        var found = -1;
        var index = 0;
        for (; index < Count; index++)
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

        evaluator.WentThrough(index);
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
        if (pattern != null)
        {
            return Alike(wanted.Text, pattern, backwards) ?? Search(wanted, side, pattern, backwards);
        }

        if (remembered != null &&
            wanted.IsNumber | wanted.IsText)
        {
            var same = wanted.IsNumber ? remembered.Number(wanted.Number, backwards) : remembered.Word(wanted.Text, backwards);
            if (same >= 0 ||
                side == 0)
            {
                return same;
            }
        }

        if (Cells is { } cells &&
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

            if (evaluator.Run(cells) is { } run)
            {
                return Beside(cells, index, run, wanted, side, backwards);
            }
        }

        if (wanted.IsNumber | wanted.IsText)
        {
            return Search(wanted, side, null, backwards);
        }

        return Remembered($"{(backwards ? "last" : "first")} {side}", wanted, () => Search(wanted, side, null, backwards));
    }

    // The place of the next smaller or the next larger where nothing is the same, by the values in order.
    int Beside(FormulaArea cells, ColumnIndex index, RangeRun run, FormulaValue wanted, int side, bool backwards)
    {
        var count = evaluator.Tally(run, cells.LastRow).Numbers;
        if (wanted.IsText)
        {
            return run.Texts.Beside(wanted.Text, cells.LastRow, side) is { } text
                ? Found(cells, index.Words(text, cells.FirstRow, cells.LastRow), backwards)
                : -1;
        }

        var sorted = run.Sorted(count);
        var place = SortedNumbers.Below(sorted, wanted.Number) + (side < 0 ? -1 : 0);
        return place >= 0 && place < count
            ? Found(cells, index.Numbers(sorted[place], cells.FirstRow, cells.LastRow), backwards)
            : -1;
    }

    int Search(FormulaValue wanted, int side, Regex? pattern, bool backwards)
    {
        Func<FormulaValue, bool> matches = pattern == null
            ? _ => _.Kind == wanted.Kind && Order(_, wanted) == 0
            : _ => _.IsText && pattern.IsMatch(_.Text);
        var found = -1;
        var best = FormulaValue.Blank;
        for (var step = 0; step < Count; step++)
        {
            var place = backwards ? Count - 1 - step : step;
            var value = At(place);
            if (matches(value))
            {
                evaluator.WentThrough(step);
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

        evaluator.WentThrough(Count);
        return found;
    }

    static Regex? Pattern(FormulaValue wanted) =>
        wanted.IsText &&
        wanted.Text.AsSpan().ContainsAny('*', '?', '~')
            ? FormulaCriterion.Wildcard(wanted.Text)
            : null;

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
