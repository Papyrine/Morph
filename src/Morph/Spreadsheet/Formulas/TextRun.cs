using System.Runtime.InteropServices;

/// <summary>
/// The texts of the ranges that start at one place in a column, for a lookup that takes the nearest where the
/// one it looks for is not there. As with the numbers of a <see cref="RangeRun"/>, only the rows below the
/// lowest that a range has reached are new.
/// </summary>
sealed class TextRun
{
    readonly FormulaSheet sheet;
    readonly int column;
    readonly List<string> texts = [];
    readonly List<int> rows = [];
    readonly Furthest<string> furthest;

    // The first so many of them in order.
    readonly List<string> sorted = [];
    int reached;

    public TextRun(FormulaSheet sheet, int firstRow, int column)
    {
        this.sheet = sheet;
        this.column = column;
        reached = firstRow - 1;
        furthest = new(texts, FormulaCoercion.CompareTexts);
    }

    // How many texts there are down to a row.
    int Reach(int lastRow)
    {
        if (reached < lastRow)
        {
            foreach (var cell in sheet.In(reached + 1, column, lastRow, column))
            {
                if (cell.Value.IsText)
                {
                    texts.Add(cell.Value.Text);
                    rows.Add(cell.Row);
                }
            }

            reached = lastRow;
        }

        var count = rows.BinarySearch(lastRow);
        return count < 0 ? ~count : count + 1;
    }

    /// <summary>
    /// The row of the last text down to a row that is before the first one more than another, or with
    /// <paramref name="descending"/> less than it; 0 when the very first is.
    /// </summary>
    public int LastBefore(string wanted, int lastRow, bool descending)
    {
        var before = furthest.Before(wanted, Reach(lastRow), descending);
        return before == 0 ? 0 : rows[before - 1];
    }

    /// <summary>The next smaller text down to a row, or with a <paramref name="side"/> of 1 the next larger; null when there is none.</summary>
    public string? Beside(string wanted, int lastRow, int side)
    {
        var count = Reach(lastRow);
        if (Math.Abs(count - sorted.Count) > RangeRun.Short)
        {
            sorted.Clear();
            sorted.AddRange(texts.Take(count));
            sorted.Sort(FormulaCoercion.CompareTexts);
        }

        while (sorted.Count < count)
        {
            var text = texts[sorted.Count];
            sorted.Insert(Under(text, false), text);
        }

        while (sorted.Count > count)
        {
            sorted.RemoveAt(Under(texts[sorted.Count - 1], false));
        }

        var place = side < 0 ? Under(wanted, false) - 1 : Under(wanted, true);
        return place >= 0 && place < count ? sorted[place] : null;
    }

    // How many of those in order are less than a text, or no more than it.
    int Under(string text, bool same)
    {
        var known = CollectionsMarshal.AsSpan(sorted);
        var low = 0;
        var high = known.Length;
        while (low < high)
        {
            var middle = (low + high) / 2;
            var order = FormulaCoercion.CompareTexts(known[middle], text);
            if (order < 0 ||
                (order == 0 && same))
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        return low;
    }
}
