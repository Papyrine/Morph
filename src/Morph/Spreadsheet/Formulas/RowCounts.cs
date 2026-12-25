/// <summary>
/// How many rows of some columns meet the criteria in each row of others, <c>COUNTIFS(A$2:A9,A$2:A9,B$2:B9,B$2:B9)</c>,
/// which counts the different ones there are down to the formula's own row where each is taken for one over its count.
/// The next formula's rows are the last one's and one more, and that one adds to the counts of the criteria it meets
/// alone, which are known for every row there is.
///
/// It holds only cells that have been worked out, all there are in the columns, and is thrown away with the rest of
/// the <see cref="RangeMemory"/>.
/// </summary>
sealed class RowCounts
{
    // For each row of the criteria, counted from 0, the number of the set that stands in it.
    readonly int[] sets;

    // The sets that each row of the ranges meets: from one place of a list until the place of the next row.
    readonly int[] places;
    readonly int[] met;

    // How many rows, from one until another, meet each set.
    readonly int[] counts;
    int from;
    int to;

    RowCounts(int[] sets, int[] places, int[] met, int count)
    {
        this.sets = sets;
        this.places = places;
        this.met = met;
        counts = new int[count];
    }

    /// <summary>How many numbers it keeps.</summary>
    public int Count => sets.Length + places.Length + met.Length;

    /// <summary>
    /// Finds which rows meet which criteria; null where that would take going through the rows more often than a few
    /// formulas do.
    /// </summary>
    /// <param name="rows">How many rows of the ranges there are.</param>
    /// <param name="criteria">The criteria of each range, one for each row, or one for them all.</param>
    /// <param name="find">The rows of a range that a criterion holds in, where an index knows them.</param>
    /// <param name="value">What stands in a row of a range.</param>
    public static RowCounts? Make(
        int rows,
        IReadOnlyList<FormulaCriterion[]> criteria,
        Func<int, FormulaCriterion, int[]?> find,
        Func<int, int, FormulaValue> value)
    {
        // Every set once, with a row it stands in.
        var sets = new int[criteria.Max(_ => _.Length)];
        var firsts = new List<int>();
        foreach (var column in criteria)
        {
            var known = new Dictionary<(int, CriterionKind, CriterionTest, double, string), int>();
            firsts.Clear();
            for (var row = 0; row < sets.Length; row++)
            {
                var criterion = At(column, row);
                var key = (sets[row], criterion.Kind, criterion.Test, criterion.Number, criterion.Text);
                if (!known.TryGetValue(key, out var set))
                {
                    known[key] = set = known.Count;
                    firsts.Add(row);
                }

                sets[row] = set;
            }
        }

        var left = 64L * (rows + sets.Length);
        var all = new List<(int Row, int Set)>();
        for (var set = 0; set < firsts.Count; set++)
        {
            var asked = criteria.Select(_ => At(_, firsts[set])).ToArray();
            var fewest = -1;
            int[]? might = null;
            for (var index = 0; index < asked.Length; index++)
            {
                if (find(index, asked[index]) is { } found &&
                    (might == null || found.Length < might.Length))
                {
                    fewest = index;
                    might = found;
                }
            }

            left -= might?.Length ?? rows;
            if (left < 0)
            {
                return null;
            }

            for (var index = 0; index < (might?.Length ?? rows); index++)
            {
                var row = might?[index] ?? index + 1;
                var isMet = true;
                for (var other = 0; other < asked.Length && isMet; other++)
                {
                    isMet = other == fewest || asked[other].Matches(value(other, row));
                }

                if (isMet)
                {
                    all.Add((row, set));
                }
            }
        }

        var places = new int[rows + 2];
        foreach (var (row, _) in all)
        {
            places[row + 1]++;
        }

        for (var row = 1; row < places.Length; row++)
        {
            places[row] += places[row - 1];
        }

        // The sets are gone along in turn, and so each row has its own in order.
        var met = new int[all.Count];
        var next = places.ToArray();
        foreach (var (row, set) in all)
        {
            met[next[row]++] = set;
        }

        return new(sets, places, met, firsts.Count);
    }

    static FormulaCriterion At(FormulaCriterion[] criteria, int row) =>
        criteria.Length == 1 ? criteria[0] : criteria[row];

    /// <summary>
    /// How many of some rows meet the criteria of each of others, from one on. Answers with how many rows were gone
    /// through for it.
    /// </summary>
    public int Fill(int firstRow, int lastRow, int firstAsked, Span<double> into)
    {
        var until = lastRow + 1;
        var moved = Math.Abs((long) firstRow - from) + Math.Abs((long) until - to);
        if (moved > until - firstRow)
        {
            Array.Clear(counts);
            (from, to) = (firstRow, firstRow);
            moved = until - firstRow;
        }

        while (from > firstRow)
        {
            from--;
            Add(from, 1);
        }

        while (to < until)
        {
            Add(to, 1);
            to++;
        }

        while (from < firstRow)
        {
            Add(from, -1);
            from++;
        }

        while (to > until)
        {
            to--;
            Add(to, -1);
        }

        var asked = sets.AsSpan(firstAsked - 1, into.Length);
        for (var index = 0; index < into.Length; index++)
        {
            into[index] = counts[asked[index]];
        }

        return (int) moved;
    }

    void Add(int row, int more)
    {
        for (var place = places[row]; place < places[row + 1]; place++)
        {
            counts[met[place]] += more;
        }
    }
}
