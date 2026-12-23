/// <summary>
/// Some ranges of cells of one size with a criterion each, and perhaps another whose values are wanted
/// where all of the criteria hold: what COUNTIF, SUMIFS and the rest go through. Every cell of the ranges
/// has to have been worked out (<see cref="FormulaWorkbook.Settle"/>).
///
/// A criterion that asks for one number or text says itself which rows to look at, once its column has an
/// index; and one set of criteria asked for again goes on from what it came to (<see cref="ConditionalRun"/>).
/// </summary>
sealed class Conditions(FormulaEvaluator evaluator, IReadOnlyList<(FormulaArea Area, FormulaCriterion Criterion)> ranges, FormulaArea? values, int columns)
{
    readonly ColumnIndex?[] indexes = new ColumnIndex?[ranges.Count];

    /// <summary>What so many of the ranges' rows come to.</summary>
    public ConditionalTally Tally(int rows)
    {
        // Past the last cell of any of the sheets there is only blank.
        var filled = 0;
        foreach (var (area, _) in ranges)
        {
            filled = Math.Max(filled, Filled(area, rows));
        }

        if (values is { } added)
        {
            filled = Math.Max(filled, Filled(added, rows));
        }

        var tally = Within(filled);
        if (values == null &&
            ranges.All(_ => _.Criterion.Matches(FormulaValue.Blank)))
        {
            tally.Matched += (long) (rows - filled) * columns;
        }

        return tally;
    }

    // How many of an area's rows its sheet has cells in or above, and whether what they hold can change.
    int Filled(FormulaArea area, int rows)
    {
        var sheet = Sheet(area);
        for (var column = area.FirstColumn; column <= Math.Min(area.LastColumn, sheet.MaxColumn); column++)
        {
            evaluator.Volatile |= sheet.Column(column) is {Volatile: true};
        }

        return Math.Clamp(sheet.MaxRow - area.FirstRow + 1, 0, rows);
    }

    FormulaSheet Sheet(FormulaArea area) =>
        evaluator.Book.Sheets[area.Sheet];

    ConditionalTally Within(int rows)
    {
        var tally = new ConditionalTally();
        if (rows == 0)
        {
            return tally;
        }

        for (var index = 0; index < ranges.Count; index++)
        {
            indexes[index] = evaluator.Index(Rows(index, 0, rows));
        }

        if (values == null &&
            ranges.Count == 1 &&
            Count(rows) is { } count)
        {
            tally.Matched = count;
            return tally;
        }

        var least = rows;
        for (var index = 0; index < ranges.Count; index++)
        {
            if (Matching(index, 0, rows, out var matching))
            {
                least = Math.Min(least, matching.Count);
            }
        }

        if (least > RangeRun.Short &&
            evaluator.Book.Memory.Conditional(Key) is { } run)
        {
            return run.Tally(this, rows);
        }

        Add(0, rows, ref tally);
        return tally;
    }

    // Some of the rows of a range, counted from 0 and short of the last.
    FormulaArea Rows(int index, int from, int to)
    {
        var area = ranges[index].Area;
        return area with
        {
            FirstRow = area.FirstRow + from,
            LastRow = area.FirstRow + to - 1
        };
    }

    bool Matching(int index, int from, int to, out MatchingRows matching)
    {
        if (indexes[index] is not { } column)
        {
            matching = default;
            return false;
        }

        var rows = Rows(index, from, to);
        return MatchingRows.TryFind(column, ranges[index].Criterion, rows.FirstRow, rows.LastRow, out matching);
    }

    // How many cells of the one range its criterion holds for, where that is known without looking at
    // each: from where the values stand, from how many there are, or from the numbers in order of size.
    long? Count(int rows)
    {
        var criterion = ranges[0].Criterion;
        var area = Rows(0, 0, rows);
        var all = (long) rows * columns;
        var differs = criterion.Test == CriterionTest.NotEqual;
        switch (criterion.Kind)
        {
            case CriterionKind.Blank:
                var filled = evaluator.Tally(area).Filled;
                return differs ? filled : all - filled;
            case CriterionKind.Empty:
                return all - evaluator.Tally(area).Written;
            case CriterionKind.Number when indexes[0] is { } numbers && differs:
                // The text that reads as the number is not the number, so it is other than it.
                return all - numbers.Rounded(criterion.Number, area.FirstRow, area.LastRow).Length;
            case CriterionKind.Text when indexes[0] is { } words && differs:
                return all - words.Words(criterion.Text, area.FirstRow, area.LastRow).Length;
        }

        if (Matching(0, 0, rows, out var matching))
        {
            return matching.Count;
        }

        if (criterion.Kind == CriterionKind.Number &&
            evaluator.Run(area) is { } run)
        {
            var tally = evaluator.Tally(run, area.LastRow);
            var sorted = run.Sorted(tally.Numbers);
            if (differs)
            {
                return all - SortedNumbers.Holding(sorted, CriterionTest.Equal, criterion.Number);
            }

            if (criterion.Test != CriterionTest.Equal ||
                tally.Numbers == tally.Filled)
            {
                return SortedNumbers.Holding(sorted, criterion.Test, criterion.Number);
            }
        }

        return null;
    }

    ConditionalKey Key
    {
        get
        {
            var parts = new List<ConditionalKey.Part>(ranges.Count + 1);
            foreach (var (area, criterion) in ranges)
            {
                parts.Add(new(Start(area), criterion.Kind, criterion.Test, criterion.Number, criterion.Text));
            }

            if (values is { } added)
            {
                parts.Add(new(Start(added), default, default, 0, string.Empty));
            }

            return new([.. parts]);
        }
    }

    static RangeStart Start(FormulaArea area) =>
        new(area.Sheet, area.FirstRow, area.FirstColumn, area.LastColumn, RangeFilter.None);

    /// <summary>Goes on with a tally from one row of the ranges, counted from 0, until another.</summary>
    public void Add(int from, int to, ref ConditionalTally tally)
    {
        var driver = -1;
        var rows = default(MatchingRows);
        for (var index = 0; index < ranges.Count; index++)
        {
            if (Matching(index, from, to, out var matching) &&
                (driver < 0 || matching.Count < rows.Count))
            {
                driver = index;
                rows = matching;
            }
        }

        if (driver >= 0)
        {
            foreach (var row in rows)
            {
                Add(row - ranges[driver].Area.FirstRow, 0, driver, ref tally);
            }

            return;
        }

        // The cells there are of a range whose criterion no blank meets, or of every range every place.
        for (driver = 0; driver < ranges.Count; driver++)
        {
            var (area, criterion) = ranges[driver];
            if (criterion.Matches(FormulaValue.Blank))
            {
                continue;
            }

            foreach (var cell in Sheet(area).In(area.FirstRow + from, area.FirstColumn, area.FirstRow + to - 1, area.LastColumn))
            {
                if (criterion.Matches(cell.Value))
                {
                    Add(cell.Row - area.FirstRow, cell.Column - area.FirstColumn, driver, ref tally);
                }
            }

            return;
        }

        for (var row = from; row < to; row++)
        {
            for (var column = 0; column < columns; column++)
            {
                Add(row, column, -1, ref tally);
            }
        }
    }

    // Adds what stands in a place where every criterion but the one already seen to holds.
    void Add(int row, int column, int seen, ref ConditionalTally tally)
    {
        for (var index = 0; index < ranges.Count; index++)
        {
            if (index != seen &&
                !ranges[index].Criterion.Matches(Value(ranges[index].Area, row, column)))
            {
                return;
            }
        }

        tally.Matched++;
        if (values is { } added)
        {
            tally.Values.Add(Value(added, row, column));
        }
    }

    FormulaValue Value(FormulaArea area, int row, int column) =>
        Sheet(area).Find(area.FirstRow + row, area.FirstColumn + column)?.Value ?? FormulaValue.Blank;
}
