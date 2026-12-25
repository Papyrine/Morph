/// <summary>
/// Some ranges of cells of one size with a criterion each, and perhaps another whose values are wanted
/// where all of the criteria hold: what COUNTIF, SUMIFS and the rest go through. Every cell of the ranges
/// has to have been worked out (<see cref="FormulaWorkbook.Settle"/>).
///
/// A criterion that asks for one number or text says itself which rows to look at, once its column has an
/// index; one that asks for more or less than an amount holds for one run of the rows once they are in order
/// (<see cref="OrderedRows"/>); and one set of criteria asked for again goes on from what it came to
/// (<see cref="ConditionalRun"/>).
/// </summary>
sealed class Conditions(FormulaEvaluator evaluator, IReadOnlyList<(FormulaArea Area, FormulaCriterion Criterion)> ranges, FormulaArea? values, int columns, ConditionalKind kind) :
    IConditionalRows
{
    readonly ColumnIndex?[] indexes = new ColumnIndex?[ranges.Count];
    readonly bool[] areWide = new bool[ranges.Count];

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
            areWide[index] = columns > 1 && IsOther(index) && evaluator.Wide(Within(ranges[index].Area, 0, rows)) != null;
        }

        if (values == null &&
            ranges.Count == 1 &&
            (Count(rows) ?? CountInColumns(rows)) is { } count)
        {
            tally.Matched = count;
            return tally;
        }

        var least = Fewest(0, rows, out var matching) >= 0 ? matching.Count : FewestAcross(0, rows)?.Count ?? rows;
        if (least > RangeRun.Short)
        {
            if (Ordered(rows) is { } ordered)
            {
                return ordered;
            }

            if (evaluator.Book.Memory.Conditional(Key) is { } run)
            {
                return run.Tally(this, rows);
            }
        }

        Add(0, rows, ref tally);
        return tally;
    }

    // The same from the rows in the order of a range that is asked for more or less than an amount: of the
    // ranges as they are, or as far down as they go on where they are others in every row.
    ConditionalTally? Ordered(int rows)
    {
        if (ranges.All(_ => _.Criterion.Limit == null))
        {
            return null;
        }

        // Where the ranges start somewhere else in every formula nothing is asked twice of them as they are.
        var above = Above();
        if (above == 0 &&
            In(0, rows, null).Tally(kind) is { } ordered)
        {
            return ordered;
        }

        var settled = Settled(above);
        return above > 0 || settled > rows ? In(above, settled, rows).Tally(kind) : null;
    }

    /// <summary>
    /// What so many rows come to where the formulas that ask the same are told apart by a value that is not to
    /// be there, or by where their ranges start.
    /// </summary>
    public ConditionalTally? Known(int rows)
    {
        if (rows <= RangeRun.Short)
        {
            return null;
        }

        var above = Above();
        if (above == 0 &&
            !Enumerable.Range(0, ranges.Count).Any(IsLeftOut))
        {
            return null;
        }

        return In(above, Settled(above), rows).Matched();
    }

    // How many rows further up than they are written the ranges can be taken from, as other formulas' start there.
    int Above()
    {
        var first = ranges[0].Area.FirstRow;
        var areas = ranges.Select(_ => _.Area);
        if (values is { } added)
        {
            areas = areas.Append(added);
        }

        var starts = areas.Select(_ => Within(_, 0, 1)).ToArray();
        var above = evaluator.Book.Memory.Above(new([.. starts.Select(_ => new OrderedKey.Part("start", _ with {FirstRow = _.FirstRow - first, LastRow = 0}))]), first);
        return above > 0 && Array.TrueForAll(starts, _ => _.FirstRow > above && evaluator.Book.IsSettled(_ with {FirstRow = _.FirstRow - above}))
            ? above
            : 0;
    }

    // How many rows of every range, from so many above it, have been worked out.
    int Settled(int above)
    {
        var settled = int.MaxValue;
        foreach (var (area, _) in ranges)
        {
            settled = Math.Min(settled, Settled(area));
        }

        if (values is { } added)
        {
            settled = Math.Min(settled, Settled(added));
        }

        return above + settled;
    }

    // How many rows of an area and what is under it have been worked out.
    int Settled(FormulaArea area) =>
        evaluator.Book.SettledTo(Within(area, 0, 1)) - area.FirstRow + 1;

    // The conditions on so many rows of the ranges from some above them, of which the formula reads so many from
    // its own first on, or all where that is null.
    OrderedConditions In(int above, int rows, int? read)
    {
        var conditions = new List<OrderedCondition>(ranges.Count);
        for (var index = 0; index < ranges.Count; index++)
        {
            var criterion = ranges[index].Criterion;
            var area = Within(ranges[index].Area, above, rows);
            conditions.Add(new(
                area,
                criterion.Test,
                criterion.Limit,
                new(criterion.Test.ToString(), area, (int) criterion.Kind, criterion.Number, criterion.Text),
                criterion.Matches,
                (cell, limit) => cell.Kind == limit.Kind ? cell : null,
                IsLeftOut(index) ? LeftOut(index, area) : null));
        }

        (int, int)? window = read is { } from ? (above * columns, (above + from) * columns) : null;
        if (values is not { } added)
        {
            return new(evaluator, conditions, [], () => Places(-above, rows - above), null, window);
        }

        var beside = Within(added, above, rows);
        return new(
            evaluator,
            conditions,
            [new("values", beside)],
            () => Places(-above, rows - above),
            _ => OrderedConditions.Value(evaluator.Book, beside, _),
            window);
    }

    // So many rows of an area as wide as they all are, from some above it.
    FormulaArea Within(FormulaArea area, int above, int rows) =>
        area with
        {
            FirstRow = area.FirstRow - above,
            LastRow = area.FirstRow - above + rows - 1,
            LastColumn = area.FirstColumn + columns - 1
        };

    // Whether a criterion asks for any other than one number or text, and an index knows where that stands.
    bool IsLeftOut(int index) =>
        (indexes[index] != null || areWide[index]) &&
        IsOther(index);

    bool IsOther(int index) =>
        ranges[index].Criterion is {Test: CriterionTest.NotEqual, Kind: CriterionKind.Number or CriterionKind.Text};

    // The places of an area with the number or the text that is not to be there. The text that reads as a number
    // is not the number, and so it is other than it.
    Func<int[]> LeftOut(int index, FormulaArea area) =>
        () =>
        {
            var criterion = ranges[index].Criterion;
            if (areWide[index])
            {
                return evaluator.Wide(area)!.Places(criterion.Kind == CriterionKind.Number
                    ? FormulaValue.FromNumber(criterion.Number)
                    : FormulaValue.FromText(criterion.Text));
            }

            var rows = criterion.Kind == CriterionKind.Number
                ? indexes[index]!.Rounded(criterion.Number, area.FirstRow, area.LastRow)
                : indexes[index]!.Words(criterion.Text, area.FirstRow, area.LastRow);
            var places = rows.ToArray();
            foreach (ref var place in places.AsSpan())
            {
                place -= area.FirstRow;
            }

            return places;
        };

    // The rows some criterion says itself it holds in, from one until another, counted from the first of them;
    // null when none does.
    int[]? Places(int from, int to)
    {
        var driver = Fewest(from, to, out var matching);
        if (driver < 0)
        {
            return FewestAcross(from, to) is var (across, _, index) ? index.Places(ranges[across].Criterion) : null;
        }

        var places = new int[matching.Count];
        var count = 0;
        foreach (var row in matching)
        {
            places[count++] = row - ranges[driver].Area.FirstRow - from;
        }

        return places;
    }

    // The range whose criterion says itself in which of some rows it holds, the fewest where several do; -1
    // when none does.
    int Fewest(int from, int to, out MatchingRows rows)
    {
        var fewest = -1;
        rows = default;
        for (var index = 0; index < ranges.Count; index++)
        {
            if (Matching(index, from, to, out var matching) &&
                (fewest < 0 || matching.Count < rows.Count))
            {
                fewest = index;
                rows = matching;
            }
        }

        return fewest;
    }

    // The same of ranges some columns wide, with how many places it holds in; null when none does.
    (int Driver, int Count, WideIndex Index)? FewestAcross(int from, int to)
    {
        if (columns == 1 ||
            to - from <= RangeRun.Short)
        {
            return null;
        }

        var fewest = default((int Driver, int Count, WideIndex Index)?);
        for (var index = 0; index < ranges.Count; index++)
        {
            if (ranges[index].Criterion.Test != CriterionTest.Equal ||
                evaluator.Wide(Within(ranges[index].Area, -from, to - from)) is not { } wide)
            {
                continue;
            }

            var before = wide.Work;
            var count = wide.Count(ranges[index].Criterion);
            evaluator.WentThrough(wide.Work - before);
            if (count is { } holding &&
                (fewest is not { } known || holding < known.Count))
            {
                fewest = (index, holding, wide);
            }
        }

        return fewest;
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
        var before = column.Work;
        var isFound = MatchingRows.TryFind(column, ranges[index].Criterion, rows.FirstRow, rows.LastRow, out matching);
        evaluator.WentThrough(column.Work - before);
        return isFound;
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
                var filled = evaluator.Tally(area, RangePart.Counts).Filled;
                return differs ? filled : all - filled;
            case CriterionKind.Empty:
                return all - evaluator.Tally(area, RangePart.Counts).Written;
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

    // The same of a range some columns wide, COUNTIF(B2:D9,B2): as many as in each of them, of which more is
    // known than of all together. Of one that is wide and not high there is little to know.
    long? CountInColumns(int rows)
    {
        if (columns == 1 ||
            rows <= RangeRun.Short ||
            rows < columns)
        {
            return null;
        }

        var (area, criterion) = ranges[0];
        var filled = Math.Clamp(Sheet(area).MaxColumn - area.FirstColumn + 1, 0, columns);
        var count = 0L;
        for (var index = 0; index < filled; index++)
        {
            var column = area.FirstColumn + index;
            count += new Conditions(evaluator, [(area with {FirstColumn = column, LastColumn = column}, criterion)], null, 1, kind).Within(rows).Matched;
        }

        if (criterion.Matches(FormulaValue.Blank))
        {
            count += (long) rows * (columns - filled);
        }

        return count;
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

    public void Add(int from, int to, ref ConditionalTally tally)
    {
        var driver = Fewest(from, to, out var rows);
        if (driver >= 0)
        {
            evaluator.WentThrough(rows.Count);
            foreach (var row in rows)
            {
                Add(row - ranges[driver].Area.FirstRow, 0, driver, ref tally);
            }

            return;
        }

        if (FewestAcross(from, to) is var (across, _, index) &&
            index.Places(ranges[across].Criterion) is { } places)
        {
            evaluator.WentThrough(places.Length);
            foreach (var place in places)
            {
                Add(from + place / columns, place % columns, across, ref tally);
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

        evaluator.WentThrough((long) (to - from) * columns);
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
