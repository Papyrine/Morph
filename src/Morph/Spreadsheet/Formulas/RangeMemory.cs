using System.Runtime.InteropServices;

/// <summary>
/// What has been learnt of the ranges formulas read while a workbook is worked out, so that a formula
/// filled down thousands of rows does not read thousands of rows in each: without it a column of running
/// totals, or of lookups in one list, takes four times as long for twice the rows.
///
/// It is learnt of cells that have been worked out and will not change, so the answers are the ones reading
/// the range through would give, to the last bit. An array formula writes cells that are not its own, and
/// the next recalculation writes them all: either way everything is forgotten
/// (<see cref="FormulaWorkbook.Recalculate"/>).
/// </summary>
sealed class RangeMemory(FormulaWorkbook book)
{
    // A range asked for no more often than this is read through each time: a window that slides down a
    // column never starts twice at one place, and nothing would be had for what remembering it costs.
    const int seldom = 2;

    // To put a range's rows in order takes about as long as to go through them this many times.
    const int often = 16;

    // The same beside going through them as plain numbers, which takes that much less.
    const int veryOften = 256;

    // How many rows may be kept in order, some fifty bytes each: as many as a sheet has. Where two amounts are
    // different in every formula, and decimals added up, each of the one could otherwise come to keep the
    // whole column in the order of the other.
    const int room = 1 << 20;
    int held;

    // A range of so few rows is as well read through wherever it starts.
    const int shortest = 128;

    // How many times over the rows of some columns may be kept for ranges that start in different places. Three
    // formulas that each read what is left of a column, in every row, would otherwise come to keep it from
    // every row on.
    const int starts = 64;

    // How many cells may be kept of what formulas make of columns, some hundred and fifty bytes each.
    const int roomBeside = 1 << 18;
    int heldBeside;
    int columnsBeside;

    readonly Dictionary<RangeStart, (int Asked, RangeRun? Run)> runs = [];
    readonly Dictionary<RangeStart, long> kept = [];
    readonly Dictionary<RangeStart, (int Asked, Stretches? Known)> stretches = [];
    readonly Dictionary<ConditionalKey, ConditionalRun> conditionals = [];
    readonly Dictionary<OrderedKey, ConditionalRun> products = [];
    readonly Dictionary<OrderedKey, HeldNumbers> numbers = [];
    readonly Dictionary<OrderedKey, int> places = [];
    readonly Dictionary<OrderedKey, RangeTops> tops = [];
    readonly Dictionary<OrderedKey, (int Asked, PickedNumbers? Known)> picked = [];
    readonly Dictionary<OrderedKey, (int Asked, RememberedArray? Known)> arrays = [];
    readonly Dictionary<OrderedKey, (int Asked, MatchedRows? Known)> matched = [];
    readonly Dictionary<OrderedKey, (int Asked, OrderedRows? Known)> ordered = [];
    readonly Dictionary<OrderedKey, (int Asked, OrderedSets? Known)> sets = [];
    readonly Dictionary<OrderedKey, (int Asked, SizedNumbers? Known)> sized = [];
    readonly Dictionary<OrderedKey, (int Asked, RowCounts? Known)> counts = [];
    readonly Dictionary<OrderedKey, (int Asked, double[]? Known)> compared = [];
    readonly Dictionary<OrderedKey, (int Asked, DistinctRows? Known)> distinct = [];
    readonly Dictionary<OrderedKey, (int Asked, ProductTerms? Known)> terms = [];
    readonly Dictionary<(FormulaArea, FormulaArea), PairedMoments?> moments = [];
    readonly Dictionary<OrderedKey, (double First, HashSet<double>? More)> factors = [];
    readonly Dictionary<OrderedKey, (long Asked, int Column)> derived = [];
    readonly List<FormulaColumn> columns = [];
    readonly Stack<List<double>> lists = [];

    public void Forget()
    {
        runs.Clear();
        kept.Clear();
        stretches.Clear();
        conditionals.Clear();
        products.Clear();
        numbers.Clear();
        places.Clear();
        picked.Clear();
        arrays.Clear();
        tops.Clear();
        matched.Clear();
        ordered.Clear();
        sets.Clear();
        sized.Clear();
        counts.Clear();
        compared.Clear();
        distinct.Clear();
        terms.Clear();
        moments.Clear();
        factors.Clear();
        derived.Clear();
        book.ForgetBeside();
        held = 0;
        heldBeside = 0;
        columnsBeside = 0;
        foreach (var column in columns)
        {
            column.Forget();
        }

        columns.Clear();
    }

    /// <summary>
    /// What there is to know of the ranges that start where an area does, or null while it is better read
    /// through. Its cells have to have been worked out (<see cref="FormulaWorkbook.Settle"/>).
    /// </summary>
    public RangeRun? Run(FormulaArea area, RangeFilter filter = RangeFilter.None)
    {
        if (IsShort(area))
        {
            return null;
        }

        var sheet = book.Sheets[area.Sheet];
        var start = new RangeStart(area.Sheet, area.FirstRow, area.FirstColumn, Math.Min(area.LastColumn, sheet.MaxColumn), filter);
        ref var known = ref CollectionsMarshal.GetValueRefOrAddDefault(runs, start, out _);
        if (known.Asked < seldom)
        {
            known.Asked++;
            return null;
        }

        if (known.Run == null)
        {
            ref var rows = ref CollectionsMarshal.GetValueRefOrAddDefault(kept, start with {FirstRow = 0}, out _);
            if (rows > (long) starts * sheet.MaxRow)
            {
                return null;
            }

            rows += Math.Min(area.LastRow, sheet.MaxRow) - area.FirstRow;
            known.Run = new(sheet, start);
        }

        return known.Run;
    }

    /// <summary>
    /// What there is to know of the ranges in the columns of an area, wherever they start, or null while it is
    /// better read through, or is one of those that start in one place (<see cref="Run"/>). A place in it is a
    /// row, and the area's cells have to have been worked out.
    /// </summary>
    public Stretches? Stretches(FormulaArea area, RangeFilter filter)
    {
        if (IsShort(area))
        {
            return null;
        }

        var sheet = book.Sheets[area.Sheet];
        var lastColumn = Math.Min(area.LastColumn, sheet.MaxColumn);
        var start = new RangeStart(area.Sheet, area.FirstRow, area.FirstColumn, lastColumn, filter);
        if (Math.Min(area.LastRow, sheet.MaxRow) - area.FirstRow < shortest ||
            (runs.TryGetValue(start, out var running) && running.Run != null))
        {
            return null;
        }

        ref var known = ref CollectionsMarshal.GetValueRefOrAddDefault(stretches, start with {FirstRow = 0}, out _);
        if (known.Asked < often)
        {
            known.Asked++;
            return null;
        }

        return known.Known ??= new(sheet.MaxRow + 1, (int from, int to, ref RangeTally tally, List<double>? numbers) =>
        {
            var last = -1;
            foreach (var cell in sheet.In(from, area.FirstColumn, to - 1, lastColumn))
            {
                if (sheet.LeavesOut(cell, filter))
                {
                    continue;
                }

                tally.Add(cell);
                if (cell.Value.IsNumber)
                {
                    last = cell.Row;
                    numbers?.Add(cell.Value.Number);
                }
            }

            return last;
        });
    }

    /// <summary>
    /// The numbers in the columns of an area by their size, for a range that starts wherever it does, or null while
    /// they are better put in order for it alone. All that is in the columns has to have been worked out, and not
    /// the area's cells alone.
    /// </summary>
    public SizedNumbers? Sized(FormulaArea area)
    {
        if (IsShort(area))
        {
            return null;
        }

        // The ones that start in one row are the run's to put in order.
        var sheet = book.Sheets[area.Sheet];
        var start = new RangeStart(area.Sheet, area.FirstRow, area.FirstColumn, Math.Min(area.LastColumn, sheet.MaxColumn), RangeFilter.None);
        if (runs.TryGetValue(start, out var running) &&
            running.Run != null)
        {
            return null;
        }

        var all = area with
        {
            FirstRow = 1,
            LastRow = sheet.MaxRow,
            LastColumn = start.LastColumn
        };
        if (Math.Min(area.LastRow, sheet.MaxRow) - area.FirstRow < shortest)
        {
            return null;
        }

        return SizedIn(all);
    }

    /// <summary>The same for a range of one column that starts wherever it does, however few rows it has.</summary>
    public SizedNumbers? SizedBeside(FormulaArea area) =>
        SizedIn(area with {FirstRow = 1, LastRow = book.Sheets[area.Sheet].MaxRow});

    SizedNumbers? SizedIn(FormulaArea all)
    {
        if (!book.IsSettled(all))
        {
            return null;
        }

        var sheet = book.Sheets[all.Sheet];
        return Learnt(
            sized,
            new([new("by size", all)]),
            often,
            () =>
            {
                var rows = new List<int>();
                var numbers = new List<double>();
                foreach (var cell in sheet.In(all.FirstRow, all.FirstColumn, all.LastRow, all.LastColumn))
                {
                    if (cell.Value.IsNumber)
                    {
                        rows.Add(cell.Row);
                        numbers.Add(cell.Value.Number);
                    }
                }

                return new(rows, numbers);
            },
            _ => _.Count);
    }

    /// <summary>
    /// How many rows of some columns meet the criteria that stand in others, or the one there is for all, null while
    /// they are better counted. All that is in the columns has to have been worked out.
    /// </summary>
    public RowCounts? Counts(IReadOnlyList<FormulaArea> ranges, IReadOnlyList<ProductOperand> criteria) =>
        Learnt(
            counts,
            new([
                .. ranges.Select(_ => new OrderedKey.Part("counted", _)),
                .. criteria.Select(_ => _.Area is { } area ? new("by", area) : OrderedKey.Part.Of("by", _.Single))
            ]),
            seldom,
            () =>
            {
                var indexes = ranges.Select(Indexed).ToArray();
                var rows = ranges.Min(_ => _.LastRow);
                return RowCounts.Make(
                    rows,
                    [.. criteria.Select(Criteria)],
                    (range, criterion) => indexes[range] is { } index && MatchingRows.TryFind(index, criterion, 1, rows, out var found)
                        ? found.ToSpan().ToArray()
                        : null,
                    (range, row) => Value(ranges[range], row));
            },
            _ => _.Count);

    /// <summary>
    /// Whether a comparison with one value holds in each row of a column, as a number, null while it is better asked of
    /// each. All that is in the column has to have been worked out.
    /// </summary>
    public double[]? Compared(string op, FormulaArea all, FormulaValue single) =>
        Learnt(
            compared,
            new([OrderedKey.Part.Of(op, single, all)]),
            seldom,
            () =>
            {
                var held = new double[all.LastRow];
                for (var row = 1; row <= held.Length; row++)
                {
                    held[row - 1] = NumberArrays.Holds(op, FormulaCoercion.Compare(Value(all, row), single));
                }

                return held;
            },
            _ => _.Length);

    /// <summary>
    /// The place MATCH finds the value of each row of a column in, from the first row of a range in another to the last
    /// row there is, on the same terms: 0 for nowhere, and less for a value that is not looked for so.
    /// </summary>
    public double[]? Placed(FormulaArea all, FormulaArea range) =>
        Learnt(
            compared,
            new([new("value", all), new("place", range)]),
            seldom,
            () =>
            {
                if (Indexed(range) is not { } index)
                {
                    return null;
                }

                var found = new double[all.LastRow];
                for (var row = 1; row <= found.Length; row++)
                {
                    // A blank cell's value is 0 to it.
                    var value = Value(all, row);
                    var isText = value.IsText && !value.Text.AsSpan().ContainsAny('*', '?', '~');
                    if (!isText &&
                        !value.IsNumber &&
                        !value.IsBlank)
                    {
                        found[row - 1] = -1;
                        continue;
                    }

                    var rows = isText
                        ? index.Texts(value.Text, range.FirstRow, range.LastRow)
                        : index.Numbers(value.IsBlank ? 0 : value.Number, range.FirstRow, range.LastRow);
                    found[row - 1] = rows.IsEmpty ? 0 : rows[0] - range.FirstRow + 1;
                }

                return found;
            },
            _ => _.Length);

    // The criteria in the rows of a column from the first on, or the one there is.
    FormulaCriterion[] Criteria(ProductOperand operand)
    {
        if (operand.Area is not { } area)
        {
            return [FormulaCriterion.Parse(operand.Single, book.DateSystem)];
        }

        var criteria = new FormulaCriterion[area.LastRow];
        for (var row = 1; row <= criteria.Length; row++)
        {
            criteria[row - 1] = FormulaCriterion.Parse(Value(area, row), book.DateSystem);
        }

        return criteria;
    }

    FormulaValue Value(FormulaArea area, int row) =>
        book.Sheets[area.Sheet].Find(row, area.FirstColumn)?.Value ?? FormulaValue.Blank;

    // Where the values of a column stand, however seldom it has been asked for. One without cells has none.
    ColumnIndex? Indexed(FormulaArea area)
    {
        if (book.Sheets[area.Sheet].Column(area.FirstColumn) is not { } column)
        {
            return null;
        }

        if (column.Asked == 0)
        {
            columns.Add(column);
        }

        column.Asked = Math.Max(column.Asked, seldom);
        return column.Index ??= new(column, book.DateSystem);
    }

    /// <summary>
    /// Which rows of some columns are the same, or null while they are better told apart for the range alone. All that
    /// is in the columns has to have been worked out.
    /// </summary>
    public DistinctRows? Distinct(FormulaArea all, Func<FormulaValue[,]> values) =>
        Learnt(distinct, new([new("distinct", all)]), seldom, () => new(values()), _ => _.Count);

    /// <summary>
    /// Where the values stand in the column an area is of, or null while it is better gone through. As
    /// with <see cref="Run"/>, the area's cells have to have been worked out.
    /// </summary>
    public ColumnIndex? Index(FormulaArea area)
    {
        if (AskedOften(area) is not { } column)
        {
            return null;
        }

        return column.Index ??= new(column, book.DateSystem);
    }

    /// <summary>The numbers of an area one column wide, 0 for a cell with none, on the same terms.</summary>
    public ReadOnlyMemory<double>? Numbers(FormulaArea area)
    {
        if (AskedOften(area) is not { } column)
        {
            return null;
        }

        column.Numbers ??= new(column, book.Sheets[area.Sheet].MaxRow);
        return column.Numbers.Rows(area.FirstRow, area.LastRow);
    }

    FormulaColumn? AskedOften(FormulaArea area)
    {
        if (area.FirstColumn != area.LastColumn ||
            IsShort(area) ||
            book.Sheets[area.Sheet].Column(area.FirstColumn) is not { } column)
        {
            return null;
        }

        if (column.Asked >= seldom)
        {
            return column;
        }

        if (column.Asked == 0)
        {
            columns.Add(column);
        }

        column.Asked++;
        return null;
    }

    /// <summary>What a set of criteria has come to so far, for the next formula that asks the same; null when nothing is remembered.</summary>
    public ConditionalRun? Conditional(ConditionalKey key)
    {
        if (!book.Remembers)
        {
            return null;
        }

        ref var run = ref CollectionsMarshal.GetValueRefOrAddDefault(conditionals, key, out _);
        return run ??= new();
    }

    /// <summary>The same for a SUMPRODUCT, by all it asks but for how far down its ranges go.</summary>
    public ConditionalRun Product(OrderedKey key)
    {
        ref var run = ref CollectionsMarshal.GetValueRefOrAddDefault(products, key, out _);
        return run ??= new();
    }

    /// <summary>The numbers a SUMPRODUCT adds up, on the same terms, where each formula multiplies them by one of its own.</summary>
    public HeldNumbers Held(OrderedKey key)
    {
        ref var known = ref CollectionsMarshal.GetValueRefOrAddDefault(numbers, key, out _);
        return known ??= new();
    }

    /// <summary>The place that something looked for among some comparisons is in.</summary>
    public int Place(OrderedKey key, Func<int> find)
    {
        if (!places.TryGetValue(key, out var place))
        {
            places[key] = place = find();
        }

        return place;
    }

    /// <summary>The numbers an IF picks in an array formula.</summary>
    public PickedNumbers? Picked(OrderedKey key, Func<PickedNumbers?> pick) =>
        Learnt(picked, key, seldom, pick, _ => _.Count);

    /// <summary>The array that operators make of ranges in an array formula.</summary>
    public RememberedArray? Array(OrderedKey key, Func<RememberedArray?> make) =>
        Learnt(arrays, key, seldom, make, _ => _.Values.Array.Length);

    /// <summary>
    /// The column that holds what a function or an operator comes to in each row, and the sheet it is in
    /// (<see cref="FormulaWorkbook.Beside"/>), or null while it is better worked out: until formulas have asked for it
    /// in as many rows as go twice through all there are.
    /// </summary>
    public (int Sheet, int Column)? Derived(OrderedKey key, int asked, int rows, Func<FormulaValue[,]?> work)
    {
        derived.TryGetValue(key, out var known);
        if (known.Asked > (long) seldom * rows)
        {
            return known.Column > 0 ? (book.Beside.Index, known.Column) : null;
        }

        known.Asked += asked;
        if (known.Asked > (long) seldom * rows &&
            heldBeside + rows <= roomBeside &&
            work() is { } values)
        {
            known.Column = ++columnsBeside;
            heldBeside += rows;
            var sheet = book.Beside;
            for (var row = 0; row < rows; row++)
            {
                if (values[row, 0] is {IsBlank: false} value)
                {
                    sheet.Add(row + 1, known.Column).Value = value;
                }
            }
        }

        derived[key] = known;
        return known.Column > 0 ? (book.Beside.Index, known.Column) : null;
    }

    /// <summary>
    /// How many rows above the one that some columns' ranges start in the others have begun to, so that all of
    /// them can be taken from there; none where many start in the very same row, and need not be.
    /// </summary>
    public int Above(OrderedKey ranges, int firstRow)
    {
        if (!book.Remembers)
        {
            return 0;
        }

        if (!tops.TryGetValue(ranges, out var known))
        {
            tops[ranges] = known = new();
        }

        return known.Add(firstRow) > often ? 0 : firstRow - known.Highest;
    }

    /// <summary>The rows a set of conditions holds for, with nothing said of the values that are not to be there.</summary>
    public MatchedRows? Matched(OrderedKey key, Func<MatchedRows?> match) =>
        Learnt(matched, key, seldom, match, _ => _.Count);

    /// <summary>
    /// The rows a set of conditions holds for in the order of the range whose amounts are left out of it, or
    /// null while they are better gone through (<see cref="OrderedConditions"/>), as they are for longer where
    /// that can be done in plain numbers.
    /// </summary>
    public OrderedRows? Ordered(OrderedKey key, Func<OrderedRows?> order, bool isPlain) =>
        Learnt(ordered, key, isPlain ? veryOften : often, order, _ => _.Count);

    /// <summary>The same in the order of several ranges at once.</summary>
    public OrderedSets? Sets(OrderedKey key, Func<OrderedSets?> order) =>
        Learnt(sets, key, often, order, _ => _.Count * _.Orders * 2);

    /// <summary>
    /// What a SUMPRODUCT adds up for each row where its conditions hold, one number where it is the same for
    /// all; null as well when it cannot be worked out in numbers.
    /// </summary>
    public ProductTerms? Terms(OrderedKey key, Func<ProductTerms?> work) =>
        Learnt(terms, key, seldom, work, _ => _.Length / 8);

    /// <summary>
    /// Whether what a SUMPRODUCT multiplies by is the formula's own, another in each, rather than one that all
    /// have, or some dozen in turn: a rate in a cell of its own belongs to what is added up for each row.
    /// </summary>
    public bool IsOwn(OrderedKey others, double factor)
    {
        if (!book.Remembers)
        {
            return false;
        }

        // Most of what is asked for is asked for once, or always with the one factor.
        ref var known = ref CollectionsMarshal.GetValueRefOrAddDefault(factors, others, out var isKnown);
        if (!isKnown ||
            (known.More == null && known.First == factor))
        {
            known.First = factor;
            return false;
        }

        known.More ??= [];
        return known.More.Count >= often ||
               (known.More.Add(factor) && known.More.Count >= often);
    }

    // What a formula is given of what it asks for, which is learnt once it has been asked for more than so many
    // times. What could not be learnt, or found no room, is not tried again.
    TKnown? Learnt<TKnown>(Dictionary<OrderedKey, (int Asked, TKnown? Known)> all, OrderedKey key, int least, Func<TKnown?> learn, Func<TKnown, int> size)
        where TKnown : class
    {
        if (!book.Remembers)
        {
            return null;
        }

        all.TryGetValue(key, out var known);
        if (known.Asked > least)
        {
            return known.Known;
        }

        known.Asked++;
        if (known.Asked > least &&
            held < room)
        {
            known.Known = learn();
            held += known.Known is { } learnt ? size(learnt) : 0;
        }

        all[key] = known;
        return known.Known;
    }

    bool IsShort(FormulaArea area) =>
        !book.Remembers ||
        area.Sheet < 0 ||
        area.Sheet >= book.Sheets.Count ||
        Math.Min(area.LastRow, book.Sheets[area.Sheet].MaxRow) - area.FirstRow < RangeRun.Short;

    /// <summary>
    /// What there is to know of the numbers of two ranges in pairs, for the next formula that asks for the same two, as
    /// each of a column's FORECASTs does. All that is in them has to have been worked out.
    /// </summary>
    public PairedMoments? Moments((FormulaArea First, FormulaArea Second) areas, Func<PairedMoments?> work)
    {
        if (moments.TryGetValue(areas, out var known))
        {
            return known;
        }

        var found = work();

        // Not an error, which is told by reading them.
        if (found != null &&
            book.Remembers)
        {
            moments[areas] = found;
        }

        return found;
    }

    /// <summary>A list for a formula to put a range's numbers in, to be handed back once it is done.</summary>
    public List<double> Rent()
    {
        if (lists.TryPop(out var list))
        {
            return list;
        }

        return [];
    }

    public void Return(List<double> list)
    {
        list.Clear();
        lists.Push(list);
    }
}
