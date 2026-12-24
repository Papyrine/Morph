/// <summary>
/// Some rows in the order of what one column holds in them, with what stands beside each in another. The
/// rows where the column is over an amount, or under one, are then a run of them that ends at one end of the
/// order, found by halving; and what stands beside them comes from what was worked out for all such runs at
/// once. So a formula that asks for another amount in every row costs little in each.
///
/// Values are taken for the same as <see cref="FormulaCoercion.Compare"/> takes them, numbers to fifteen
/// digits, which leaves them in one order. How many there are, the least, the largest and the first error do
/// not go by the order they are come to in. A sum does: see <see cref="Sum"/>.
/// </summary>
sealed class OrderedRows
{
    // What each run from one end comes to, from the first row on and from the last back.
    readonly double[]?[] least = new double[]?[2];
    readonly double[]?[] most = new double[]?[2];
    readonly int[]?[] counts = new int[]?[2];
    readonly int[]?[] errors = new int[]?[2];
    readonly RowOrderSums?[] sums = new RowOrderSums?[2];

    readonly FormulaValue[] keys;

    // For each row in order its place down the sheet.
    readonly int[] places;

    // What stands beside each row, down the sheet, where some of it is not a number.
    readonly FormulaValue[]? values;

    double[]? whole;
    bool isWholeKnown;

    // The rows gone through for runs that reach neither end.
    long goneThrough;

    /// <param name="keys">What the rows are put in order of, down the sheet: none blank and none an error.</param>
    /// <param name="values">What stands beside each, or nothing at all.</param>
    public OrderedRows(List<FormulaValue> keys, List<FormulaValue> values)
    {
        this.keys = [.. keys];
        places = new int[keys.Count];
        for (var index = 0; index < places.Length; index++)
        {
            places[index] = index;
        }

        Array.Sort(this.keys, places, Comparer<FormulaValue>.Create(FormulaCoercion.Compare));
        if (values.Count == 0)
        {
            return;
        }

        Numbers = [.. values.Select(_ => _.IsNumber ? _.Number : 0)];
        if (!values.TrueForAll(_ => _.IsNumber))
        {
            this.values = [.. values];
            HasErrors = values.Exists(_ => _.IsError);
        }
    }

    public int Count => keys.Length;

    /// <summary>Whether there is an error among what is beside the rows, which is then what a sum of it comes to.</summary>
    public bool HasErrors { get; }

    /// <summary>Whether what is beside the rows is all numbers.</summary>
    public bool AreNumbers => values == null;

    /// <summary>How many rows have been gone through for what was asked so far, or what is as good as one.</summary>
    public long Work => goneThrough + (sums[0]?.Work ?? 0) + (sums[1]?.Work ?? 0);

    public ReadOnlySpan<int> Places => places;

    /// <summary>For each place down the sheet, where in the order it is.</summary>
    [field: AllowNull]
    public int[] Ranks
    {
        get
        {
            if (field == null)
            {
                field = new int[places.Length];
                for (var index = 0; index < places.Length; index++)
                {
                    field[places[index]] = index;
                }
            }

            return field;
        }
    }

    /// <summary>The numbers beside the rows, down the sheet, 0 for anything else; null where nothing is.</summary>
    public double[]? Numbers { get; }

    /// <summary>
    /// Whether what is beside the rows comes to the same added up in any order: numbers that are all a count of
    /// one power of two, the counts no more altogether than a double holds, so that no sum of any of them is
    /// ever rounded. Whole numbers are, and halves and quarters, and an amount in cents is not.
    /// </summary>
    public bool IsWhole
    {
        get
        {
            if (!isWholeKnown)
            {
                isWholeKnown = true;
                if (!HasErrors &&
                    Numbers != null &&
                    AreWhole(Numbers))
                {
                    whole = new double[Count + 1];
                    for (var index = 0; index < Count; index++)
                    {
                        whole[index + 1] = whole[index] + Numbers[places[index]];
                    }
                }
            }

            return whole != null;
        }
    }

    static bool AreWhole(double[] numbers)
    {
        var unit = int.MaxValue;
        var size = 0d;
        foreach (var number in numbers)
        {
            if (number == 0)
            {
                continue;
            }

            // The power of two of the last digit that is not 0; a double's exponent counts its first.
            var bits = BitConverter.DoubleToInt64Bits(number);
            var exponent = (int) (bits >> 52) & 0x7FF;
            var digits = bits & 0xFFFFFFFFFFFFF;
            if (exponent > 0)
            {
                digits |= 1L << 52;
            }

            unit = Math.Min(unit, Math.Max(exponent, 1) - 1075 + (int) long.TrailingZeroCount(digits));
            size += Math.Abs(number);
        }

        // The sizes have themselves been added without rounding as long as they come to less than this.
        return size == 0 ||
               size < Math.ScaleB(1, unit + 53);
    }

    /// <summary>The run a comparison with a value holds for, from its first row until the one after its last.</summary>
    public (int From, int To) Holding(CriterionTest test, FormulaValue value) =>
        test switch
        {
            CriterionTest.Less => (0, Under(value, false)),
            CriterionTest.LessOrEqual => (0, Under(value, true)),
            CriterionTest.Greater => (Under(value, true), Count),
            _ => (Under(value, false), Count)
        };

    // How many are less than a value, or no more than it.
    int Under(FormulaValue value, bool same)
    {
        var low = 0;
        var high = keys.Length;
        while (low < high)
        {
            var middle = (low + high) / 2;
            var order = FormulaCoercion.Compare(keys[middle], value);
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

    /// <summary>What stands beside the rows of a run, as far as a function wants to know it.</summary>
    public RangeTally Values(int from, int to, ConditionalKind kind)
    {
        if (from >= to ||
            kind == ConditionalKind.Count)
        {
            return default;
        }

        if (HasErrors)
        {
            var first = Come(errors, from, to, int.MaxValue, (known, place) => values![place].IsError ? Math.Min(known, place) : known);
            if (first < int.MaxValue)
            {
                return RangeTally.Failed(values![first].Error);
            }
        }

        var count = values == null
            ? to - from
            : Come(counts, from, to, 0, (known, place) => values[place].IsNumber ? known + 1 : known);
        if (count == 0)
        {
            return default;
        }

        return kind switch
        {
            ConditionalKind.Min => RangeTally.Of(count, least: Come(least, from, to, double.PositiveInfinity, (known, place) => IsNumber(place) ? Math.Min(known, Numbers![place]) : known)),
            ConditionalKind.Max => RangeTally.Of(count, most: Come(most, from, to, double.NegativeInfinity, (known, place) => IsNumber(place) ? Math.Max(known, Numbers![place]) : known)),
            _ => RangeTally.Of(count, sum: Sum(from, to))
        };
    }

    bool IsNumber(int place) =>
        values == null ||
        values[place].IsNumber;

    // What the rows of a run come to, one after the other in any order. Every run that reaches either end is
    // worked out the first time one is asked for; one that reaches neither is gone through.
    T Come<T>(T[]?[] known, int from, int to, T none, Func<T, int, T> add)
    {
        if (from == 0)
        {
            var upTo = known[0];
            if (upTo == null)
            {
                known[0] = upTo = new T[Count + 1];
                upTo[0] = none;
                for (var index = 0; index < Count; index++)
                {
                    upTo[index + 1] = add(upTo[index], places[index]);
                }
            }

            return upTo[to];
        }

        if (to == Count)
        {
            var onFrom = known[1];
            if (onFrom == null)
            {
                known[1] = onFrom = new T[Count + 1];
                onFrom[Count] = none;
                for (var index = Count - 1; index >= 0; index--)
                {
                    onFrom[index] = add(onFrom[index + 1], places[index]);
                }
            }

            return onFrom[from];
        }

        goneThrough += to - from;
        var total = none;
        for (var index = from; index < to; index++)
        {
            total = add(total, places[index]);
        }

        return total;
    }

    /// <summary>
    /// What the numbers beside the rows of a run come to added down the sheet, to the last bit, and not in the
    /// order the rows are in. Where they come to the same in any order (<see cref="IsWhole"/>) that is the
    /// difference of two runs from the first row. Otherwise it is left to <see cref="RowOrderSums"/> where the
    /// run reaches either end, and is added up where it does not.
    /// </summary>
    double Sum(int from, int to)
    {
        if (IsWhole)
        {
            return whole![to] - whole[from];
        }

        if (from == 0)
        {
            return (sums[0] ??= new(Numbers!, places, false)).First(to, Ranks);
        }

        if (to == Count)
        {
            return (sums[1] ??= new(Numbers!, places, true)).First(Count - from, Ranks);
        }

        // To put a few places in order is quicker than going through every one.
        var count = to - from;
        if (count > Count / 8)
        {
            goneThrough += Count;
            return RowOrderSums.Add(Numbers!, Ranks, from, to);
        }

        goneThrough += count;
        var run = ArrayPool<int>.Shared.Rent(count);
        places.AsSpan(from, count).CopyTo(run);
        run.AsSpan(0, count).Sort();
        var total = 0d;
        foreach (var place in run.AsSpan(0, count))
        {
            total += Numbers![place];
        }

        ArrayPool<int>.Shared.Return(run);
        return total;
    }
}
