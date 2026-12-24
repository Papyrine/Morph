/// <summary>
/// The array that operators make of some ranges and values in an array formula, <c>A2:A9&amp;B2:B9</c>, the same in
/// every formula that has the same ones (<see cref="RangeMemory.Array"/>), and where each value stands in it: what
/// a lookup by two columns at once goes along.
/// </summary>
sealed class RememberedArray(FormulaValue values, IReadOnlyList<OrderedKey.Part> parts)
{
    Dictionary<double, (int First, int Last)>? numbers;
    Dictionary<string, (int First, int Last)>? texts;
    Dictionary<string, (int First, int Last)>? words;

    public FormulaValue Values { get; } = values;

    /// <summary>What it was made of, as parts of a key.</summary>
    public IReadOnlyList<OrderedKey.Part> Parts { get; } = parts;

    /// <summary>
    /// The place of the first value that is the same number, to its last bit, or the last; -1 when none is. The
    /// places are counted along the rows.
    /// </summary>
    public int Number(double wanted, bool last) =>
        Place(numbers ??= Fill<double>(null, _ => _.IsNumber, _ => _.Number), wanted, last);

    /// <summary>The same for a text, letter by letter but for their case.</summary>
    public int Text(string wanted, bool last) =>
        Place(texts ??= Fill(StringComparer.OrdinalIgnoreCase, _ => _.IsText, _ => _.Text), wanted, last);

    /// <summary>The same for a text as <c>=</c> has it (<see cref="ColumnIndex.Words"/>).</summary>
    public int Word(string wanted, bool last) =>
        Place(words ??= Fill(StringComparer.InvariantCultureIgnoreCase, _ => _.IsText, _ => _.Text), wanted, last);

    static int Place<TKey>(Dictionary<TKey, (int First, int Last)> places, TKey wanted, bool last)
        where TKey : notnull
    {
        if (!places.TryGetValue(wanted, out var found))
        {
            return -1;
        }

        return last ? found.Last : found.First;
    }

    Dictionary<TKey, (int First, int Last)> Fill<TKey>(IEqualityComparer<TKey>? comparer, Func<FormulaValue, bool> isOne, Func<FormulaValue, TKey> key)
        where TKey : notnull
    {
        var places = new Dictionary<TKey, (int First, int Last)>(comparer);
        var place = 0;
        foreach (var value in Values.Array)
        {
            if (isOne(value))
            {
                ref var found = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(places, key(value), out var exists);
                found = (exists ? found.First : place, place);
            }

            place++;
        }

        return places;
    }
}
