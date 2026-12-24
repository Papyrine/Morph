using System.Numerics;
using System.Runtime.InteropServices;

/// <summary>
/// Which places down the sheet the rows of a run stand in, for any run of some rows in an order of their own, as
/// a bit for each place. The rows down to every so many in the order are kept marked, and those of a run are the
/// ones that are marked at its one end and not at its other, with the few put right that are between an end and
/// the nearest that is kept.
/// </summary>
sealed class RankMarks
{
    // A row's bit is one of so many in a word.
    public const int Together = 64;

    // How many ends are kept at most. Each is a bit for every place, so together they are 32 bytes for each.
    const int most = 256;

    readonly int[] places;
    readonly int step;
    readonly int words;

    // One end after the other, from the one with no row; null where the order is that of the places, so that a
    // run of it is a run of them.
    readonly ulong[]? ends;

    /// <param name="places">For each row in the order its place.</param>
    public RankMarks(int[] places)
    {
        this.places = places;
        words = WordsFor(places.Length);
        if (IsInOrder(places))
        {
            return;
        }

        step = Math.Max(Together, places.Length / most + 1);
        ends = new ulong[(places.Length / step + 1) * words];
        for (var end = 1; end * step <= places.Length; end++)
        {
            var marked = End(end);
            End(end - 1).CopyTo(marked);
            Turn(marked, (end - 1) * step, end * step);
        }
    }

    /// <summary>How many words hold a bit for each of so many places.</summary>
    public static int WordsFor(int count) =>
        (count + Together - 1) / Together;

    /// <summary>Takes the mark off the places that are not marked among others too.</summary>
    public static void Keep(Span<ulong> marked, ReadOnlySpan<ulong> others)
    {
        var all = MemoryMarshal.Cast<ulong, Vector<ulong>>(marked);
        var rest = MemoryMarshal.Cast<ulong, Vector<ulong>>(others);
        for (var index = 0; index < all.Length; index++)
        {
            all[index] &= rest[index];
        }

        for (var index = all.Length * Vector<ulong>.Count; index < marked.Length; index++)
        {
            marked[index] &= others[index];
        }
    }

    /// <summary>How many places are marked.</summary>
    public static int Count(ReadOnlySpan<ulong> marked)
    {
        var count = 0;
        foreach (var word in marked)
        {
            count += BitOperations.PopCount(word);
        }

        return count;
    }

    static bool IsInOrder(int[] places)
    {
        for (var rank = 0; rank < places.Length; rank++)
        {
            if (places[rank] != rank)
            {
                return false;
            }
        }

        return true;
    }

    Span<ulong> End(int end) =>
        ends.AsSpan(end * words, words);

    // Marks the rows from one rank until another that are not marked, and takes the mark off those that are.
    void Turn(Span<ulong> marked, int from, int to)
    {
        foreach (var place in places.AsSpan(from, to - from))
        {
            marked[place / Together] ^= 1UL << (place % Together);
        }
    }

    /// <summary>Whether the order is that of the places.</summary>
    public bool AreInOrder => ends == null;

    /// <summary>Marks the places of the rows from one rank until another, and no others.</summary>
    public void Mark(int from, int to, Span<ulong> marked)
    {
        if (ends == null)
        {
            MarkPlaces(from, to, marked);
            return;
        }

        var (first, last) = (Nearest(from), Nearest(to));
        Differing(End(last), End(first), marked);
        Turn(marked, Math.Min(first * step, from), Math.Max(first * step, from));
        Turn(marked, Math.Min(last * step, to), Math.Max(last * step, to));
    }

    // The end kept that is nearest to a rank.
    int Nearest(int rank) =>
        Math.Min((rank + step / 2) / step, places.Length / step);

    static void Differing(ReadOnlySpan<ulong> left, ReadOnlySpan<ulong> right, Span<ulong> into)
    {
        var all = MemoryMarshal.Cast<ulong, Vector<ulong>>(into);
        var lefts = MemoryMarshal.Cast<ulong, Vector<ulong>>(left);
        var rights = MemoryMarshal.Cast<ulong, Vector<ulong>>(right);
        for (var index = 0; index < all.Length; index++)
        {
            all[index] = lefts[index] ^ rights[index];
        }

        for (var index = all.Length * Vector<ulong>.Count; index < into.Length; index++)
        {
            into[index] = left[index] ^ right[index];
        }
    }

    static void MarkPlaces(int from, int to, Span<ulong> marked)
    {
        marked.Clear();
        if (from >= to)
        {
            return;
        }

        var (first, last) = (from / Together, (to - 1) / Together);
        marked[first..(last + 1)].Fill(ulong.MaxValue);
        marked[first] &= ulong.MaxValue << (from % Together);
        marked[last] &= ulong.MaxValue >> (Together - 1 - (to - 1) % Together);
    }

    /// <summary>The place of the first row in the order that is among some marked ones, or of the last; some row has to be.</summary>
    public int Furthest(ReadOnlySpan<ulong> marked, bool last)
    {
        if (ends == null)
        {
            var word = last ? marked.LastIndexOfAnyExcept(0UL) : marked.IndexOfAnyExcept(0UL);
            return word * Together + (last ? BitOperations.Log2(marked[word]) : BitOperations.TrailingZeroCount(marked[word]));
        }

        // Where many are marked one is soon come to.
        var count = Math.Min(Together, places.Length);
        if ((last ? Last(marked, places.Length - count, places.Length) : First(marked, 0, count)) is var near and >= 0)
        {
            return near;
        }

        // From one end on some are marked and from the next none, or until one none and until the next some.
        var beyond = places.Length / step + 1;
        var (some, none) = last ? (0, beyond) : (beyond, 0);
        while (Math.Abs(some - none) > 1)
        {
            var middle = (some + none) / 2;
            if (IsAny(marked, End(middle), last))
            {
                some = middle;
            }
            else
            {
                none = middle;
            }
        }

        var end = Math.Min(Math.Max(some, none) * step, places.Length);
        return last ? Last(marked, some * step, end) : First(marked, none * step, end);
    }

    int First(ReadOnlySpan<ulong> marked, int from, int to)
    {
        for (var rank = from; rank < to; rank++)
        {
            if (IsMarked(marked, places[rank]))
            {
                return places[rank];
            }
        }

        return -1;
    }

    int Last(ReadOnlySpan<ulong> marked, int from, int to)
    {
        for (var rank = to - 1; rank >= from; rank--)
        {
            if (IsMarked(marked, places[rank]))
            {
                return places[rank];
            }
        }

        return -1;
    }

    static bool IsMarked(ReadOnlySpan<ulong> marked, int place) =>
        (marked[place / Together] >> (place % Together) & 1) != 0;

    // Whether some row is marked that is among others, or that is not.
    static bool IsAny(ReadOnlySpan<ulong> marked, ReadOnlySpan<ulong> others, bool isOutside)
    {
        for (var index = 0; index < marked.Length; index++)
        {
            if ((marked[index] & (isOutside ? ~others[index] : others[index])) != 0)
            {
                return true;
            }
        }

        return false;
    }
}
