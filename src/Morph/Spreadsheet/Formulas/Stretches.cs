using System.Numerics;
using System.Runtime.InteropServices;

/// <summary>
/// What any run of some values one after the other comes to, wherever it starts and ends: a total of what is
/// left, <c>SUM(A2:A$9)</c>, which starts in another row in each, or a long window that slides down. The
/// values are taken in stretches, each made of two of half its length, so a run is a few stretches and what is
/// over at its ends, and the sum is still the one adding it up from the first to the last gives
/// (<see cref="SumStep"/>).
///
/// A stretch is read when a run that holds the whole of it is asked for. So where the values are those of
/// cells, one is only ever read of cells that have been worked out.
/// </summary>
sealed class Stretches
{
    /// <summary>
    /// Goes on with a tally through the values from one place until another, and puts the numbers among them in
    /// a list where one is given. What it gives back is the place of the last number, -1 where there is none.
    /// </summary>
    public delegate int Reader(int from, int to, ref RangeTally tally, List<double>? numbers);

    // So many places are as well read as looked up.
    const int together = 32;

    // To look at a stretch takes as long as reading so many.
    const int look = 2;

    readonly int count;
    readonly Reader read;

    // The first, at 1, is all of the places, and the halves of the one at n are at 2n and 2n + 1.
    readonly Stretch[] stretches;
    readonly int leaves;

    // The numbers of the leaf read last.
    readonly List<double> numbers = [];

    /// <param name="count">How many values there are, counted from 0.</param>
    /// <param name="read">What reads some of them.</param>
    public Stretches(int count, Reader read)
    {
        this.count = count;
        this.read = read;
        leaves = (int) BitOperations.RoundUpToPowerOf2((uint) (count + together - 1) / together);
        stretches = new Stretch[leaves * 2];
    }

    /// <summary>How many stretches have been looked at so far, as many times over as values could have been read.</summary>
    public long Work { get; private set; }

    /// <summary>Goes on with a tally through the values from one place until another.</summary>
    public void Add(int from, int to, RangePart part, ref RangeTally tally)
    {
        // What SUM comes to goes by the last number and the sum before it (RangeTally.Total), so that one is
        // added by itself.
        if (part == RangePart.Sum &&
            LastNumber(from, to) is var last and >= 0)
        {
            Go(from, last, part, ref tally);
            read(last, last + 1, ref tally, null);
            from = last + 1;
        }

        Go(from, to, part, ref tally);
    }

    // The place of the stretch of so many leaves that starts with one of them.
    int IndexOf(int leaf, int size) =>
        (leaves + leaf) / size;

    void Go(int from, int to, RangePart part, ref RangeTally tally)
    {
        var start = from;
        while (from < to)
        {
            if (from % together != 0 ||
                to - from < together)
            {
                var end = Math.Min(to, (from / together + 1) * together);
                read(from, end, ref tally, null);
                from = end;
                continue;
            }

            // The longest stretch that starts here and does not go too far, or the first part of it where it
            // has not been read or adds to such a sum what is not known.
            var leaf = from / together;
            var size = 1;
            while ((leaf & size) == 0 &&
                   from + 2 * size * together <= to)
            {
                size *= 2;
            }

            while (!TryAdd(IndexOf(leaf, size), part, ref tally))
            {
                if (size == 1)
                {
                    AddLeaf(leaf, part, ref tally);
                    break;
                }

                size /= 2;
            }

            // A second half finishes the stretch it is half of, which can be told from its halves from now on.
            leaf += size;
            from = leaf * together;
            for (var index = IndexOf(leaf - size, size); (index & 1) == 1 && (leaf - 2 * size) * together >= start; index /= 2)
            {
                stretches[index / 2].Join(stretches[index - 1], stretches[index]);
                size *= 2;
            }
        }
    }

    bool TryAdd(int index, RangePart part, ref RangeTally tally)
    {
        Work += look;
        return stretches[index].IsRead &&
               tally.TryAdd(stretches[index], part);
    }

    // Adds a leaf's numbers one after the other, and finds what they do to such a sum for the next time.
    void AddLeaf(int leaf, RangePart part, ref RangeTally tally)
    {
        ReadLeaf(leaf);
        ref var stretch = ref stretches[leaves + leaf];
        var added = CollectionsMarshal.AsSpan(numbers);
        switch (part)
        {
            case RangePart.Sum:
                stretch.Sum = SumStep.Of(added, ScaledSum.Of(tally.Sum).Scale);
                break;
            case RangePart.Squares:
                foreach (ref var number in added)
                {
                    number *= number;
                }

                stretch.Squares = SumStep.Of(added, ScaledSum.Of(tally.Squares).Scale);
                break;
        }

        tally.Add(stretch, part, added);
    }

    void ReadLeaf(int leaf)
    {
        ref var stretch = ref stretches[leaves + leaf];
        var from = leaf * together;
        numbers.Clear();
        stretch.IsRead = true;
        stretch.Tally = default;
        stretch.Last = read(from, Math.Min(from + together, count), ref stretch.Tally, numbers);
    }

    // The place of the last number there is from one place until another, -1 where there is none.
    int LastNumber(int from, int to)
    {
        var unwanted = new RangeTally();
        while (from < to)
        {
            int last;
            if (to % together != 0 ||
                to - from < together)
            {
                var start = Math.Max(from, (to - 1) / together * together);
                last = read(start, to, ref unwanted, null);
                to = start;
            }
            else
            {
                // The longest stretch that ends here and does not start too soon, or the last part of it that
                // has been read.
                var end = to / together;
                var size = 1;
                while ((end & size) == 0 &&
                       to - 2 * size * together >= from)
                {
                    size *= 2;
                }

                while (size > 1 &&
                       !stretches[IndexOf(end - size, size)].IsRead)
                {
                    size /= 2;
                }

                var index = IndexOf(end - size, size);
                if (!stretches[index].IsRead)
                {
                    ReadLeaf(end - 1);
                }

                Work += look;
                last = stretches[index].Last;
                to -= size * together;
            }

            if (last >= 0)
            {
                return last;
            }
        }

        return -1;
    }
}
