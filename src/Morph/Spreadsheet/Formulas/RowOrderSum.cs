using System.Numerics;

/// <summary>
/// Numbers put in one at a time, each in its own place among the others, and what those that are in come to
/// each time, added from the first place to the last and rounded at every step as adding them would be. A
/// number put in changes the sum at every place after it, but not what most stretches of places do to a
/// sum: a tree of them keeps that (<see cref="SumStep"/>), and only the few stretches where the sum passes a
/// power of two are gone down into.
/// </summary>
sealed class RowOrderSum
{
    // So many places are as well added up as looked up.
    const int together = 32;

    // To look at a stretch of the tree takes as long as adding so many numbers.
    const int look = 4;

    readonly double[] numbers;

    // The first stretch, at 1, is all of the places, and the halves of the one at n are at 2n and 2n + 1.
    readonly SumStep[] steps;
    readonly int leaves;

    public RowOrderSum(int count)
    {
        numbers = new double[count];
        leaves = (int) BitOperations.RoundUpToPowerOf2((uint) (count + together - 1) / together);
        steps = new SumStep[leaves * 2];
        Array.Fill(steps, SumStep.Nothing);
    }

    public void Put(int place, double number)
    {
        if (number == 0)
        {
            return;
        }

        numbers[place] = number;
        for (var stretch = leaves + place / together; stretch > 0; stretch /= 2)
        {
            steps[stretch] = default;
        }
    }

    /// <summary>What the numbers come to, and as <paramref name="work"/> how many additions it was as good as.</summary>
    public double Sum(ref int work)
    {
        var sum = 0d;
        var stretch = 1;
        while (true)
        {
            work += look;
            if (!steps[stretch].TryAdd(ref sum))
            {
                if (stretch < leaves)
                {
                    stretch *= 2;
                    continue;
                }

                Add(stretch, ref sum);
                work += together;
            }

            // A second half that is done finishes the whole, which can be told from its halves from now on.
            while ((stretch & 1) == 1)
            {
                stretch /= 2;
                if (stretch == 0)
                {
                    return sum;
                }

                steps[stretch] = steps[stretch * 2].Then(steps[stretch * 2 + 1]);
            }

            stretch++;
        }
    }

    // Adds a stretch's numbers one by one, and finds what they do to such a sum for the next time.
    void Add(int stretch, ref double sum)
    {
        var first = (stretch - leaves) * together;
        var added = numbers.AsSpan(first, Math.Min(together, numbers.Length - first));
        var scale = ScaledSum.Of(sum).Scale;
        if (steps[stretch].Scale != scale)
        {
            steps[stretch] = SumStep.Of(added, scale);
        }

        foreach (var number in added)
        {
            sum += number;
        }
    }
}
