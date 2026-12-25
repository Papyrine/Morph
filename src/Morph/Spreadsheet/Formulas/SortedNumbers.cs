/// <summary>
/// How many of some numbers in order of size are under one, or no more than it, and which one of some in no order would
/// be in a place of it.
/// </summary>
static class SortedNumbers
{
    // One so near either end is found in one go through them.
    const int near = 16;

    /// <summary>The number that has so many of the others under it. They may be put in order for it.</summary>
    public static double At(Span<double> numbers, int place)
    {
        if (place < near)
        {
            return Least(numbers, place, 1);
        }

        if (numbers.Length - 1 - place < near)
        {
            return -Least(numbers, numbers.Length - 1 - place, -1);
        }

        numbers.Sort();
        return numbers[place];
    }

    // The same near the start, of the numbers each multiplied by 1 or -1.
    static double Least(ReadOnlySpan<double> numbers, int place, double sign)
    {
        Span<double> least = stackalloc double[place + 1];
        least.Fill(double.PositiveInfinity);
        foreach (var number in numbers)
        {
            var signed = number * sign;
            if (signed >= least[place])
            {
                continue;
            }

            var into = place;
            while (into > 0 &&
                   least[into - 1] > signed)
            {
                least[into] = least[into - 1];
                into--;
            }

            least[into] = signed;
        }

        return least[place];
    }

    /// <summary>How many are less than a number, to the last bit.</summary>
    public static int Below(ReadOnlySpan<double> sorted, double number)
    {
        var low = 0;
        var high = sorted.Length;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (sorted[middle] < number)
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

    /// <summary>How many are a number or less, to the last bit.</summary>
    public static int UpTo(ReadOnlySpan<double> sorted, double number)
    {
        var low = 0;
        var high = sorted.Length;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (sorted[middle] <= number)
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

    /// <summary>
    /// How many a criterion's comparison holds for. It takes numbers to fifteen digits
    /// (<see cref="FormulaCoercion.CompareNumbers"/>), which leaves them in the order they are in.
    /// </summary>
    public static int Holding(ReadOnlySpan<double> sorted, CriterionTest test, double number)
    {
        var below = Count(sorted, number, false);
        var upTo = Count(sorted, number, true);
        return test switch
        {
            CriterionTest.Less => below,
            CriterionTest.LessOrEqual => upTo,
            CriterionTest.Greater => sorted.Length - upTo,
            CriterionTest.GreaterOrEqual => sorted.Length - below,
            CriterionTest.NotEqual => sorted.Length - (upTo - below),
            _ => upTo - below
        };
    }

    static int Count(ReadOnlySpan<double> sorted, double number, bool same)
    {
        var low = 0;
        var high = sorted.Length;
        while (low < high)
        {
            var middle = (low + high) / 2;
            var order = FormulaCoercion.CompareNumbers(sorted[middle], number);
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
