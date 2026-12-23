/// <summary>How many of some numbers in order of size are under one, or no more than it.</summary>
static class SortedNumbers
{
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
