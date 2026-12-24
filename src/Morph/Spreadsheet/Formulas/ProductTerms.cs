/// <summary>
/// What a SUMPRODUCT adds up for each place of its ranges where its comparisons hold, or one number where that is
/// the same for all of them (<see cref="ProductNumbers.Terms"/>). Beside comparisons of one column a table has a
/// number for each of its columns in every place.
/// </summary>
sealed class ProductTerms(double[] numbers, int each = 1)
{
    WholeNumbers? whole;
    ProductTerms? together;

    /// <summary>How many numbers a place has.</summary>
    public int Each => each;

    public double this[int place] => numbers[numbers.Length == 1 ? 0 : place];

    public int Length => numbers.Length;

    /// <summary>The numbers of so many places from one on.</summary>
    public ReadOnlySpan<double> Of(int place, int places) =>
        numbers.Length == 1 ? numbers : numbers.AsSpan(place * each, places * each);

    /// <summary>Whether those of so many places, each times a number, come to the number times what they come to.</summary>
    public bool AddUpTimes(double factor, int places)
    {
        var known = whole ??= WholeNumbers.Of(numbers);
        return (numbers.Length == 1 ? known.Times(places) : known).AddUpTimes(factor);
    }

    /// <summary>
    /// One number for each place, what it has come to together; null where the numbers, each times another, come to
    /// something else when they are not added one after the other.
    /// </summary>
    public ProductTerms? Together(double factor, int places)
    {
        if (each == 1)
        {
            return this;
        }

        if (!AddUpTimes(factor, places))
        {
            return null;
        }

        if (together == null)
        {
            var sums = new double[numbers.Length / each];
            for (var index = 0; index < numbers.Length; index++)
            {
                sums[index / each] += numbers[index];
            }

            together = new(sums);
        }

        return together;
    }
}
