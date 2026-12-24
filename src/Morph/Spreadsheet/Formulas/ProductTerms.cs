/// <summary>
/// What a SUMPRODUCT adds up for each place of its ranges where its comparisons hold, or one number where that is
/// the same for all of them (<see cref="ProductNumbers.Terms"/>).
/// </summary>
sealed class ProductTerms(double[] numbers)
{
    WholeNumbers? whole;

    public double this[int place] => numbers[numbers.Length == 1 ? 0 : place];

    public int Length => numbers.Length;

    /// <summary>The number for each of so many places from the first.</summary>
    public ReadOnlySpan<double> Until(int place) =>
        numbers.AsSpan(0, place);

    /// <summary>Whether so many of them, each times a number, come to the number times what they come to.</summary>
    public bool AddUpTimes(double factor, int places)
    {
        var known = whole ??= WholeNumbers.Of(numbers);
        return (numbers.Length == 1 ? known.Times(places) : known).AddUpTimes(factor);
    }
}
