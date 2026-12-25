/// <summary>
/// What there is to know of numbers in pairs: how many there are, the two means, and how far the numbers are from them,
/// squared, and the one times the other, added up.
/// </summary>
readonly record struct PairedMoments(int Count, double FirstMean, double SecondMean, double FirstSquares, double SecondSquares, double Products)
{
    public static PairedMoments Of(List<double> first, List<double> second)
    {
        var (firstTotal, secondTotal) = (0d, 0d);
        for (var i = 0; i < first.Count; i++)
        {
            firstTotal += first[i];
            secondTotal += second[i];
        }

        var (firstMean, secondMean) = (firstTotal / first.Count, secondTotal / first.Count);
        var (firstSquares, secondSquares, products) = (0d, 0d, 0d);
        for (var i = 0; i < first.Count; i++)
        {
            var (one, other) = (first[i] - firstMean, second[i] - secondMean);
            firstSquares += one * one;
            secondSquares += other * other;
            products += one * other;
        }

        return new(first.Count, firstMean, secondMean, firstSquares, secondSquares, products);
    }
}
