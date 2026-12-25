/// <summary>
/// What some numbers are nearest to being a sum of others, each times a number of its own, with a number added or not: how
/// LINEST, LOGEST, TREND and GROWTH find it.
/// </summary>
sealed class LeastSquares
{
    // A column that is this little beside what it was, once the others are taken off it, is made of them.
    const double nothing = 1e-14;

    /// <summary>What each of the columns is multiplied by, 0 where the others make it up.</summary>
    public double[] Factors { get; }

    /// <summary>How far off each of those may be, on the same terms.</summary>
    public double[] Errors { get; }

    /// <summary>What is added.</summary>
    public double Added { get; }

    /// <summary>How far off that may be.</summary>
    public double AddedError { get; }

    /// <summary>How many columns count, those left out that the others make up.</summary>
    public int Used { get; }

    /// <summary>How many more numbers there are than were needed to find it.</summary>
    public int Freedom { get; }

    /// <summary>The squares of what it comes to, from the mean where something is added, added up.</summary>
    public double Explained { get; }

    /// <summary>And of what it is off by.</summary>
    public double Left { get; }

    /// <param name="wanted">The numbers it is to come to.</param>
    /// <param name="columns">The columns it is made of.</param>
    /// <param name="adds">Whether a number is added.</param>
    public LeastSquares(double[] wanted, double[][] columns, bool adds)
    {
        var count = wanted.Length;
        var size = columns.Length;
        Factors = new double[size];
        Errors = new double[size];
        var means = Array.ConvertAll(columns, _ => adds ? Mean(_) : 0);
        var mean = adds ? Mean(wanted) : 0;
        var left = Array.ConvertAll(wanted, _ => _ - mean);
        var total = Product(left, left);

        // Each column without what the ones before it make of it, from the last to the first: of two that are the same
        // Excel uses the last.
        var apart = new double[size][];
        var squares = new double[size];
        var made = new double[size, size];
        var along = new double[size];
        for (var column = size - 1; column >= 0; column--)
        {
            var rest = Array.ConvertAll(columns[column], _ => _ - means[column]);
            var before = Product(rest, rest);
            apart[column] = rest;

            // Twice, for the digits the first time loses.
            for (var time = 0; time < 2; time++)
            {
                for (var other = size - 1; other > column; other--)
                {
                    if (squares[other] > 0)
                    {
                        var share = Product(apart[other], rest) / squares[other];
                        made[other, column] += share;
                        Take(rest, apart[other], share);
                    }
                }
            }

            var square = Product(rest, rest);
            if (square <= before * nothing)
            {
                continue;
            }

            squares[column] = square;
            along[column] = Product(rest, left) / square;
            Take(left, rest, along[column]);
            Used++;
        }

        for (var column = 0; column < size; column++)
        {
            if (squares[column] > 0)
            {
                Factors[column] = along[column];
                for (var other = 0; other < column; other++)
                {
                    Factors[column] -= made[column, other] * Factors[other];
                }
            }
        }

        Added = mean;
        for (var column = 0; column < size; column++)
        {
            Added -= Factors[column] * means[column];
        }

        Freedom = count - Used - (adds ? 1 : 0);
        Left = Product(left, left);
        Explained = Math.Max(0, total - Left);
        var variance = Freedom > 0 ? Left / Freedom : 0;
        var addedShare = adds ? 1d / count : 0;

        // How the columns come out of those apart from one another, a column of that at a time.
        for (var from = 0; from < size; from++)
        {
            if (squares[from] <= 0)
            {
                continue;
            }

            var back = new double[size];
            back[from] = 1;
            for (var column = from + 1; column < size; column++)
            {
                if (squares[column] > 0)
                {
                    for (var other = from; other < column; other++)
                    {
                        back[column] -= made[column, other] * back[other];
                    }
                }
            }

            var toMean = 0d;
            for (var column = from; column < size; column++)
            {
                Errors[column] += back[column] * back[column] / squares[from];
                toMean += back[column] * means[column];
            }

            addedShare += adds ? toMean * toMean / squares[from] : 0;
        }

        for (var column = 0; column < size; column++)
        {
            Errors[column] = Math.Sqrt(Errors[column] * variance);
        }

        AddedError = Math.Sqrt(addedShare * variance);
    }

    static double Mean(double[] numbers) =>
        numbers.Sum() / numbers.Length;

    static double Product(double[] first, double[] second)
    {
        var sum = 0d;
        for (var i = 0; i < first.Length; i++)
        {
            sum += first[i] * second[i];
        }

        return sum;
    }

    static void Take(double[] from, double[] column, double times)
    {
        for (var i = 0; i < from.Length; i++)
        {
            from[i] -= times * column[i];
        }
    }
}
