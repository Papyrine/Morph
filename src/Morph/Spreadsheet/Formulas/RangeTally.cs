/// <summary>
/// What SUM, COUNT, MAX and the like want to know of some values, added up as they are come to. A sum of
/// doubles depends on the order they are added in, so the values have to be given in the order Excel reads
/// them, and a tally can be gone on with but two cannot be added together (<see cref="Join"/>).
/// </summary>
struct RangeTally
{
    /// <summary>How many numbers there are.</summary>
    public int Numbers { get; private set; }

    /// <summary>How many values that are not blank, an empty text among them.</summary>
    public int Filled { get; private set; }

    /// <summary>How many values that are neither blank nor an empty text.</summary>
    public int Written { get; private set; }

    /// <summary>Whether nothing has been added that is not blank.</summary>
    public readonly bool IsEmpty => Filled == 0;

    public double Sum { get; private set; }

    /// <summary>The sum of the squares.</summary>
    public double Squares { get; private set; }

    /// <summary>The product, 0 of no numbers.</summary>
    public double Product { get; private set; }

    /// <summary>The least number, 0 of none, as MIN has it.</summary>
    public double Least { get; private set; }

    /// <summary>The largest number, 0 of none, as MAX has it.</summary>
    public double Most { get; private set; }

    /// <summary>The first error come to; what is added up after it is of no use.</summary>
    public FormulaError? Error { get; private set; }

    /// <summary>Whether some cell read rests on TODAY, RAND and the like.</summary>
    public bool Volatile { get; private set; }

    // The sum before the last number, and that number, which can cancel each other.
    double before;
    double last;

    /// <summary>What so many numbers are known to come to already, as far as it is wanted.</summary>
    public static RangeTally Of(int numbers, double sum = 0, double least = 0, double most = 0) =>
        new()
        {
            Numbers = numbers,
            Sum = sum,
            Least = least,
            Most = most
        };

    /// <summary>What values come to of which this is the first error.</summary>
    public static RangeTally Failed(FormulaError error) =>
        new()
        {
            Error = error
        };

    /// <summary>
    /// The sum as SUM gives it, its last addition 0 where it all but cancels
    /// (<see cref="FormulaEvaluator.Cancelled"/>), wherever the SUM stands: SUM(0.1, 0.2, -0.3) is 0, and
    /// with a 0 after them 5.55E-17.
    /// </summary>
    public readonly double Total => FormulaEvaluator.Cancelled(before, last, Sum);

    public void Add(double number)
    {
        if (Numbers == 0)
        {
            Product = number;
            Least = number;
            Most = number;
        }
        else
        {
            Product *= number;
            Least = Math.Min(Least, number);
            Most = Math.Max(Most, number);
        }

        Numbers++;
        Filled++;
        Written++;
        Squares += number * number;
        before = Sum;
        last = number;
        Sum += number;
    }

    /// <summary>Adds a value from a range or an array, of which only the numbers are added up.</summary>
    public void Add(FormulaValue value)
    {
        switch (value.Kind)
        {
            case FormulaValueKind.Number:
                Add(value.Number);
                return;
            case FormulaValueKind.Blank:
                return;
            case FormulaValueKind.Error:
                Error ??= value.Error;
                break;
            case FormulaValueKind.Text when value.Text.Length == 0:
                Filled++;
                return;
        }

        Filled++;
        Written++;
    }

    public void Add(FormulaCell cell)
    {
        Volatile |= cell.Volatile;
        Add(cell.Value);
    }

    /// <summary>
    /// Goes on through a stretch of values as far as a part of the tally is wanted, the others being of no use
    /// from there on. False, with nothing done, where its numbers have to be added one by one.
    /// </summary>
    public bool TryAdd(in Stretch stretch, RangePart part)
    {
        switch (part)
        {
            case RangePart.Sum:
                var sum = Sum;
                if (!stretch.Sum.TryAdd(ref sum))
                {
                    return false;
                }

                Sum = sum;
                break;
            case RangePart.Squares:
                var squares = Squares;
                if (!stretch.Squares.TryAdd(ref squares))
                {
                    return false;
                }

                Squares = squares;
                break;
        }

        Join(stretch.Tally);
        return true;
    }

    /// <summary>The same with what it adds up, one number after the other.</summary>
    public void Add(in Stretch stretch, RangePart part, ReadOnlySpan<double> added)
    {
        foreach (var number in added)
        {
            if (part == RangePart.Squares)
            {
                Squares += number;
            }
            else
            {
                Sum += number;
            }
        }

        Join(stretch.Tally);
    }

    /// <summary>
    /// Takes in the 0s that stand among the values, or after them where the very last value is one, which
    /// change no sum. The sum of the squares is as it was, and the product is of no use.
    /// </summary>
    public void AddZeros(int count, bool isLast)
    {
        if (count == 0)
        {
            return;
        }

        Least = Numbers == 0 ? 0 : Math.Min(Least, 0);
        Most = Numbers == 0 ? 0 : Math.Max(Most, 0);
        Numbers += count;
        Filled += count;
        Written += count;
        if (isLast)
        {
            before = Sum;
            last = 0;
        }
    }

    /// <summary>
    /// Takes the sum as it is where it is known that <see cref="Total"/> is that, whatever the last number was: it
    /// is not all but nothing beside the largest there could be. False where it might be, or that is not known.
    /// </summary>
    public bool TryRound(double? largest)
    {
        if (Error == null &&
            Sum != 0 &&
            !(Math.Abs(Sum) >= largest * 1e-14))
        {
            return false;
        }

        before = Sum;
        last = 0;
        return true;
    }

    /// <summary>An argument that is an error, or cannot be read as a number.</summary>
    public void Fail(FormulaError error) =>
        Error ??= error;

    /// <summary>
    /// Adds what does not depend on the order: how many there are, the least and the largest, and the first
    /// error. The sums are then of no use.
    /// </summary>
    public void Join(RangeTally other)
    {
        if (other.Numbers > 0)
        {
            Least = Numbers == 0 ? other.Least : Math.Min(Least, other.Least);
            Most = Numbers == 0 ? other.Most : Math.Max(Most, other.Most);
        }

        Numbers += other.Numbers;
        Filled += other.Filled;
        Written += other.Written;
        Error ??= other.Error;
        Volatile |= other.Volatile;
    }
}
