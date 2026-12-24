/// <summary>
/// Sums of some of a column's numbers, had without adding them up (<see cref="RowOrderSum"/>), against adding
/// them up down the sheet: the same to the last bit, whatever adding them rounds.
/// </summary>
public class RowOrderSumTests
{
    [Test]
    [Arguments(nameof(Money))]
    [Arguments(nameof(MoneyInAndOut))]
    [Arguments(nameof(OneTenth))]
    [Arguments(nameof(HalvesOfTheLastDigit))]
    [Arguments(nameof(NearOne))]
    [Arguments(nameof(OfEverySize))]
    [Arguments(nameof(TooLarge))]
    [Arguments(nameof(LargeOneWay))]
    [Arguments(nameof(Tiny))]
    [Arguments(nameof(LeastThereIs))]
    [Arguments(nameof(Cancelling))]
    [Arguments(nameof(MostlyNothing))]
    [Arguments(nameof(WhereHalvesEnd))]
    public async Task ASum_IsTheOneAddingUpGives(string kind)
    {
        var make = Of(kind);
        for (var seed = 0; seed < 40; seed++)
        {
            await Assert.That(FirstDifference(make, seed)).IsNull().Because($"of seed {seed}");
        }
    }

    /// <summary>Numbers of one of the kinds, made at random.</summary>
    internal static Func<Random, double> Of(string kind) =>
        kind switch
        {
            nameof(Money) => Money,
            nameof(MoneyInAndOut) => MoneyInAndOut,
            nameof(OneTenth) => OneTenth,
            nameof(HalvesOfTheLastDigit) => HalvesOfTheLastDigit,
            nameof(NearOne) => NearOne,
            nameof(OfEverySize) => OfEverySize,
            nameof(TooLarge) => TooLarge,
            nameof(LargeOneWay) => LargeOneWay,
            nameof(Tiny) => Tiny,
            nameof(LeastThereIs) => LeastThereIs,
            nameof(Cancelling) => Cancelling,
            nameof(MostlyNothing) => MostlyNothing,
            _ => WhereHalvesEnd
        };

    static double Money(Random random) =>
        random.Next(1, 100_000) / 100d;

    static double MoneyInAndOut(Random random) =>
        random.Next(-50_000, 50_000) / 100d;

    static double OneTenth(Random random) =>
        0.1;

    // Numbers that fall half way between two that a sum can be, and are rounded by whether the sum is even.
    static double HalvesOfTheLastDigit(Random random)
    {
        var half = Math.ScaleB(random.Next(1, 8), random.Next(-54, -44)) * (random.Next(4) == 0 ? -1 : 1);
        return random.Next(3) == 0 ? half + 1 : half;
    }

    static double NearOne(Random random) =>
        (random.Next(2) == 0 ? 1 : -1) * (1 + (random.Next(5) - 2) * Math.ScaleB(1, random.Next(-52, -49)));

    static double OfEverySize(Random random) =>
        (random.NextDouble() - 0.5) * Math.ScaleB(1, random.Next(-1000, 1000));

    static double TooLarge(Random random) =>
        (random.NextDouble() - 0.5) * 1.7e308;

    static double LargeOneWay(Random random) =>
        random.NextDouble() * 1e306;

    static double Tiny(Random random) =>
        (random.NextDouble() - 0.5) * 1e-307;

    static double LeastThereIs(Random random) =>
        random.Next(-9, 10) * double.Epsilon;

    static double Cancelling(Random random)
    {
        double[] numbers = [0.3, 0.1 + 0.2, 1 / 3d, 1e15, 1e15 + 0.125, -1e15, 435, 1e-12, 0, -0d, 1e200, -1e200, -0.3];
        return numbers[random.Next(numbers.Length)];
    }

    static double MostlyNothing(Random random) =>
        random.Next(3) > 0 ? 0 : random.NextDouble() * 100;

    // From 2^52 on a sum has no halves.
    static double WhereHalvesEnd(Random random) =>
        random.Next(6) == 0 ? Math.ScaleB(1, 52) : random.Next(-9, 9) / 2d;

    // The numbers taken in an order that has nothing to do with their places, from the first and from the last.
    static string? FirstDifference(Func<Random, double> make, int seed)
    {
        var random = new Random(seed);
        var count = 1 + random.Next(seed % 10 == 0 ? 1200 : 260);
        var numbers = new double[count];
        var places = new int[count];
        for (var place = 0; place < count; place++)
        {
            numbers[place] = make(random);
            places[place] = place;
        }

        random.Shuffle(places);
        var ranks = new int[count];
        for (var rank = 0; rank < count; rank++)
        {
            ranks[places[rank]] = rank;
        }

        var sum = new RowOrderSum(count);
        var work = 0;
        for (var rank = 0; rank < count; rank++)
        {
            sum.Put(places[rank], numbers[places[rank]]);
            var actual = sum.Sum(ref work);
            var expected = Added(numbers, ranks, 0, rank + 1);
            if (!IsSame(expected, actual))
            {
                return $"the first {rank + 1} of {count} come to {expected:R} and not {actual:R}";
            }
        }

        foreach (var fromLast in new[] {false, true})
        {
            var sums = new RowOrderSums(numbers, places, fromLast);
            for (var asked = 0; asked < 40; asked++)
            {
                var first = random.Next(count + 1);
                var actual = sums.First(first, ranks);
                var expected = fromLast
                    ? Added(numbers, ranks, count - first, count)
                    : Added(numbers, ranks, 0, first);
                if (!IsSame(expected, actual))
                {
                    return $"{first} of {count}, {(fromLast ? "from the last" : "from the first")}, come to {expected:R} and not {actual:R}";
                }
            }
        }

        return null;
    }

    static double Added(double[] numbers, int[] ranks, int from, int to)
    {
        var total = 0d;
        for (var place = 0; place < numbers.Length; place++)
        {
            if (ranks[place] >= from &&
                ranks[place] < to)
            {
                total += numbers[place];
            }
        }

        return total;
    }

    // Bit for bit, but for which of the many that are not a number it is.
    static bool IsSame(double expected, double actual) =>
        BitConverter.DoubleToInt64Bits(expected) == BitConverter.DoubleToInt64Bits(actual) ||
        (double.IsNaN(expected) && double.IsNaN(actual));
}
