/// <summary>
/// What a run of some values comes to, had from stretches of them (<see cref="Stretches"/>), against reading the
/// run through: the same to the last bit wherever it starts and ends, and whatever was added up before it.
/// </summary>
public class StretchesTests
{
    [Test]
    [Arguments("Money")]
    [Arguments("MoneyInAndOut")]
    [Arguments("OneTenth")]
    [Arguments("HalvesOfTheLastDigit")]
    [Arguments("NearOne")]
    [Arguments("OfEverySize")]
    [Arguments("TooLarge")]
    [Arguments("Tiny")]
    [Arguments("Cancelling")]
    [Arguments("MostlyNothing")]
    [Arguments("WhereHalvesEnd")]
    public async Task ARun_ComesToWhatReadingItThroughDoes(string kind)
    {
        for (var seed = 0; seed < 40; seed++)
        {
            await Assert.That(FirstDifference(RowOrderSumTests.Of(kind), seed)).IsNull().Because($"of seed {seed}");
        }
    }

    // A run of 1,000,000 values is some stretches of them, once they have been read, the values at its ends, and
    // those where the sum comes to another power of two, of which there are thirty here.
    [Test]
    public async Task ALongRun_IsNotReadThroughAgain()
    {
        const int count = 1_000_000;
        var read = 0L;
        var stretches = new Stretches(count, (int from, int to, ref RangeTally tally, List<double>? numbers) =>
        {
            read += to - from;
            for (var place = from; place < to; place++)
            {
                tally.Add(place / 100d);
                numbers?.Add(place / 100d);
            }

            return to - 1;
        });
        var first = new RangeTally();
        stretches.Add(1, count, RangePart.Sum, ref first);
        read = 0;
        for (var from = 2; from < 1002; from++)
        {
            var tally = new RangeTally();
            stretches.Add(from, count, RangePart.Sum, ref tally);
        }

        await Assert.That(read / 1000).IsLessThan(1500);
        await Assert.That(stretches.Work / 1000).IsLessThan(1500);
    }

    static string? FirstDifference(Func<Random, double> make, int seed)
    {
        var random = new Random(seed);
        var values = new FormulaValue[1 + random.Next(seed % 10 == 0 ? 3000 : 500)];
        for (var place = 0; place < values.Length; place++)
        {
            values[place] = random.Next(seed % 3 == 0 ? 3 : 100) switch
            {
                0 => FormulaValue.Blank,
                1 => FormulaValue.FromText(random.Next(2) == 0 ? "" : "text"),
                _ => FormulaValue.FromNumber(make(random))
            };
        }

        if (seed % 5 == 0)
        {
            values[random.Next(values.Length)] = FormulaValue.FromError(FormulaError.DivideByZero);
        }

        int Read(int from, int to, ref RangeTally tally, List<double>? numbers)
        {
            var last = -1;
            for (var place = from; place < to; place++)
            {
                tally.Add(values[place]);
                if (values[place].IsNumber)
                {
                    numbers?.Add(values[place].Number);
                    last = place;
                }
            }

            return last;
        }

        var stretches = new Stretches(values.Length, Read);
        for (var asked = 0; asked < 200; asked++)
        {
            // Mostly what is left from one place on, or a window that slides, as they are asked for.
            var from = random.Next(4) == 0 ? random.Next(values.Length) : asked * values.Length / 200;
            var to = random.Next(4) == 0 ? from + random.Next(values.Length - from + 1) : values.Length;
            var part = (RangePart) random.Next((int) RangePart.Product);
            var actual = new RangeTally();
            for (var before = random.Next(3); before > 0; before--)
            {
                actual.Add(make(random));
            }

            var expected = actual;
            Read(from, to, ref expected, null);
            stretches.Add(from, to, part, ref actual);
            if (Describe(expected, part) != Describe(actual, part))
            {
                return $"{part} from {from} to {to} of {values.Length} is {Describe(expected, part)} and not {Describe(actual, part)}";
            }
        }

        return null;
    }

    static string Describe(RangeTally tally, RangePart part)
    {
        var added = part switch
        {
            RangePart.Sum => $"{tally.Sum:R} {tally.Total:R}",
            RangePart.Squares => $"{tally.Squares:R}",
            _ => ""
        };
        return $"{tally.Numbers} {tally.Filled} {tally.Written} {tally.Least:R} {tally.Most:R} {tally.Error} {added}";
    }
}
