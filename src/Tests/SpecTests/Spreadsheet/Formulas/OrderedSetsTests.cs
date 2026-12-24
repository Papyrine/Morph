/// <summary>
/// What the rows come to that are in a run of each of several orders (<see cref="OrderedSets"/>), against going
/// down the sheet and looking at each: the same to the last bit, whatever stands beside them.
/// </summary>
public class OrderedSetsTests
{
    [Test]
    [Arguments("Whole")]
    [Arguments("Money")]
    [Arguments("MoneyInAndOut")]
    [Arguments("OneTenth")]
    [Arguments("HalvesOfTheLastDigit")]
    [Arguments("NearOne")]
    [Arguments("OfEverySize")]
    [Arguments("TooLarge")]
    [Arguments("LargeOneWay")]
    [Arguments("Tiny")]
    [Arguments("LeastThereIs")]
    [Arguments("Cancelling")]
    [Arguments("MostlyNothing")]
    [Arguments("WhereHalvesEnd")]
    public async Task TheRowsOfARunOfEachOrder_ComeToWhatLookingAtEachDoes(string kind)
    {
        var make = kind == "Whole" ? Whole : RowOrderSumTests.Of(kind);
        for (var seed = 0; seed < 60; seed++)
        {
            await Assert.That(FirstDifference(make, seed)).IsNull().Because($"of seed {seed}");
        }
    }

    static double Whole(Random random) =>
        random.Next(-50, 1000);

    // A sum down 100,000 rows of those between two amounts: once what they do to one is known, it adds few of
    // the numbers, and looks at sixty-four rows at a time.
    [Test]
    public async Task ASumOfOneRun_AddsFewOfItsNumbers()
    {
        const int count = 100_000;
        var random = new Random(1);
        var keys = Enumerable.Range(0, count).Select(_ => FormulaValue.FromNumber(random.Next(1_000_000))).ToList();
        var values = Enumerable.Range(0, count).Select(_ => FormulaValue.FromNumber(random.Next(1, 100_000) / 100d)).ToList();
        var sets = new OrderedSets([new(keys, values)]);
        for (var asked = 0; asked < 200; asked++)
        {
            Ask();
        }

        var before = sets.Work;
        for (var asked = 0; asked < 200; asked++)
        {
            Ask();
        }

        await Assert.That((sets.Work - before) / 200).IsLessThan(6000);

        void Ask()
        {
            var from = random.Next(count / 2);
            sets.Tally([(from, from + random.Next(count / 2))], ConditionalKind.Sum);
        }
    }

    static string? FirstDifference(Func<Random, double> make, int seed)
    {
        var random = new Random(seed);

        // Over so many rows that not every sixty-fourth end of a run is kept.
        var count = seed == 7 ? 20_000 : 1 + random.Next(seed % 10 == 0 ? 3000 : 500);
        var odd = random.Next(3) switch
        {
            0 => 0,
            1 => 20,
            _ => 3
        };
        var hasErrors = random.Next(4) == 0;
        var values = new List<FormulaValue>(count);
        for (var place = 0; place < count; place++)
        {
            values.Add(odd > 0 && random.Next(odd) == 0
                ? Odd(random, hasErrors)
                : FormulaValue.FromNumber(make(random)));
        }

        var orders = new OrderedRows[1 + random.Next(4)];
        for (var order = 0; order < orders.Length; order++)
        {
            var isInOrder = random.Next(3) == 0;
            var keys = Enumerable.Range(0, count).Select(_ => FormulaValue.FromNumber(isInOrder ? _ : random.Next(count))).ToList();
            orders[order] = new(keys, order == 0 ? values : []);
        }

        var sets = new OrderedSets(orders);
        for (var asked = 0; asked < 25; asked++)
        {
            var runs = orders.Select(_ => Run(random, count)).ToArray();
            foreach (var wanted in Enum.GetValues<ConditionalKind>())
            {
                var actual = Describe(sets.Tally(runs, wanted), wanted);
                var expected = Describe(LookingAtEach(orders, runs, values), wanted);
                if (expected != actual)
                {
                    return $"{wanted} of {string.Join(" and ", runs)} of {count} rows comes to {expected} and not {actual}";
                }
            }
        }

        return null;
    }

    static FormulaValue Odd(Random random, bool hasErrors) =>
        random.Next(4) switch
        {
            0 => FormulaValue.FromText("text"),
            1 => FormulaValue.FromBoolean(true),
            2 when hasErrors => FormulaValue.FromError((FormulaError) random.Next(7)),
            _ => FormulaValue.Blank
        };

    static (int From, int To) Run(Random random, int count)
    {
        var (from, to) = (random.Next(count + 1), random.Next(count + 1));
        return random.Next(5) switch
        {
            0 => (0, to),
            1 => (from, count),
            _ => (Math.Min(from, to), Math.Max(from, to))
        };
    }

    static ConditionalTally LookingAtEach(OrderedRows[] orders, (int From, int To)[] runs, List<FormulaValue> values)
    {
        var tally = new ConditionalTally();
        for (var place = 0; place < values.Count; place++)
        {
            var isIn = true;
            for (var order = 0; order < orders.Length; order++)
            {
                var rank = orders[order].Ranks[place];
                isIn &= rank >= runs[order].From && rank < runs[order].To;
            }

            if (isIn)
            {
                tally.Matched++;
                tally.Values.Add(values[place]);
            }
        }

        return tally;
    }

    static string Describe(ConditionalTally tally, ConditionalKind kind)
    {
        if (kind == ConditionalKind.Count)
        {
            return $"{tally.Matched}";
        }

        if (tally.Values.Error is { } error)
        {
            return $"{tally.Matched} with {error}";
        }

        var number = kind switch
        {
            ConditionalKind.Min => tally.Values.Least,
            ConditionalKind.Max => tally.Values.Most,
            _ => tally.Values.Sum
        };
        return $"{tally.Matched}, {(kind == ConditionalKind.Sum ? 0 : tally.Values.Numbers)}, {(double.IsNaN(number) ? 0 : BitConverter.DoubleToInt64Bits(number)):X} {number:R}";
    }
}
