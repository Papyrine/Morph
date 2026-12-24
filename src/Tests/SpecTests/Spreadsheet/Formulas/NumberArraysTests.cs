public class NumberArraysTests
{
    // Several at a time has to be the same as one by one, whatever is among them: numbers that differ past the
    // fifteenth digit, which are the same to a comparison, 0 and -0, and results that are no number.
    [Test]
    [Arguments("+")]
    [Arguments("-")]
    [Arguments("*")]
    [Arguments("/")]
    [Arguments("^")]
    [Arguments("=")]
    [Arguments("<>")]
    [Arguments("<")]
    [Arguments(">")]
    [Arguments("<=")]
    [Arguments(">=")]
    public async Task SeveralAtATime_IsOneByOne(string op)
    {
        var random = new Random(3);
        var differing = 0;
        for (var time = 0; time < 4000; time++)
        {
            var size = random.Next(1, 40);
            var left = Numbers(random, random.Next(4) == 0 ? 1 : size);
            var right = left.Length == 1 || random.Next(3) > 0 ? Numbers(random, size) : Numbers(random, 1);
            if (random.Next(2) == 0 &&
                left.Length == right.Length)
            {
                var place = random.Next(size);
                right[place] = Math.BitIncrement(left[place]);
            }

            var result = new double[size];
            var expected = new double[size];
            var expectedFinite = true;
            for (var index = 0; index < size; index++)
            {
                expected[index] = One(op, left[left.Length == 1 ? 0 : index], right[right.Length == 1 ? 0 : index]);
                expectedFinite &= double.IsFinite(expected[index]);
            }

            var finite = true;
            if (op is "+" or "-" or "*" or "/" or "^")
            {
                finite = NumberArrays.Work(op, left, right, result);
            }
            else
            {
                NumberArrays.Compare(op, left, right, result);
            }

            if (finite != expectedFinite ||
                (finite && !result.Select(BitConverter.DoubleToInt64Bits).SequenceEqual(expected.Select(BitConverter.DoubleToInt64Bits))))
            {
                Assert.Fail($"{string.Join(' ', left)} {op} {string.Join(' ', right)} is {string.Join(' ', result)}");
            }

            differing += finite ? 0 : 1;
        }

        await Assert.That(differing).IsLessThan(3500);
    }

    static double One(string op, double left, double right) =>
        op switch
        {
            "+" => left + right,
            "-" => left - right,
            "*" => left * right,
            "/" => left / right,
            "^" => left == 0 && right <= 0 ? double.NaN : FormulaPower.Of(left, right),
            _ => NumberArrays.Holds(op, FormulaCoercion.CompareNumbers(left, right))
        };

    static double[] Numbers(Random random, int count)
    {
        var numbers = new double[count];
        var isLarge = random.Next(20) == 0;
        foreach (ref var number in numbers.AsSpan())
        {
            number = random.Next(8) switch
            {
                0 => 2,
                1 when random.Next(10) == 0 => 0,
                2 when random.Next(10) == 0 => -0d,
                3 => 0.1 + 0.2,
                4 => 0.3,
                5 when isLarge => 1.7e308,
                6 => random.Next(1, 20),
                _ => random.Next(1, 100_000) / 100d
            };
        }

        return numbers;
    }
}
