public class WholeNumbersTests
{
    [Test]
    [Arguments(new[] {1d, 2, -3}, true)]
    [Arguments(new[] {0.5, -0.25, 1024}, true)]
    [Arguments(new[] {0.1, 0.2}, false)]
    [Arguments(new[] {9007199254740991d}, true)]
    [Arguments(new[] {9007199254740991d, 1}, false)]
    [Arguments(new[] {1e300, 1}, false)]
    [Arguments(new[] {0d, -0d}, true)]
    public async Task AddUp(double[] numbers, bool expected) =>
        await Assert.That(WholeNumbers.Of(numbers).AddUp).IsEqualTo(expected);

    // What it answers for has to come out as adding each multiplied number does, in any order, to the last bit.
    [Test]
    public async Task AddUpTimes_IsTheSumTimesTheNumber()
    {
        var random = new Random(1);
        var held = 0;
        for (var time = 0; time < 20_000; time++)
        {
            var numbers = new double[random.Next(1, 40)];
            var scale = Math.ScaleB(1, random.Next(-20, 40));
            foreach (ref var number in numbers.AsSpan())
            {
                number = random.Next(-1000, 1000) * scale;
            }

            var factor = random.Next(4) switch
            {
                0 => random.Next(-1000, 1000),
                1 => random.NextDouble(),
                2 => random.Next(-1000, 1000) / 64d,
                _ => random.NextInt64(-1L << 50, 1L << 50)
            };
            if (!WholeNumbers.Of(numbers).AddUpTimes(factor))
            {
                continue;
            }

            held++;
            var sum = 0d;
            var times = 0d;
            foreach (var number in numbers)
            {
                sum += number;
                times += number * factor;
            }

            if (times != sum * factor)
            {
                Assert.Fail($"{string.Join(' ', numbers)} times {factor:R}");
            }
        }

        await Assert.That(held).IsBetween(5000, 15_000);
        await Assert.That(WholeNumbers.Of([0.1, 0.2]).AddUpTimes(3)).IsFalse();
        await Assert.That(WholeNumbers.Of([3, 1L << 52]).AddUpTimes(3)).IsFalse();
        await Assert.That(WholeNumbers.Of([1e-300]).AddUpTimes(1e-300)).IsFalse();
        await Assert.That(WholeNumbers.Of([1e300]).AddUpTimes(1e300)).IsFalse();
        await Assert.That(WholeNumbers.Of([1, 2]).AddUpTimes(double.NaN)).IsFalse();
    }
}
