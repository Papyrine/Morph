/// <summary>
/// <see cref="MetafileRegion"/> against the plain question it answers a sweep at a time: whether a point is in
/// one figure, or in another.
/// </summary>
public class MetafileRegionTests
{
    [Test]
    [Arguments(1u)]
    [Arguments(2u)]
    [Arguments(3u)]
    [Arguments(4u)]
    public async Task Regions_combine_as_their_points_do(uint mode)
    {
        for (var seed = 0; seed < 40; seed++)
        {
            var random = new Random(seed);
            var evenOdd = seed % 2 == 0;
            var first = Figures(random);
            var second = Figures(random);
            var third = Figures(random);
            var work = 1_000_000;
            var region = MetafileRegion.Inside(first, evenOdd, ref work)!
                .Combine(MetafileRegion.Inside(second, evenOdd, ref work)!, mode, ref work)!
                .Combine(MetafileRegion.Inside(third, evenOdd, ref work)!, 3, ref work)!;
            var drawn = region.Figures().ToList();
            for (var point = 0; point < 400; point++)
            {
                var (x, y) = (random.NextDouble() * 110 - 5, random.NextDouble() * 110 - 5);
                var expected = Combined(Inside(first, x, y, evenOdd), Inside(second, x, y, evenOdd), mode) != Inside(third, x, y, evenOdd);

                // No figure lies over another, so a point is in one of them or in none.
                await Assert.That(drawn.Count(_ => Inside([_], x, y, false))).IsEqualTo(expected ? 1 : 0).Because($"seed {seed}, {x}, {y}");
            }
        }
    }

    [Test]
    public async Task Rectangles_stay_as_few_as_they_can_be()
    {
        var work = 1000;
        var whole = MetafileRegion.Rectangle(0, 0, 100, 100);
        var hole = whole.Combine(MetafileRegion.Rectangle(20, 30, 60, 70), 4, ref work)!;
        await Assert.That(hole.Count).IsEqualTo(4);
        await Assert.That(whole.IsBox()).IsTrue();
        await Assert.That(hole.IsBox()).IsFalse();

        // Filled in again it is the one rectangle.
        var filled = hole.Combine(MetafileRegion.Rectangle(20, 30, 60, 70), 2, ref work)!;
        await Assert.That(filled.IsBox()).IsTrue();
        await Assert.That((filled.Left, filled.Top, filled.Right, filled.Bottom)).IsEqualTo((0d, 0d, 100d, 100d));
        await Assert.That(filled.Contains(1, 1, 19, 99)).IsTrue();
        await Assert.That(hole.Contains(10, 40, 50, 50)).IsFalse();

        // A triangle holds the box that fits under its slope, and not one that sticks out of it.
        var triangle = MetafileRegion.Inside([[(50, 0), (100, 100), (0, 100)]], true, ref work)!;
        await Assert.That(triangle.Contains(40, 60, 60, 90)).IsTrue();
        await Assert.That(triangle.Contains(10, 60, 60, 90)).IsFalse();
        await Assert.That(triangle.Figures().Single()).Count().IsEqualTo(3);
    }

    [Test]
    public async Task Work_that_runs_out_makes_no_region()
    {
        var work = 3;
        await Assert.That(MetafileRegion.Inside([[(0, 0), (10, 5), (3, 9), (8, 2)]], true, ref work)).IsNull();
        await Assert.That(MetafileRegion.Rectangle(0, 0, 9, 9).Moved(1, 1, ref work)).IsNull();
    }

    static bool Combined(bool first, bool second, uint mode) =>
        mode switch
        {
            1 => first && second,
            2 => first || second,
            3 => first != second,
            _ => first && !second
        };

    // Two figures whose edges cross their own and each other's, every other one on whole numbers, so that
    // corners meet and edges lie along each other.
    static List<IReadOnlyList<(double X, double Y)>> Figures(Random random)
    {
        var whole = random.Next(2) == 0;
        return [.. Enumerable.Range(0, 2).Select(figure => (IReadOnlyList<(double X, double Y)>) [.. Enumerable.Range(0, 3 + random.Next(5)).Select(_ => (Next(), Next()))])];

        double Next() =>
            whole ? random.Next(11) * 10 : random.NextDouble() * 100;
    }

    static bool Inside(IReadOnlyList<IReadOnlyList<(double X, double Y)>> figures, double x, double y, bool evenOdd)
    {
        var winding = 0;
        foreach (var figure in figures)
        {
            for (var index = 0; index < figure.Count; index++)
            {
                var from = figure[index];
                var to = figure[(index + 1) % figure.Count];
                if (from.Y <= y != to.Y <= y &&
                    from.X + (to.X - from.X) * (y - from.Y) / (to.Y - from.Y) < x)
                {
                    winding += from.Y < to.Y ? 1 : -1;
                }
            }
        }

        return evenOdd ? winding % 2 != 0 : winding != 0;
    }
}
