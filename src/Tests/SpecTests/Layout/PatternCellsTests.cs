/// <summary>
/// The preset patterns' cells and their colours, as read off PowerPoint 16's export (2026-12-24).
/// </summary>
public class PatternCellsTests
{
    static string Rows(string preset)
    {
        var shares = PatternCells.Shares(preset);
        return string.Join('/', Enumerable.Range(0, PatternCells.Size)
            .Select(row => string.Concat(Enumerable.Range(0, PatternCells.Size)
                .Select(_ => shares[row * PatternCells.Size + _] > 0.5 ? '#' : '.'))));
    }

    [Test]
    [Arguments("pct5", "#......./......../......../......../....#.../......../......../........")]
    [Arguments("pct50", "#.#.#.#./.#.#.#.#/#.#.#.#./.#.#.#.#/#.#.#.#./.#.#.#.#/#.#.#.#./.#.#.#.#")]
    [Arguments("horzBrick", "########/#......./#......./#......./########/....#.../....#.../....#...")]
    [Arguments("wave", "......../...##.../..#..#.#/##....../......../...##.../..#..#.#/##......")]
    [Arguments("sphere", ".###.###/#...#..#/#...####/#...####/.###.###/#..##.../#####.../#####...")]
    [Arguments("wdUpDiag", "#.....##/.....###/....###./...###../..###.../.###..../###...../##.....#")]
    public async Task Cells_are_powerpoints(string preset, string expected) =>
        await Assert.That(Rows(preset)).IsEqualTo(expected);

    // Every name of the schema's enumeration has a cell of its own
    [Test]
    public async Task Every_preset_has_a_cell()
    {
        await Assert.That(PatternCells.Presets.Count).IsEqualTo(54);
        await Assert.That(PatternCells.Presets.Select(Rows).Distinct().Count()).IsGreaterThan(40);
        await Assert.That(Rows("unknown")).IsEqualTo(Rows("pct5"));
    }

    // PowerPoint smooths the three thin lines from corner to corner, and no other: black on white is 21 on
    // the line and 191 beside it
    [Test]
    [Arguments("upDiag", 21, 191)]
    [Arguments("dnDiag", 21, 191)]
    [Arguments("ltUpDiag", 0, 255)]
    public async Task Thin_diagonals_are_smoothed(string preset, int line, int beside)
    {
        var pattern = new PatternFill
        {
            Preset = preset
        };
        var greys = PatternCells.Shares(preset)
            .Distinct()
            .Order()
            .Select(_ => Convert.ToInt32(pattern.Mixed(_).ColorHex[..2], 16))
            .ToList();

        await Assert.That(greys).Contains(255);
        await Assert.That(greys).Contains(line);
        await Assert.That(greys).Contains(beside);
        await Assert.That(greys.Count).IsEqualTo(beside == 255 ? 2 : 3);
    }

    // The rectangles of a cell's shares cover each pixel once
    [Test]
    public async Task Rectangles_cover_the_cell()
    {
        foreach (var preset in PatternCells.Presets)
        {
            var shares = PatternCells.Shares(preset);
            var covered = new int[PatternCells.Size * PatternCells.Size];
            foreach (var share in shares.Distinct())
            {
                foreach (var (x, y, width, height) in PatternCells.Rectangles(shares, share))
                {
                    for (var row = y; row < y + height; row++)
                    {
                        for (var column = x; column < x + width; column++)
                        {
                            covered[row * PatternCells.Size + column] += shares[row * PatternCells.Size + column] == share ? 1 : 10;
                        }
                    }
                }
            }

            await Assert.That(covered.All(_ => _ == 1)).IsTrue().Because(preset);
        }
    }

    // An opaque background goes under the whole cell, so no seam shows; one that is not lies under nothing
    [Test]
    [Arguments(1d, 64)]
    [Arguments(0.5, 42)]
    public async Task Layers_do_not_show_through_one_another(double alpha, int background)
    {
        var pattern = new PatternFill
        {
            Preset = "horzBrick",
            BackAlpha = alpha
        };

        var layers = pattern.Layers();

        await Assert.That(layers.Count).IsEqualTo(2);
        await Assert.That(layers[0].Rectangles.Sum(_ => _.Width * _.Height)).IsEqualTo(background);
        await Assert.That(layers[1].Rectangles.Sum(_ => _.Width * _.Height)).IsEqualTo(22);
    }
}
