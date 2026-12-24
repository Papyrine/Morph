/// <summary>
/// A pattern's cell in a bitmap's pixels: 6pt, however many pixels that is, each the average of what it
/// covers, as PowerPoint 16 has it at 1920 pixels across a 960pt slide (2026-12-24).
/// </summary>
public class PatternTileTests
{
    static readonly PatternFill lines = new()
    {
        Preset = "vert"
    };

    static List<int> FirstRow((int Size, byte[] Pixels) tile) =>
        [.. Enumerable.Range(0, tile.Size).Select(_ => (int) tile.Pixels[_ * 4])];

    [Test]
    public async Task At_96_dpi_a_pattern_pixel_is_a_pixel()
    {
        var tile = PatternTile.Render(lines, 96 / 72.0);

        await Assert.That(tile.Size).IsEqualTo(8);
        await Assert.That(FirstRow(tile)).IsEquivalentTo([0, 255, 255, 255, 255, 255, 255, 255]);
    }

    // A pattern pixel is one and a half of the page's, so every other edge is halfway between the colours
    [Test]
    public async Task At_144_dpi_the_edges_between_pixels_are_averaged()
    {
        var tile = PatternTile.Render(lines, 2);

        await Assert.That(tile.Size).IsEqualTo(12);
        await Assert.That(FirstRow(tile)[0]).IsEqualTo(0);
        await Assert.That(FirstRow(tile)[1]).IsBetween(127, 128);
        await Assert.That(FirstRow(tile)[2]).IsEqualTo(255);
    }

    // At 100 dpi a cell is eight and a third pixels: three of them are twenty-five
    [Test]
    [Arguments(100, 25)]
    [Arguments(120, 10)]
    [Arguments(150, 25)]
    [Arguments(72, 6)]
    public async Task A_tile_is_as_many_cells_as_make_whole_pixels(int dpi, int size) =>
        await Assert.That(PatternTile.Render(lines, dpi / 72.0).Size).IsEqualTo(size);
}
