/// <summary>
/// A pattern's cell as pixels, for a raster painter to repeat from the page's corner.
/// </summary>
/// <remarks>
/// Each pixel is the average of what of the pattern it covers, as PowerPoint 16 has it: at 1920 pixels
/// across, where a pattern pixel is one and a half of the picture's, the edges between the two colours come
/// out halfway between them (2026-12-24). The cell's side is often no whole number of pixels, so the tile
/// is as many cells as make one.
/// </remarks>
static class PatternTile
{
    const int mostCells = 16;

    /// <summary>The tile's side in pixels, and its pixels: red, green, blue and opacity, a row at a time.</summary>
    public static (int Size, byte[] Pixels) Render(PatternFill pattern, double pixelsPerPoint)
    {
        var (cells, size) = Fit(PatternFill.CellPoints * pixelsPerPoint);
        var across = Coverage(size, cells * PatternCells.Size);
        var shares = PatternCells.Shares(pattern.Preset);
        var pixels = new byte[size * size * 4];
        for (var row = 0; row < size; row++)
        {
            for (var column = 0; column < size; column++)
            {
                var share = 0d;
                foreach (var (y, height) in across[row])
                {
                    foreach (var (x, width) in across[column])
                    {
                        share += shares[y % PatternCells.Size * PatternCells.Size + x % PatternCells.Size] * width * height;
                    }
                }

                var (color, alpha) = pattern.Mixed(Math.Clamp(share, 0, 1));
                color.TryParse(out var red, out var green, out var blue);
                var index = (row * size + column) * 4;
                pixels[index] = red;
                pixels[index + 1] = green;
                pixels[index + 2] = blue;
                pixels[index + 3] = (byte) Math.Round(alpha * 255);
            }
        }

        return (size, pixels);
    }

    // The fewest cells whose side is within a hundredth of a whole number of pixels, or nearest to one
    static (int Cells, int Size) Fit(double cell)
    {
        var best = (Cells: 1, Size: Math.Max(1, (int) Math.Round(cell)));
        var nearest = double.MaxValue;
        for (var cells = 1; cells <= mostCells; cells++)
        {
            var size = Math.Max(1, (int) Math.Round(cell * cells));
            var off = Math.Abs(cell * cells - size) / cells;
            if (off < nearest - 1e-9)
            {
                best = (cells, size);
                nearest = off;
            }

            if (off < 0.01)
            {
                break;
            }
        }

        return best;
    }

    // For each pixel along a side, the pattern pixels it covers and how much of it each is
    static List<(int Index, double Share)>[] Coverage(int size, int patternPixels)
    {
        var step = (double) patternPixels / size;
        var coverage = new List<(int Index, double Share)>[size];
        for (var pixel = 0; pixel < size; pixel++)
        {
            var from = pixel * step;
            var to = from + step;
            var covered = new List<(int Index, double Share)>();
            for (var index = (int) from; index < to && index < patternPixels; index++)
            {
                var overlap = Math.Min(to, index + 1) - Math.Max(from, index);
                if (overlap > 1e-9)
                {
                    covered.Add((index, overlap / step));
                }
            }

            coverage[pixel] = covered;
        }

        return coverage;
    }
}
