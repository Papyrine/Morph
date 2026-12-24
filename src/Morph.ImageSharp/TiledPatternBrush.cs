/// <summary>
/// A <see cref="PatternFill"/>'s cells laid from the page's corner. ImageSharp's own PatternBrush lays them so
/// too, but has a pixel of one colour or the other and none between, which is right only at 96 dpi.
/// </summary>
sealed class TiledPatternBrush : SampledBrush
{
    readonly PatternFill pattern;
    readonly double pixelsPerPoint;
    readonly float originX;
    readonly float originY;
    readonly int size;
    readonly Vector4[] tile;

    public TiledPatternBrush(PatternFill pattern, double pixelsPerPoint, float originX = 0, float originY = 0)
    {
        this.pattern = pattern;
        this.pixelsPerPoint = pixelsPerPoint;
        this.originX = originX;
        this.originY = originY;
        (size, var pixels) = PatternTile.Render(pattern, pixelsPerPoint);
        tile = new Vector4[size * size];
        for (var i = 0; i < tile.Length; i++)
        {
            tile[i] = new Vector4(pixels[i * 4], pixels[i * 4 + 1], pixels[i * 4 + 2], pixels[i * 4 + 3]) / 255f;
        }
    }

    // The page itself may be drawn shrunk; the shape's own turn never reaches here (Contoured)
    public override Brush Transform(Matrix4x4 matrix, Rectangle sourceInterest, Rectangle preparedInterest) =>
        matrix.IsIdentity
            ? this
            : new TiledPatternBrush(pattern, pixelsPerPoint * matrix.M11, originX * matrix.M11 + matrix.M41, originY * matrix.M22 + matrix.M42);

    protected override void Sample(int x, int y, Span<Vector4> colors)
    {
        var row = Wrap(y - (int) MathF.Round(originY)) * size;
        var column = Wrap(x - (int) MathF.Round(originX));
        for (var i = 0; i < colors.Length; i++)
        {
            colors[i] = tile[row + column];
            column++;
            if (column == size)
            {
                column = 0;
            }
        }
    }

    int Wrap(int value)
    {
        var wrapped = value % size;
        return wrapped < 0 ? wrapped + size : wrapped;
    }
}
