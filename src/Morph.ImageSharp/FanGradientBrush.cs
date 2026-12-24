/// <summary>
/// A <see cref="PlacedFanGradient"/>: each pixel is of the piece its middle is in, a later piece over an
/// earlier one, so no seam shows between two.
/// </summary>
sealed class FanGradientBrush : SampledBrush
{
    readonly Piece[] pieces;
    readonly (float Position, Vector4 Color)[] stops;

    // From the image's pixels to the coordinates the pieces are in
    readonly Matrix3x2 toGradient;

    public FanGradientBrush(PlacedFanGradient gradient) :
        this(
            [.. gradient.Pieces.Select(Piece.Of)],
            [.. gradient.Stops.Select(_ => ((float) _.Position, ImageSharpShapeDrawing.ParseColor(_.ColorHex, _.Alpha).ToPixel<RgbaVector>().ToScaledVector4()))],
            Matrix3x2.Identity)
    {
    }

    FanGradientBrush(Piece[] pieces, (float Position, Vector4 Color)[] stops, Matrix3x2 toGradient)
    {
        this.pieces = pieces;
        this.stops = stops;
        this.toGradient = toGradient;
    }

    public override Brush Transform(Matrix4x4 matrix, Rectangle sourceInterest, Rectangle preparedInterest)
    {
        if (matrix.IsIdentity ||
            !Matrix3x2.Invert(new(matrix.M11, matrix.M12, matrix.M21, matrix.M22, matrix.M41, matrix.M42), out var back))
        {
            return this;
        }

        return new FanGradientBrush(pieces, stops, back * toGradient);
    }

    protected override void Sample(int x, int y, Span<Vector4> colors)
    {
        // Of the pieces, which are hundreds where the gradient repeats, those these pixels can be in
        var first = Vector2.Transform(new(x + 0.5f, y + 0.5f), toGradient);
        var last = Vector2.Transform(new(x + colors.Length - 0.5f, y + 0.5f), toGradient);
        var crossed = Array.FindAll(pieces, _ => _.Reaches(Vector2.Min(first, last), Vector2.Max(first, last)));
        for (var i = 0; i < colors.Length; i++)
        {
            var point = Vector2.Transform(new(x + i + 0.5f, y + 0.5f), toGradient);
            colors[i] = default;
            for (var index = crossed.Length - 1; index >= 0; index--)
            {
                if (crossed[index].Contains(point))
                {
                    colors[i] = Color(crossed[index].Along(point));
                    break;
                }
            }
        }
    }

    Vector4 Color(float position)
    {
        if (position <= stops[0].Position)
        {
            return stops[0].Color;
        }

        for (var index = 1; index < stops.Length; index++)
        {
            var (to, color) = stops[index];
            if (position <= to)
            {
                var (from, earlier) = stops[index - 1];
                return to <= from ? color : Vector4.Lerp(earlier, color, (position - from) / (to - from));
            }
        }

        return stops[^1].Color;
    }

    sealed record Piece(Vector2[] Outline, Vector2 Low, Vector2 High, Vector2 Start, Vector2 Run)
    {
        public static Piece Of(GradientPiece piece)
        {
            Vector2[] outline = [.. piece.Outline.Select(Point)];
            var start = Point(piece.Start);
            var run = Point(piece.End) - start;
            return new(
                outline,
                outline.Aggregate(Vector2.Min),
                outline.Aggregate(Vector2.Max),
                start,
                run / run.LengthSquared());
        }

        static Vector2 Point((double X, double Y) point) =>
            new((float) point.X, (float) point.Y);

        public float Along(Vector2 point) =>
            Vector2.Dot(point - Start, Run);

        public bool Reaches(Vector2 low, Vector2 high) =>
            low.X <= High.X &&
            high.X >= Low.X &&
            low.Y <= High.Y &&
            high.Y >= Low.Y;

        public bool Contains(Vector2 point)
        {
            if (!Reaches(point, point))
            {
                return false;
            }

            var inside = false;
            for (var index = 0; index < Outline.Length; index++)
            {
                var from = Outline[index];
                var to = Outline[(index + 1) % Outline.Length];
                if (from.Y > to.Y)
                {
                    // Every edge is read the same way up, so two pieces that share one agree on its sides
                    (from, to) = (to, from);
                }

                if (from.Y <= point.Y &&
                    point.Y < to.Y &&
                    point.X < from.X + (point.Y - from.Y) / (to.Y - from.Y) * (to.X - from.X))
                {
                    inside = !inside;
                }
            }

            return inside;
        }
    }
}
