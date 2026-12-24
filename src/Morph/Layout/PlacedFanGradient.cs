using System.Numerics;

/// <summary>
/// A gradient that runs out to the edges of an outline: a piece for each edge, each a linear gradient
/// straight across to it. The pieces meet without a gap, cover the shape and reach past it, so they are
/// drawn clipped to it, and without smoothing where they meet.
/// </summary>
sealed record PlacedFanGradient(
    IReadOnlyList<GradientPiece> Pieces,
    IReadOnlyList<GradientStop> Stops) :
    PlacedGradient(Stops)
{
    public override PlacedGradient Transformed(Matrix3x2 transform)
    {
        if (transform.IsIdentity)
        {
            return this;
        }

        return this with
        {
            Pieces = Pieces
                .Select(_ => new GradientPiece(
                    [.. _.Outline.Select(point => Map(point, transform))],
                    Map(_.Start, transform),
                    Map(_.End, transform)))
                .ToList()
        };
    }
}
