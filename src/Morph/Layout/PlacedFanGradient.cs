using System.Numerics;

/// <summary>
/// A gradient that runs out to the edges of an outline: a piece for each edge, each a linear gradient
/// straight across to it. The pieces meet without a gap, cover the shape and reach past it, so they are
/// drawn clipped to it, and without smoothing where they meet. Drawn in turn: a later one may stand over an
/// earlier.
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
                .Select(_ => Moved(_, transform))
                .ToList()
        };
    }

    static GradientPiece Moved(GradientPiece piece, Matrix3x2 transform)
    {
        var (start, end) = MapAxis(piece.Start, piece.End, transform);
        return new([.. piece.Outline.Select(_ => Map(_, transform))], start, end);
    }
}
