/// <summary>
/// The width a table's cells state for a column (<c>w:tcW</c>): points, or a share of the table. A share
/// stands over points where two rows' cells state one of each.
/// </summary>
readonly record struct StatedWidth(float? Points, double? Fraction)
{
    public static StatedWidth? Of(TableCellProperties properties) =>
        properties.WidthFraction is { } fraction
            ? new(null, fraction)
            : properties.WidthPoints is { } points
                ? new((float) points, null)
                : null;

    /// <summary>
    /// The wider of what two rows' cells state for one column, which is the one Word takes: 50pt over
    /// 125pt and 125pt over 50pt both make a column of 125 (read over COM, 2026-12-24).
    /// </summary>
    public static StatedWidth? Larger(StatedWidth? one, StatedWidth? other)
    {
        if (one is not { } first ||
            other is not { } second)
        {
            return one ?? other;
        }

        if (first.Fraction is { } share &&
            second.Fraction is { } otherShare)
        {
            return share >= otherShare ? first : second;
        }

        if (first.Fraction.HasValue ||
            second.Fraction.HasValue)
        {
            return first.Fraction.HasValue ? first : second;
        }

        return first.Points >= second.Points ? first : second;
    }
}
