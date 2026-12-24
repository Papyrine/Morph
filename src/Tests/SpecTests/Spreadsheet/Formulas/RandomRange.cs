/// <summary>
/// A range a <see cref="RandomWorkbook"/>'s formula reads as it is filled down: where it is in each row.
/// It keeps to the columns up to <paramref name="most"/>, and one kept <paramref name="above"/> never reaches
/// the row it is read from.
/// </summary>
sealed class RandomRange(int column, int width, int most, RandomRangeShape shape, int rows, int step, bool above)
{
    public int Width { get; } = width;

    public bool IsWhole => shape == RandomRangeShape.Whole && !above;

    /// <summary>One of the same size elsewhere, in the same rows unless it is given another shape.</summary>
    public RandomRange Beside(int other, RandomRangeShape? otherShape) =>
        new(Math.Max(1, Math.Min(other, most - Width + 1)), Width, most, otherShape ?? shape, rows, step, above);

    /// <summary>Its text in a row; null where it has no rows.</summary>
    public string? At(int row)
    {
        if (Bounds(row) is not var (first, last))
        {
            return null;
        }

        if (IsWhole)
        {
            return $"{Name(column)}:{Name(column + Width - 1)}";
        }

        return $"{Name(column)}{first}:{Name(column + Width - 1)}{last}";
    }

    (int First, int Last)? Bounds(int row)
    {
        var lowest = above ? row - 1 : rows + 3;
        var (first, last) = shape switch
        {
            RandomRangeShape.Running => (1, row),
            RandomRangeShape.RunningFrom => (step, row + step),
            RandomRangeShape.Shrinking => (row, rows),
            RandomRangeShape.Falling => (1, rows - row + 1),
            RandomRangeShape.Window => (row, row + step),
            RandomRangeShape.Behind => (Math.Max(1, row - step * 8), row),
            RandomRangeShape.Leaping => (1, row * step % rows + 1),
            RandomRangeShape.Above => (1, row - 1),
            _ => (1, rows)
        };
        last = Math.Min(last, lowest);
        if (last < first)
        {
            return null;
        }

        return (first, last);
    }

    static string Name(int column) =>
        CellReference.Format(column, 1)[..^1];
}
