/// <summary>
/// What one set of criteria has come to so far down its ranges, twice, since a running total's and a
/// whole range's are often asked for by turns. The next range down goes on from the longer that is not
/// past it.
/// </summary>
sealed class ConditionalRun
{
    readonly (int Rows, ConditionalTally Tally)[] reached = new (int, ConditionalTally)[2];
    int last;

    public ConditionalTally Tally(IConditionalRows conditions, int rows)
    {
        var nearest = -1;
        for (var index = 0; index < reached.Length; index++)
        {
            if (reached[index].Rows <= rows &&
                (nearest < 0 || reached[index].Rows > reached[nearest].Rows))
            {
                nearest = index;
            }
        }

        if (nearest < 0)
        {
            nearest = 1 - last;
            reached[nearest] = default;
        }

        last = nearest;
        ref var from = ref reached[nearest];
        if (from.Rows == 0 &&
            conditions.Known(rows) is { } known)
        {
            from = (rows, known);
        }

        if (from.Rows < rows)
        {
            conditions.Add(from.Rows, rows, ref from.Tally);
            from.Rows = rows;
        }

        return from.Tally;
    }
}
