/// <summary>
/// A reference written by the numbers of its row and column, <c>R2C3</c> for <c>C2</c>, as INDIRECT reads one when its
/// second argument says so. One in brackets is counted from the cell that asks, and goes round to the other edge of
/// the sheet past the one: <c>R[-1]C</c> is the cell above, and in the first row the last one. Asked of Excel over COM.
/// </summary>
static class RowColumnText
{
    const string row = @"R(?:(?<row>\d+)|\[(?<down>[+-]?\d*)\])?";
    const string column = @"C(?:(?<column>\d+)|\[(?<across>[+-]?\d*)\])?";

    static readonly Regex place = new(
        $"^(?:(?<rows>{row})(?<both>{column})?|{column})$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.ExplicitCapture);

    static readonly Regex sheet = new("^(?:'(?:[^']|'')+'|[^'!:]+)!", RegexOptions.CultureInvariant);

    /// <summary>The same reference as <c>C2</c>, <c>C2:D5</c>, <c>2:5</c> or <c>C:D</c>, or null where it is none.</summary>
    public static string? ToLetters(string text, int fromRow, int fromColumn)
    {
        var on = sheet.Match(text).Value;
        if (text[on.Length..].Split(':') is not {Length: 1 or 2} ends ||
            Read(ends[0], fromRow, fromColumn) is not { } first)
        {
            return null;
        }

        if (ends.Length == 1)
        {
            return on + (first is {Row: { } oneRow, Column: { } oneColumn}
                ? CellReference.Format(oneColumn, oneRow)
                : $"{Written(first)}:{Written(first)}");
        }

        if (Read(ends[1], fromRow, fromColumn) is not { } last)
        {
            return null;
        }

        // R1C1:C2 is of the first row.
        if (first is {Row: { } same, Column: not null} &&
            last.Row == null)
        {
            last.Row = same;
        }

        return (first.Row == null) == (last.Row == null) &&
               (first.Column == null) == (last.Column == null)
            ? $"{on}{Written(first)}:{Written(last)}"
            : null;
    }

    static string Written((int? Row, int? Column) end) =>
        (end.Column is { } number ? CellReference.Format(number, 1)[..^1] : "") + end.Row?.ToString(CultureInfo.InvariantCulture);

    // The row and the column of one end, null for either that is not said: R2 is all of a row.
    static (int? Row, int? Column)? Read(string text, int fromRow, int fromColumn)
    {
        var match = place.Match(text);
        if (!match.Success)
        {
            return null;
        }

        var hasRow = match.Groups["rows"].Success;
        var hasColumn = !hasRow || match.Groups["both"].Success;
        var foundRow = hasRow ? Number(match.Groups["row"], match.Groups["down"], fromRow, CellReference.MaxRow) : null;
        var foundColumn = hasColumn ? Number(match.Groups["column"], match.Groups["across"], fromColumn, CellReference.MaxColumn) : null;
        if ((hasRow && foundRow == null) ||
            (hasColumn && foundColumn == null))
        {
            return null;
        }

        return (foundRow, foundColumn);
    }

    static int? Number(Group given, Group moved, int from, int most)
    {
        if (given.Success)
        {
            return int.TryParse(given.Value, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= most ? number : null;
        }

        if (!moved.Success ||
            moved.Length == 0)
        {
            return from;
        }

        return int.TryParse(moved.Value, CultureInfo.InvariantCulture, out var by) && Math.Abs((long) by) < most
            ? (from - 1 + by + most) % most + 1
            : null;
    }
}
