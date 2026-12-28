/// <summary>
/// Parsing for A1-style cell references, the only addressing a worksheet uses.
///
/// Columns are bijective base-26 — A..Z, then AA..AZ, BA.. — which is NOT ordinary base-26 because
/// there is no zero digit: AA is 27, not 26. Counting from 1 per letter is what makes it work.
/// </summary>
static class CellReference
{
    // Excel's grid ends at row 1,048,576 and column XFD (16,384) — see "Excel specifications and
    // limits". An index beyond them cannot name a real cell, so it is rejected like any other
    // unreadable reference rather than carried into a SheetRange: a crafted reference at
    // int.MaxValue otherwise turns every `<= range.LastRow` walk into a non-terminating loop,
    // because the increment overflows past the bound (#174).
    public const int MaxRow = 1_048_576;
    public const int MaxColumn = 16_384;

    /// <summary>The 1-based column of a reference such as <c>BC7</c>, or 0 when it cannot be read.</summary>
    public static int ColumnOf(string? reference) =>
        ColumnOf(reference.AsSpan());

    /// <summary>As the other <see cref="ColumnOf(string?)"/>, for part of a longer text.</summary>
    public static int ColumnOf(CharSpan reference)
    {
        var column = 0;
        foreach (var ch in reference)
        {
            var upper = char.ToUpperInvariant(ch);
            if (upper is < 'A' or > 'Z')
            {
                break;
            }

            column = column * 26 + (upper - 'A') + 1;

            // Checked per letter, so the accumulator bails before it can overflow int.
            if (column > MaxColumn)
            {
                return 0;
            }
        }

        return column;
    }

    /// <summary>
    /// The reference for a 1-based column and row — the inverse of <see cref="ColumnOf(string?)"/> and
    /// <see cref="RowOf"/>. Bijective base-26 again, so each letter is taken from the column biased
    /// down by one, most significant last.
    /// </summary>
    public static string Format(int column, int row)
    {
        var letters = new StringBuilder();
        for (var remaining = column; remaining > 0; remaining = (remaining - 1) / 26)
        {
            letters.Insert(0, (char) ('A' + (remaining - 1) % 26));
        }

        return letters.Append(row).ToString();
    }

    /// <summary>The 1-based row of a reference such as <c>BC7</c>, or 0 when it cannot be read.</summary>
    public static int RowOf(string? reference)
    {
        if (string.IsNullOrEmpty(reference))
        {
            return 0;
        }

        var digits = new string([.. reference.SkipWhile(char.IsAsciiLetter).TakeWhile(char.IsAsciiDigit)]);
        if (int.TryParse(digits, out var row) &&
            row <= MaxRow)
        {
            return row;
        }

        return 0;
    }

    /// <summary>
    /// A print area, which besides a cell range may name whole columns (<c>$A:$K</c>) or whole rows
    /// (<c>$1:$40</c>) — the full grid along the axis it leaves out. Excel writes whole columns when a
    /// print area is set by selecting column headers: wedding-budget-template's <c>$A:$K</c> and
    /// to-do-list's <c>$A:$M</c>. Read as no range at all, they let the sheet's formatted-but-empty
    /// columns past the area print too: wedding-budget-template laid out 26 columns for Excel's 11.
    /// The caller clips the result to the cells the sheet carries.
    /// </summary>
    public static SheetRange? ParseArea(string? reference)
    {
        if (ParseRange(reference) is { } range)
        {
            return range;
        }

        if (string.IsNullOrWhiteSpace(reference))
        {
            return null;
        }

        var bare = reference;
        var bang = bare.LastIndexOf('!');
        if (bang >= 0)
        {
            bare = bare[(bang + 1)..];
        }

        var parts = bare.Replace("$", string.Empty, StringComparison.Ordinal).Split(':');
        if (parts.Length != 2)
        {
            return null;
        }

        if (parts.All(_ => _.Length > 0 &&
                           _.All(char.IsAsciiLetter)) &&
            ColumnOf(parts[0] + "1") is > 0 and var firstColumn &&
            ColumnOf(parts[1] + "1") is > 0 and var lastColumn)
        {
            return new(1, Math.Min(firstColumn, lastColumn), MaxRow, Math.Max(firstColumn, lastColumn));
        }

        if (parts.All(_ => _.Length > 0 &&
                           _.All(char.IsAsciiDigit)) &&
            RowOf("A" + parts[0]) is > 0 and var firstRow &&
            RowOf("A" + parts[1]) is > 0 and var lastRow)
        {
            return new(Math.Min(firstRow, lastRow), 1, Math.Max(firstRow, lastRow), MaxColumn);
        }

        return null;
    }

    /// <summary>
    /// Every range a print area names, in the order it names them: <c>Sheet1!$A$1:$B$2,Sheet1!$A$8:$B$9</c>
    /// is two. A comma in a quoted sheet name parts nothing, and a part that names no range
    /// (<c>#REF!</c>) is left out.
    /// </summary>
    public static IReadOnlyList<SheetRange> ParseAreas(string? reference)
    {
        var areas = new List<SheetRange>();
        var quoted = false;
        var start = 0;
        for (var i = 0; i <= reference?.Length; i++)
        {
            // A quote inside a name is written twice, so it leaves the name and enters it again
            if (i < reference.Length &&
                reference[i] == '\'')
            {
                quoted = !quoted;
            }

            if (i < reference.Length &&
                (quoted || reference[i] != ','))
            {
                continue;
            }

            if (ParseArea(reference[start..i]) is { } area)
            {
                areas.Add(area);
            }

            start = i + 1;
        }

        return areas;
    }

    /// <summary>Parses an <c>A1:F19</c> range, or a single <c>A1</c>, into inclusive bounds.</summary>
    public static SheetRange? ParseRange(string? reference)
    {
        if (string.IsNullOrWhiteSpace(reference))
        {
            return null;
        }

        // A range may be sheet-qualified ('My Sheet'!$B$2:$F$19) and is usually absolute.
        var bare = reference;
        var bang = bare.LastIndexOf('!');
        if (bang >= 0)
        {
            bare = bare[(bang + 1)..];
        }

        bare = bare.Replace("$", string.Empty, StringComparison.Ordinal);

        var parts = bare.Split(':');
        var firstColumn = ColumnOf(parts[0]);
        var firstRow = RowOf(parts[0]);
        if (firstColumn == 0 || firstRow == 0)
        {
            return null;
        }

        if (parts.Length == 1)
        {
            return new(firstRow, firstColumn, firstRow, firstColumn);
        }

        var lastColumn = ColumnOf(parts[1]);
        var lastRow = RowOf(parts[1]);
        if (lastColumn == 0 || lastRow == 0)
        {
            // Half a range is no range: folding the 0 sentinel into Min/Max would fabricate a
            // FirstRow or FirstColumn of 0, one off the top of a grid that counts from 1.
            return null;
        }

        return new(
            Math.Min(firstRow, lastRow),
            Math.Min(firstColumn, lastColumn),
            Math.Max(firstRow, lastRow),
            Math.Max(firstColumn, lastColumn));
    }
}

/// <summary>An inclusive rectangle of cells, 1-based on both axes.</summary>
readonly record struct SheetRange(int FirstRow, int FirstColumn, int LastRow, int LastColumn)
{
    public bool IsEmpty => LastRow < FirstRow || LastColumn < FirstColumn;

    public int RowCount => Math.Max(0, LastRow - FirstRow + 1);

    public int ColumnCount => Math.Max(0, LastColumn - FirstColumn + 1);

    public bool ContainsRow(int row) => row >= FirstRow &&
                                        row <= LastRow;

    /// <summary>Whether some cell is in both.</summary>
    public bool Overlaps(SheetRange other) =>
        !Intersect(other).IsEmpty;

    /// <summary>The smallest range holding both.</summary>
    public SheetRange Union(SheetRange other) =>
        new(
            Math.Min(FirstRow, other.FirstRow),
            Math.Min(FirstColumn, other.FirstColumn),
            Math.Max(LastRow, other.LastRow),
            Math.Max(LastColumn, other.LastColumn));

    /// <summary>This range clipped to <paramref name="bounds"/>, for a print area inside a used range.</summary>
    public SheetRange Intersect(SheetRange bounds) =>
        new(
            Math.Max(FirstRow, bounds.FirstRow),
            Math.Max(FirstColumn, bounds.FirstColumn),
            Math.Min(LastRow, bounds.LastRow),
            Math.Min(LastColumn, bounds.LastColumn));
}
