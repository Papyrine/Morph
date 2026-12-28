/// <summary>What a reference names: one cell, a rectangle, whole columns or whole rows.</summary>
enum ReferenceShape
{
    Cell,
    Area,
    Columns,
    Rows,

    /// <summary><c>#REF!</c>: a reference to cells that are gone.</summary>
    Invalid
}

/// <summary>
/// An A1 reference as a formula spells it — <c>$B$2</c>, <c>A1:C9</c>, <c>A:A</c>, <c>3:5</c>, each
/// perhaps on a named sheet — with which of its rows and columns are absolute, which is what a formula
/// copied to another cell moves by (<see cref="Shift"/>).
/// </summary>
sealed record FormulaReference(
    string? Sheet,
    int FirstRow,
    int FirstColumn,
    int LastRow,
    int LastColumn,
    bool FirstRowAbsolute,
    bool FirstColumnAbsolute,
    bool LastRowAbsolute,
    bool LastColumnAbsolute,
    ReferenceShape Shape)
{
    /// <summary>Reads the part after any <c>Sheet!</c>; null when it is not a reference.</summary>
    public static FormulaReference? Parse(string? sheet, CharSpan text)
    {
        if (text.Equals("#REF!", StringComparison.OrdinalIgnoreCase))
        {
            return new(sheet, 0, 0, 0, 0, false, false, false, false, ReferenceShape.Invalid);
        }

        var colon = text.IndexOf(':');
        if (colon < 0)
        {
            if (Cell(text) is not var (r, c, ra, ca))
            {
                return null;
            }

            return new(sheet, r, c, r, c, ra, ca, ra, ca, ReferenceShape.Cell);
        }

        var first = text[..colon];
        var last = text[(colon + 1)..];
        if (Cell(first) is var (r1, c1, ra1, ca1) &&
            Cell(last) is var (r2, c2, ra2, ca2))
        {
            return new(sheet, r1, c1, r2, c2, ra1, ca1, ra2, ca2, ReferenceShape.Area);
        }

        if (Column(first) is var (left, leftAbsolute) &&
            Column(last) is var (right, rightAbsolute))
        {
            return new(sheet, 1, left, CellReference.MaxRow, right, true, leftAbsolute, true, rightAbsolute, ReferenceShape.Columns);
        }

        if (Row(first) is var (top, topAbsolute) &&
            Row(last) is var (bottom, bottomAbsolute))
        {
            return new(sheet, top, 1, bottom, CellReference.MaxColumn, topAbsolute, true, bottomAbsolute, true, ReferenceShape.Rows);
        }

        return null;
    }

    static (int Row, int Column, bool RowAbsolute, bool ColumnAbsolute)? Cell(CharSpan text)
    {
        // The column ends where the row starts: at the first digit, or the $ before it.
        var row = text.IndexOfAnyInRange('0', '9');
        if (row > 0 &&
            text[row - 1] == '$')
        {
            row--;
        }

        if (row > 0 &&
            Column(text[..row]) is var (columnNumber, columnAbsolute) &&
            Row(text[row..]) is var (rowNumber, rowAbsolute))
        {
            return (rowNumber, columnNumber, rowAbsolute, columnAbsolute);
        }

        return null;
    }

    static (int Number, bool Absolute)? Column(CharSpan text)
    {
        var absolute = text.StartsWith('$');
        if (absolute)
        {
            text = text[1..];
        }

        foreach (var ch in text)
        {
            if (!char.IsAsciiLetter(ch))
            {
                return null;
            }
        }

        if (CellReference.ColumnOf(text) is > 0 and var number)
        {
            return (number, absolute);
        }

        return null;
    }

    static (int Number, bool Absolute)? Row(CharSpan text)
    {
        var absolute = text.StartsWith('$');
        if (absolute)
        {
            text = text[1..];
        }

        if (text.Length <= 7 &&
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var number) &&
            number is >= 1 and <= CellReference.MaxRow)
        {
            return (number, absolute);
        }

        return null;
    }

    /// <summary>The rows and columns named, in order whichever way round they were written.</summary>
    public (int FirstRow, int FirstColumn, int LastRow, int LastColumn) Bounds =>
        (Math.Min(FirstRow, LastRow), Math.Min(FirstColumn, LastColumn), Math.Max(FirstRow, LastRow), Math.Max(FirstColumn, LastColumn));

    /// <summary>
    /// The reference a formula copied by rows and columns has: its relative parts move, its absolute
    /// parts stay. Moved off the grid it is <c>#REF!</c>, as Excel makes it.
    /// </summary>
    public FormulaReference Shift(int rows, int columns)
    {
        if (Shape == ReferenceShape.Invalid)
        {
            return this;
        }

        var firstRow = FirstRow;
        var lastRow = LastRow;
        var firstColumn = FirstColumn;
        var lastColumn = LastColumn;
        if (Shape != ReferenceShape.Columns)
        {
            firstRow = Move(FirstRow, FirstRowAbsolute, rows);
            lastRow = Move(LastRow, LastRowAbsolute, rows);
        }

        if (Shape != ReferenceShape.Rows)
        {
            firstColumn = Move(FirstColumn, FirstColumnAbsolute, columns);
            lastColumn = Move(LastColumn, LastColumnAbsolute, columns);
        }

        if (firstRow is < 1 or > CellReference.MaxRow ||
            lastRow is < 1 or > CellReference.MaxRow ||
            firstColumn is < 1 or > CellReference.MaxColumn ||
            lastColumn is < 1 or > CellReference.MaxColumn)
        {
            return this with
            {
                Shape = ReferenceShape.Invalid
            };
        }

        return this with
        {
            FirstRow = firstRow,
            LastRow = lastRow,
            FirstColumn = firstColumn,
            LastColumn = lastColumn
        };
    }

    static int Move(int value, bool absolute, int by)
    {
        if (absolute)
        {
            return value;
        }

        return value + by;
    }

    /// <summary>The reference as a formula spells it, without the sheet.</summary>
    public string Write()
    {
        switch (Shape)
        {
            case ReferenceShape.Invalid:
                return "#REF!";
            case ReferenceShape.Cell:
                return WriteCell(FirstRow, FirstColumn, FirstRowAbsolute, FirstColumnAbsolute);
            case ReferenceShape.Area:
                return $"{WriteCell(FirstRow, FirstColumn, FirstRowAbsolute, FirstColumnAbsolute)}:{WriteCell(LastRow, LastColumn, LastRowAbsolute, LastColumnAbsolute)}";
            case ReferenceShape.Columns:
                return $"{Dollar(FirstColumnAbsolute)}{Letters(FirstColumn)}:{Dollar(LastColumnAbsolute)}{Letters(LastColumn)}";
            default:
                return $"{Dollar(FirstRowAbsolute)}{FirstRow.ToString(CultureInfo.InvariantCulture)}:{Dollar(LastRowAbsolute)}{LastRow.ToString(CultureInfo.InvariantCulture)}";
        }
    }

    static string WriteCell(int rowNumber, int columnNumber, bool rowAbsolute, bool columnAbsolute) =>
        $"{Dollar(columnAbsolute)}{Letters(columnNumber)}{Dollar(rowAbsolute)}{rowNumber.ToString(CultureInfo.InvariantCulture)}";

    static string Letters(int columnNumber)
    {
        var reference = CellReference.Format(columnNumber, 1);
        return reference[..^1];
    }

    static string Dollar(bool absolute)
    {
        if (absolute)
        {
            return "$";
        }

        return string.Empty;
    }
}
