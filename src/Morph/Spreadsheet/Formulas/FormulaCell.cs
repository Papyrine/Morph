/// <summary>
/// A cell as the calculation sees it: its value, and the formula it is worked out from if it has one.
/// <see cref="Cached"/> is what the file held, which a formula the engine cannot work out keeps.
/// </summary>
sealed class FormulaCell(int row, int column, int sheet)
{
    public int Row { get; } = row;

    public int Column { get; } = column;

    /// <summary>Its sheet, by its place in the workbook.</summary>
    public int Sheet { get; } = sheet;

    public FormulaValue Value { get; set; }

    /// <summary>The value the file held for the cell when it was read.</summary>
    public FormulaValue Cached { get; set; }

    /// <summary>The formula's text without its <c>=</c>, a shared formula's moved to this cell.</summary>
    public string? Formula { get; set; }

    /// <summary>An array formula's cells (<c>t="array"</c>), this cell their first.</summary>
    public SheetRange? ArrayRange { get; set; }

    /// <summary>
    /// Whether an array formula is one Excel 365 keeps so because it could have come to an array (<c>cm</c>), and
    /// not one entered with Ctrl+Shift+Enter: it fills as many cells as it comes to, and the two take a list of
    /// values in a lookup differently.
    /// </summary>
    public bool Dynamic { get; set; }

    /// <summary>The formula that fills this cell, which has nothing of its own in it (<see cref="Dynamic"/>).</summary>
    public FormulaCell? SpilledFrom { get; set; }

    /// <summary>How many rows and columns what a <see cref="Dynamic"/> formula came to has, whether it fills them or not.</summary>
    internal (int Rows, int Columns) Extent { get; set; }

    /// <summary>Whether something is in the way of filling them, which is <c>#SPILL!</c>.</summary>
    internal bool IsBlocked { get; set; }

    /// <summary>What was in the cells it fills, for a formula that the engine cannot work out.</summary>
    internal FormulaValue[,]? Kept { get; set; }

    /// <summary>A formula the engine leaves alone: a data table's, or one in a block an array formula fills.</summary>
    public bool Fixed { get; set; }

    internal FormulaNode? Node { get; set; }

    internal CellState State { get; set; }

    /// <summary>Whether the formula used a function the engine has not got, so its value is the file's.</summary>
    public bool Unsupported { get; set; }

    /// <summary>Whether the value rests on TODAY, NOW, RAND and the like, here or in a cell it reads.</summary>
    public bool Volatile { get; set; }

    /// <summary>Whether the formula is a SUBTOTAL or AGGREGATE, which SUBTOTAL leaves out of its ranges.</summary>
    internal bool Subtotal { get; set; }

    /// <summary>The formula's place among its column's, while the workbook is worked out.</summary>
    internal int Place { get; set; }

    /// <summary>The cell's element in the sheet it was read from, which the results are written back to.</summary>
    public DocumentFormat.OpenXml.Spreadsheet.Cell? Element { get; set; }

    public bool HasFormula => Formula != null;
}

/// <summary>Where a cell is in being worked out. One not being worked out, its value the file's, is as good as done.</summary>
enum CellState : byte
{
    Computed,
    Pending,
    Computing
}
