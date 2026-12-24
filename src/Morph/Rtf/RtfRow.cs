namespace Morph;

/// <summary>What <c>\trowd</c> and the control words after it say of a table's row. Lengths are in twips.</summary>
sealed record RtfRow
{
    /// <summary>The most cells a row has, Word's own limit.</summary>
    public const int MaxCells = 63;

    /// <summary>The cells, in order. A list of its own for each cell ended.</summary>
    public IReadOnlyList<RtfCell> Cells { get; init; } = [];

    /// <summary>What has been said of the cell that is yet to end.</summary>
    public RtfCell Next { get; init; } = new();

    public int Style { get; init; }

    /// <summary>Where the row starts, from the margin.</summary>
    public int Left { get; init; }

    /// <summary>
    /// Where the table starts, as Word says it beside <see cref="Left"/>, which is where the row's lines start in
    /// older versions of it. Null where the file does not say.
    /// </summary>
    public int? Indent { get; init; }

    /// <summary>Half the space between the text of two cells, which is each cell's margin at its sides.</summary>
    public int Gap { get; init; }

    public int? TopMargin { get; init; }
    public int? LeftMargin { get; init; }
    public int? BottomMargin { get; init; }
    public int? RightMargin { get; init; }

    /// <summary>The value of <c>w:jc</c>.</summary>
    public string Alignment { get; init; } = "left";

    /// <summary>The least height, or an exact one less than nothing.</summary>
    public int Height { get; init; }

    public int Spacing { get; init; }
    public bool Header { get; init; }
    public bool KeepsWhole { get; init; }
    public bool RightToLeft { get; init; }
    public bool AutoFits { get; init; }

    /// <summary>
    /// What <see cref="Width"/> is: 2 for fiftieths of a percent of the page's and 3 for twips. With any other the
    /// table is as wide as its cells.
    /// </summary>
    public int WidthKind { get; init; }

    public int Width { get; init; }

    /// <summary>The parts of the table's style that are in use, as <c>w:tblLook</c> has them.</summary>
    public RtfTableParts Look { get; init; } = RtfTableParts.Band1Horz | RtfTableParts.Band1Vert;
}
