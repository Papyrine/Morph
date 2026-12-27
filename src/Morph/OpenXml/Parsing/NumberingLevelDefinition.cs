/// <summary>
/// Internal class to store numbering level definitions.
/// </summary>
sealed record NumberingLevelDefinition
{
    public string LevelText { get; init; } = "";
    public string? FontFamily { get; init; }
    public double? FontSizePoints { get; init; }
    public string? ColorHex { get; init; }

    /// <summary>The level's own <c>w:rPr</c> as it stands in the file (<c>DocumentParser.MarkerLook</c> reads it).</summary>
    public NumberingSymbolRunProperties? RunProperties { get; init; }

    public double LeftIndentPoints { get; init; }
    public double HangingIndentPoints { get; init; }
    public bool IsBullet { get; init; }

    /// <summary>
    /// What the level starts at after a <c>w:startOverride</c> of this list, and after a paragraph of this
    /// list has restarted it.
    /// </summary>
    public int StartNumber { get; init; }

    /// <summary>
    /// What the level starts at when nothing has counted it: the abstract list's, whatever start a
    /// <c>w:lvl</c> in a <c>w:lvlOverride</c> has.
    /// </summary>
    public int FirstNumber { get; init; }

    public NumberFormatValues NumberFormat { get; init; } = NumberFormatValues.Decimal;

    /// <summary><c>w:isLgl</c>: the label writes every level's number in decimal.</summary>
    public bool IsLegal { get; init; }

    /// <summary><c>w:lvlJc="right"</c> — the marker right-aligns at the number position
    /// (see <see cref="NumberingInfo.MarkerRightAligned"/> for the probe law).</summary>
    public bool RightAligned { get; init; }

    public ListMarkerSuffix Suffix { get; init; }

    /// <summary>
    /// OOXML <c>w:lvlRestart</c>. <c>null</c> = default behaviour (restart whenever any
    /// shallower level increments). <c>0</c> = never restart. A positive value <c>K</c>
    /// means restart only when an item at level <c>K-1</c> or shallower increments.
    /// </summary>
    public int? LevelRestart { get; init; }
}
