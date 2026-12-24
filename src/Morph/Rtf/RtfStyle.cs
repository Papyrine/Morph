namespace Morph;

/// <summary>
/// A style of the style sheet, with all it comes to: RTF writes out what a style takes from the one it is based on.
/// </summary>
sealed record RtfStyle(string Name, RtfCharacter Character, RtfParagraph Paragraph)
{
    /// <summary>What a table's style gives each part of the table, over the rest of it and the parts before it.</summary>
    public SortedDictionary<RtfTableParts, (RtfCharacter Character, RtfParagraph Paragraph)> Parts { get; } = [];

    /// <summary>Whether this is the table style of tables that have none.</summary>
    public bool IsPlainTable =>
        Name.Equals("Normal Table", StringComparison.OrdinalIgnoreCase);
}
