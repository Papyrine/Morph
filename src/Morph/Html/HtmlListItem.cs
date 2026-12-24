/// <summary>
/// An item of a list, whose marker stands before the first paragraph in it and no other.
/// </summary>
sealed class HtmlListItem
{
    public required HtmlList List { get; init; }

    /// <summary>The item's number in its list.</summary>
    public required int Number { get; init; }

    public required HtmlListMarker Marker { get; init; }

    /// <summary>The space the item's own style asks for over and under its first paragraph, null where it does not.</summary>
    public double? Top { get; init; }

    /// <inheritdoc cref="Top"/>
    public double? Bottom { get; init; }

    /// <summary>Whether a paragraph has the marker already, or the place of one the item goes without.</summary>
    public bool IsMarked { get; set; }
}
