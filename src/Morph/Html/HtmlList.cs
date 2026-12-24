/// <summary>
/// A list being read.
/// </summary>
sealed class HtmlList
{
    /// <summary>The outermost list this is in, itself when it is in none.</summary>
    public required IElement Outermost { get; init; }

    /// <summary>How many lists are around it.</summary>
    public required int Level { get; init; }

    /// <summary>The number of the item to come, counted in a bulleted list too: an item may be numbered by itself.</summary>
    public required int Number { get; set; }

    /// <summary>
    /// What marks the items to come. An item's own <c>type</c> changes it for those after it too, and an item's own
    /// <c>list-style-type</c> does not, both as in Word.
    /// </summary>
    public required HtmlListMarker Marker { get; set; }
}
