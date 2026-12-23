/// <summary>
/// A list being read.
/// </summary>
sealed class HtmlList
{
    /// <summary>The outermost list this is in, itself when it is in none.</summary>
    public required IElement Outermost { get; init; }

    /// <summary>How many lists are around it.</summary>
    public required int Level { get; init; }

    /// <summary>The number of the item to come, null in a bulleted list.</summary>
    public int? Number { get; set; }
}
