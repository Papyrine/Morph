namespace Morph;

/// <summary>
/// Paragraphs that follow one another: the document's own, or a header's, a footer's or a note's, which stand in
/// the middle of a paragraph of the document.
/// </summary>
sealed class RtfStory(DraftPart part, RtfStory? above = null)
{
    public DraftPart Part { get; } = part;

    /// <summary>The story this one interrupts.</summary>
    public RtfStory? Above { get; } = above;

    /// <summary>The element that closes round it in its part, for a note, which is one of many in its part.</summary>
    public string? Wrapping { get; init; }

    /// <summary>Whether it is what a drawing that floats says.</summary>
    public bool IsBox { get; init; }

    /// <summary>What the number of the note is written as in the note, null outside one.</summary>
    public string? NoteNumber { get; init; }

    /// <summary>The runs of the paragraph that is yet to end, each the look of its text and its markup.</summary>
    public List<(RtfCharacter Look, string? Link, StringBuilder Markup)> Runs { get; } = [];

    /// <summary>Whether the last run ends in text, which more can be added to.</summary>
    public bool IsInText { get; set; }

    /// <summary>The look of a note's number, where one has been put in the text and its note is to follow.</summary>
    public RtfCharacter? NoteMark { get; set; }

    /// <summary>The bookmarks that start or end in that paragraph, which are put at its start.</summary>
    public StringBuilder Bookmarks { get; } = new();

    /// <summary>The list of the paragraph before, which one that says the same goes on with.</summary>
    public int LastList { get; set; }

    /// <summary>The tables the next paragraph may stand in, from the outermost.</summary>
    public List<RtfTable> Tables { get; } = [];

    /// <summary>Where the next paragraph goes: the open cell, or the part itself.</summary>
    public StringBuilder Blocks => Tables.Count == 0 ? Part.Markup : Tables[^1].Cell;
}
