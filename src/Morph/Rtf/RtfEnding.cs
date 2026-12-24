namespace Morph;

/// <summary>What ends where a group does.</summary>
enum RtfEnding
{
    Nothing,

    /// <summary>A field, its result with it.</summary>
    Field,

    /// <summary>A header, a footer or a note, which has paragraphs of its own.</summary>
    Story,

    /// <summary>A drawing that floats, or a group of them.</summary>
    Shape
}
