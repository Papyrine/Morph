/// <summary>
/// The mark each character of a run is given (<c>w:em</c>), as East Asian text is emphasised. How each is
/// drawn is <see cref="EmphasisMarks"/>'s to say.
/// </summary>
enum EmphasisMark
{
    None,

    /// <summary>A filled dot over the character.</summary>
    Dot,

    /// <summary>A comma over the character.</summary>
    Comma,

    /// <summary>A ring over the character.</summary>
    Circle,

    /// <summary>A filled dot under the character.</summary>
    UnderDot
}
