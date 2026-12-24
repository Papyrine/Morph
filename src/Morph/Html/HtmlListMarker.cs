/// <summary>
/// What marks an item of a list: a bullet, a number written one way or another, or nothing. It is what a
/// <c>type</c> attribute or a <c>list-style-type</c> asks for (Word-probed 2026-12-24; docs/html-import.md, Lists).
/// </summary>
enum HtmlListMarker
{
    /// <summary>No marker, though the item is one of its list.</summary>
    None,

    /// <summary>•</summary>
    Disc,

    /// <summary>◦</summary>
    Circle,

    /// <summary>▪</summary>
    Square,

    Decimal,
    LowerLetter,
    UpperLetter,
    LowerRoman,
    UpperRoman
}
