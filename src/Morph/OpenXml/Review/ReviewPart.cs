/// <summary>The part of the package a tracked change sits in.</summary>
enum ReviewPart
{
    Body,
    Header,
    Footer,
    Footnotes,
    Endnotes,

    /// <summary>The styles, which a paragraph is never in.</summary>
    Styles
}
