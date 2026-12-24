/// <summary>
/// Which way a text box's text runs (<c>wps:bodyPr/@vert</c>). Turned, its lines are as long as the box is
/// tall, its insets stay on the sides they are written for, and its anchor counts from the first line's side.
/// </summary>
/// <remarks>
/// Word-probed (2026-12-24, two short paragraphs in a 200 by 100pt box, the anchor top, middle and bottom, each
/// inset 30pt in turn).
/// </remarks>
enum TextBoxDirection
{
    /// <summary>Across the box (<c>horz</c>).</summary>
    Horizontal,

    /// <summary>
    /// Down the box, turned a quarter clockwise, the first line at the right (<c>vert</c>, <c>eaVert</c>).
    /// </summary>
    TopToBottom,

    /// <summary>Up the box, turned a quarter the other way, the first line at the left (<c>vert270</c>).</summary>
    BottomToTop,

    /// <summary>
    /// Down the box as <see cref="TopToBottom"/>, the first line at the left (<c>mongolianVert</c>,
    /// <c>wordArtVert</c> and <c>wordArtVertRtl</c>, which Word draws alike).
    /// </summary>
    TopToBottomRightward
}
