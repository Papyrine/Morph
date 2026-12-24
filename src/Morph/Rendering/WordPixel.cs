/// <summary>
/// The pixel of Word's 120-dpi grid, 0.6pt, which it starts every line of text, table rule and cell
/// shading on, whatever fraction of one the indents, margins and column widths add up to. Read off Word's
/// XPS with the page's stretch taken out (<see cref="PageStretch"/>), 2026-12-24, <c>_probe_cells</c> 1 to
/// 5 in compatibility modes 12 and 15: page margins, indents, first lines, right indents, <c>w:tblInd</c>
/// and table column widths stepped a twip (a twelfth of a pixel) at a time.
/// </summary>
static class WordPixel
{
    /// <summary>One pixel, in points.</summary>
    internal const double Points = 0.6;

    // How near half a pixel counts as half: positions are summed in floats, and the next step a twip
    // can take from it is a twelfth of a pixel away.
    const double tieTolerance = 0.01;

    /// <summary>
    /// The whole pixel Word puts <paramref name="points"/> on: the nearest one. What is exactly between two
    /// goes up from pixels 0, 2 and 3 of every five and down from 1 and 4, which held for each of 120
    /// indents and 34 page margins half a pixel past a whole one, in both modes. A 2cm margin is one: 1134
    /// twips are 94.5 pixels, and its text stands at 94.
    /// </summary>
    internal static double Nearest(double points)
    {
        var pixels = points / Points;
        var whole = Math.Floor(pixels);
        var past = pixels - whole;
        if (Math.Abs(past - 0.5) < tieTolerance)
        {
            past = (((long) whole % 5 + 5) % 5) is 1 or 4 ? 0 : 1;
        }

        return (past > 0.5 ? whole + 1 : whole) * Points;
    }

    /// <summary>
    /// <paramref name="points"/> in whole pixels, an exact half taken up: how a table's rules stand from
    /// the edge the table is placed against (<c>BorderStroke.CellEdgeLines</c>).
    /// </summary>
    internal static double HalfUp(double points) =>
        Math.Floor(points / Points + 0.5 + noise) * Points;

    /// <summary><paramref name="points"/> in whole pixels, a part of one left off.</summary>
    internal static double Down(double points) =>
        Math.Floor(points / Points + noise) * Points;

    /// <summary><paramref name="points"/> in whole pixels, a part of one made whole.</summary>
    internal static double Up(double points) =>
        Math.Ceiling(points / Points - noise) * Points;

    // What summing positions in floats can leave a whole or half pixel short of itself.
    const double noise = 0.001;
}
