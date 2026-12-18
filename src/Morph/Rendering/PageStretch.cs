/// <summary>
/// Word's printed page is one pixel of its 120-dpi grid larger each way than the paper: it draws a
/// page of P pixels across as P + 1, so every position on it stands (P + 1) / P times as far from the
/// top-left corner as the layout puts it. Read off Word's XPS and its own PDF export, which agree
/// (2026-12-17, <c>_probe_colsnap</c>, <c>_probe_colsnap2</c>, <c>_probe_colsnap3</c>): on a Letter page
/// x runs 1.000975 (1021/1020) and y 1.00075 (1321/1320), on a landscape one x 1.00076 (1321/1320),
/// so the 72pt margin's text starts at 72.075 and a page-wide table's last rule stands 0.7pt right of
/// its place. Text, table rules and shading are stretched; a picture is not, nor a shape: cards/08's
/// photos stand at their margin, 17.85pt, and are exactly their 360pt wide, and far from the corner
/// (<c>_probe_stretch</c>) a floating picture at 450pt, a text box's outline at 250pt, a filled
/// rectangle at 520, 730pt and an inline picture ending at the 576pt margin all stand exactly where
/// they were put, while the text box's own text starts at 324.32 (324 stretched) and the space after
/// the inline picture at 576.55. The painters stretch the page and draw pictures, shapes and WordArt
/// unstretched (<see cref="Unstretched"/>); a text box's lines are lines, and are stretched.
///
/// <para>Only Word prints this way. Excel prints at the printer's resolution and a slide is drawn
/// linearly (<see cref="CompatibilitySettings.DrawsAtLinearAdvances"/>,
/// <see cref="CompatibilitySettings.UsesSlideLinePitch"/>): their pages are not stretched.</para>
/// </summary>
static class PageStretch
{
    /// <summary>One pixel of Word's 120-dpi grid, in points.</summary>
    const double wordPixelPoints = 0.6;

    /// <summary>The stretch of a page laid at <paramref name="settings"/>, each way.</summary>
    internal static (float X, float Y) Of(PageSettings settings, CompatibilitySettings compatibility)
    {
        if (compatibility.DrawsAtLinearAdvances || compatibility.UsesSlideLinePitch)
        {
            return (1, 1);
        }

        return ((float) (1 + wordPixelPoints / settings.WidthPoints), (float) (1 + wordPixelPoints / settings.HeightPoints));
    }

    /// <summary>Whether the page is stretched at all.</summary>
    internal static bool Stretches((float X, float Y) stretch) =>
        stretch is not (1, 1);

    /// <summary>
    /// What undoes the stretch for a picture, a shape or WordArt drawn on a stretched page: the inverse
    /// scale, applied about the page's corner, so the item stands where the layout put it at its own
    /// size.
    /// </summary>
    internal static (float X, float Y) Unstretched((float X, float Y) stretch) =>
        (1 / stretch.X, 1 / stretch.Y);
}
