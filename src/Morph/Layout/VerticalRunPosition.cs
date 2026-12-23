/// <summary>
/// Where a superscript or subscript run (<c>w:vertAlign</c>) sits and how big it draws — XPS-read on
/// <c>_probe_subsup</c> / <c>_probe_subsup2</c> (2026-09-05; Calibri at 12/24/36/48/72/96pt, Times
/// New Roman, Arial, Verdana, Georgia, Segoe UI and Cambria at 96pt, Times and Arial at 48pt):
/// <list type="bullet">
/// <item><b>Size</b>: 65% of the run size for every face measured but Cambria (60%) — 12pt draws at
/// 7.8, 48 at 31.2, 96 at 62.4 — and never the 58% LibreOffice convention this replaced. Word rounds
/// that em to its 120-dpi grid; Morph keeps the nominal value, as it does for every glyph size.</item>
/// <item><b>Superscript</b>: raised by a third of the run size. Times, Arial and Verdana read exactly
/// 0.35 × size, Calibri 0.333 at every size from 24pt up (53px of 160 at 96pt), Segoe UI 0.369 and
/// Cambria 0.381 — a per-face term with no OS/2 metric that fits it (Georgia alone lands on its OS/2
/// <c>ySuperscriptYOffset</c>, 0.269). A third is within 3px of every face at 96pt.</item>
/// <item><b>Subscript</b>: lowered by 35% of the font's descent — the reduced glyph's descent bottom
/// stays on the full-size descent bottom (1 − 0.65). Calibri 0.094 × size against a 0.269 descent,
/// Times 0.075 against 0.216, Segoe UI 0.088 against 0.251, all within a pixel.</item>
/// </list>
/// The engine measures the run at the reduced size (<c>CanonicalParagraphMeasurer.Flatten</c>) and
/// carries the shift on the placed run (<see cref="PlacedRun.BaselineShift"/>), which every painter
/// subtracts from the line baseline. Before this the runs were measured full-size, drawn at 58%, and
/// sat ON the baseline.
/// <para>
/// DrawingML text says how far instead (<c>a:rPr/@baseline</c>, <see cref="RunProperties.BaselineOffset"/>).
/// PowerPoint 16 raises the run by that share of its size and draws it at two thirds, whatever the share:
/// a 72pt H, 46.1pt tall, came out 30.75 tall and 21.7, 43.1 and 72pt up for 30, 60 and 100%, and 17.6
/// down for -25%; a 48pt one to match (2026-12-24).
/// </para>
/// </summary>
static class VerticalRunPosition
{
    /// <summary>The reduced size as a fraction of the run size.</summary>
    internal const double ReducedScale = 0.65;

    const double slideReducedScale = 2 / 3.0;

    /// <summary>What a run's size is drawn at: all of it, but for a superscript or subscript.</summary>
    internal static double Scale(RunProperties properties)
    {
        if (properties.VerticalAlignment == VerticalRunAlignment.Baseline)
        {
            return 1;
        }

        return properties.BaselineOffset == null ? ReducedScale : slideReducedScale;
    }

    /// <summary>The size a run draws and measures at.</summary>
    internal static double RenderSizePoints(RunProperties properties) =>
        properties.FontSizePoints * Scale(properties);

    /// <summary>
    /// How far above the line baseline the run's own baseline sits, in points — positive for a
    /// superscript, negative for a subscript, zero otherwise. <paramref name="descentPoints"/> is the
    /// full-size font descent.
    /// </summary>
    internal static float BaselineShiftPoints(RunProperties properties, double descentPoints) =>
        properties.VerticalAlignment switch
        {
            not VerticalRunAlignment.Baseline when properties.BaselineOffset is { } offset => (float) (properties.FontSizePoints * offset),
            VerticalRunAlignment.Superscript => (float) (properties.FontSizePoints / 3),
            VerticalRunAlignment.Subscript => (float) (-(1 - ReducedScale) * descentPoints),
            _ => 0f
        };
}
