/// <summary>
/// A picture's outline (<c>pic:spPr/a:ln</c>): Word's "Simple Frame" picture styles are a wide
/// solid line, usually white, stroked around the picture. The layout room it needs comes from
/// <see cref="ImageEffectExtent"/>, not from the line. newsletters/01's photos carry a 7pt white line
/// on every picture, the frame the engine had been dropping.
/// <para>
/// Where Word strokes it depends on whether the picture has a 3-D bevel
/// (<see cref="ImageOutlinePlacement"/>). Without one the line lies entirely OUTSIDE the picture's
/// extent, whatever <c>a:ln/@algn</c> says — <c>_probe_picln2</c> (2026-09-06): a 12pt line on a
/// 150×112.5pt picture strokes the band from the picture edge to 12pt beyond it for <c>ctr</c> and
/// <c>in</c> alike, and a 24pt line the band to 24pt beyond. With an <c>a:sp3d/a:bevelT</c> Word
/// draws the picture through its 3-D path, which honours <c>algn</c>: <c>_probe_picln4</c>
/// (2026-12-16), a 150×100pt picture with a 5pt yellow edge and green stripes every 15pt, under red
/// 12pt and 24pt lines. A centred 12pt line frames it 162pt across around a 138pt opening under a
/// 2pt-wide and a 10pt-wide bevel alike, and a 24pt line 174pt around 126: the extent ± half the
/// line. With <c>in</c> a 12pt line frames it 150pt around 126, all inside. The picture is never scaled: the yellow edge is under the line and the
/// stripes keep their 15pt pitch. An <c>a:sp3d</c> with only a contour colour, as on newsletters/01's
/// first pages, keeps the outside band.
/// </para>
/// </summary>
/// <param name="WidthPoints">How wide the line is.</param>
/// <param name="ColorHex">Its colour.</param>
/// <param name="Alpha">How opaque it is, from 0 to 1.</param>
/// <param name="Placement">Where it lies against the picture's edge.</param>
/// <param name="Join">How its corners are drawn.</param>
/// <param name="Dashes">Its dashes and the gaps between them, in multiples of its width; null for a whole line.</param>
/// <param name="RoundCap">Whether the dashes end round.</param>
sealed record ImageOutline(
    double WidthPoints,
    string ColorHex,
    double Alpha,
    ImageOutlinePlacement Placement = ImageOutlinePlacement.Outside,
    StrokeJoin Join = default,
    IReadOnlyList<double>? Dashes = null,
    bool RoundCap = false)
{
    /// <summary>
    /// How far the stroke's path stands outside the picture's edge: half the line for a band
    /// outside, none for a centred line, and half the line in for a band inside.
    /// </summary>
    public double PathOffset =>
        Placement switch
        {
            ImageOutlinePlacement.Centred => 0,
            ImageOutlinePlacement.Inside => -WidthPoints / 2,
            _ => WidthPoints / 2
        };
}

/// <summary>Where a picture's <see cref="ImageOutline"/> lies against the picture's edge.</summary>
enum ImageOutlinePlacement
{
    /// <summary>From the edge to the line's width beyond it: a picture without a bevel.</summary>
    Outside,

    /// <summary>Centred on the edge, over the picture's own edge: a bevelled picture's <c>algn="ctr"</c>.</summary>
    Centred,

    /// <summary>From the edge to the line's width in, over the picture: a bevelled picture's <c>algn="in"</c>.</summary>
    Inside
}
