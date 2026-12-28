/// <summary>
/// An inline box on a wrapped line as the canonical measurer lays it out — either an image (drawable
/// <see cref="Data"/>: raster bytes or an SVG's raster fallback, with the SVG itself as
/// <see cref="Vector"/> when the reader could take it) or an inline <see cref="ShapeGroup"/>
/// (grouped drawing painted from its child shapes; then <see cref="Data"/> is null) or an inline
/// <see cref="Chart"/>, which the fragmenter composes into the box and which outranks the group. A
/// metafile picture carries its <see cref="Metafile"/>, which the fragmenter composes into the box in
/// place of the bytes. Display
/// <see cref="Width"/>/<see cref="Height"/> in points are the picture's extent — the drawn size —
/// and <see cref="X"/> the offset of its layout box from the line's left edge. The layout box is the
/// extent grown by <see cref="EffectExtent"/> on every side (<see cref="BoxWidth"/>,
/// <see cref="BoxHeight"/>): that box is what the line reserves and what sits on the baseline, with
/// the picture drawn inside it at the left/top edge offsets. The box is unbreakable in the flow — its
/// width counts toward the line width and its height can grow the line. Positioned with its bottom on
/// the text baseline by the fragmenter, <see cref="Raised"/> points above it (below, when negative)
/// where w:position moves its run, and <see cref="Uncut"/> where neither the line nor the paragraph cuts it
/// (<see cref="Run.InlineImageUncut"/>).
///
/// A picture a tracked change inserted or deleted carries its run's properties as <see cref="Revision"/>,
/// whose revision mark says which: the fragmenter draws Word's rules over it and bars its line.
/// </summary>
readonly record struct LaidOutImage(float X, float Width, float Height, byte[]? Data, double RotationDegrees = 0, bool FlipHorizontal = false, bool FlipVertical = false, ImageCrop? Crop = null, InlineShapeGroup? ShapeGroup = null, ImageRecolor? Recolor = null, double Opacity = 1, ImageOutline? Outline = null, ImageEffectExtent? EffectExtent = null, SvgDrawing? Vector = null, ChartModel? Chart = null, MetafileDrawing? Metafile = null, bool ClipToEllipse = false, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? ClipSubpaths = null, LaidOutFraction? Fraction = null, RunProperties? Revision = null, float Raised = 0, ImageSoftening? Softening = null, DrawingShadow? Shadow = null, bool Uncut = false, IReadOnlyList<ShapeLayer>? ClipLayers = null)
{
    public float BoxWidth => Width + (float) ((EffectExtent?.Left ?? 0) + (EffectExtent?.Right ?? 0));

    public float BoxHeight => Height + (float) ((EffectExtent?.Top ?? 0) + (EffectExtent?.Bottom ?? 0));
}
