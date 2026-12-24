/// <summary>
/// A brush that works its colour out for each pixel, for what ImageSharp has no brush of its own for.
/// </summary>
abstract class SampledBrush : Brush
{
    /// <summary>
    /// The colours of a run of pixels from (<paramref name="x"/>, <paramref name="y"/>) of the image to the
    /// right: red, green, blue and opacity, each 0..1 and the colour not multiplied by the opacity.
    /// </summary>
    protected abstract void Sample(int x, int y, Span<Vector4> colors);

    public override BrushRenderer<TPixel> CreateRenderer<TPixel>(Configuration configuration, GraphicsOptions options, int canvasWidth, RectangleF region) =>
        new Renderer<TPixel>(this, configuration, options, canvasWidth);

    public override bool Equals(Brush? other) =>
        ReferenceEquals(this, other);

    public override int GetHashCode() =>
        RuntimeHelpers.GetHashCode(this);

    sealed class Renderer<TPixel>(SampledBrush brush, Configuration configuration, GraphicsOptions options, int canvasWidth) :
        BrushRenderer<TPixel>(configuration, options, canvasWidth)
        where TPixel : unmanaged, IPixel<TPixel>
    {
        // The base's own is not ours to read
        readonly PixelBlender<TPixel> blender = PixelOperations<TPixel>.Instance.GetPixelBlender(options);

        public override void Apply(Span<TPixel> destinationRow, ReadOnlySpan<float> scanline, int x, int y, BrushWorkspace<TPixel> workspace)
        {
            var overlays = workspace.GetOverlays(scanline.Length);
            var colors = workspace.GetBlendScratch(scanline.Length, 1);
            brush.Sample(x, y, colors);
            for (var i = 0; i < colors.Length; i++)
            {
                overlays[i] = TPixel.FromScaledVector4(colors[i]);
            }

            blender.BlendWithCoverage<TPixel>(
                Configuration,
                destinationRow,
                destinationRow,
                overlays,
                Options.BlendPercentage,
                scanline,
                workspace.GetBlendScratch(scanline.Length, 3));
        }
    }
}
