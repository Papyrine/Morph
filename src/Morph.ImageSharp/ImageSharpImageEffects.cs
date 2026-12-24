using System.Runtime.InteropServices;

/// <summary>
/// A picture's blip effects as ImageSharp processors.
/// <see cref="ImageSharpRenderContext.GetProcessedImage"/> applies <see cref="Apply"/> as one more
/// step in its decode pipeline, with a recolour of the pixels (<see cref="ImageRecolor.NeedsPixels"/>)
/// already done by <see cref="Load"/>, while <see cref="Bake"/> writes the same effects into PNG bytes for
/// the PDF backend and the HTML export, which embed images rather than filtering them.
/// </summary>
sealed class ImageSharpImageEffects : IImageEffects
{
    /// <summary>
    /// Applies the recolour and the transparency to a decoded image, in that order. Opacity is its
    /// own processor rather than the colour matrix's alpha row: the matrix runs on the pixel's
    /// colour channels and folding alpha in there would depend on whether the filter sees
    /// premultiplied data, which this does not have to know.
    /// </summary>
    public static void Apply(IImageProcessingContext context, ImageRecolor? recolor, double opacity)
    {
        if (recolor is {NeedsPixels: false})
        {
            foreach (var matrix in recolor.Matrices)
            {
                context.Filter(ColorMatrixFor(matrix));
            }
        }

        // a:alphaModFix is a multiplier and may legally exceed 100%, which on an opaque source
        // means no change.
        if (opacity < 1)
        {
            context.Opacity((float) Math.Clamp(opacity, 0, 1));
        }
    }

    /// <summary>
    /// One matrix of a recolour. ImageSharp multiplies the pixel as a row vector, so its matrix is the
    /// transpose of the row-per-output-channel form <see cref="ImageColorMatrix"/> states: each recipe
    /// row becomes a COLUMN here. The last row is the constant, and the alpha column is the identity so a
    /// transparent PNG keeps its cut-out.
    /// </summary>
    static ColorMatrix ColorMatrixFor(ImageColorMatrix matrix)
    {
        var (red, green, blue) = matrix;
        return new(
            red.Red, green.Red, blue.Red, 0,
            red.Green, green.Green, blue.Green, 0,
            red.Blue, green.Blue, blue.Blue, 0,
            0, 0, 0, 1,
            red.Offset, green.Offset, blue.Offset, 0);
    }

    /// <summary>
    /// The picture decoded, with a recolour of the pixels worked out on them before anything scales it,
    /// in one pass. A recolour that is only matrices is left for <see cref="Apply"/>.
    /// </summary>
    public static Image<Rgba32> Load(byte[] data, ImageRecolor? recolor)
    {
        var image = Image.Load<Rgba32>(data);
        if (recolor is {NeedsPixels: true})
        {
            image.ProcessPixelRows(_ =>
            {
                for (var row = 0; row < _.Height; row++)
                {
                    recolor.Apply(MemoryMarshal.AsBytes(_.GetRowSpan(row)));
                }
            });
        }

        return image;
    }

    /// <inheritdoc/>
    public byte[]? Draw(IReadOnlyList<PlacedItem> items, int width, int height, int dpi, RenderFonts fonts)
    {
        using var context = new ImageSharpRenderContext(new(), dpi, fontWidthScale: fonts.WidthScale, fontFallback: fonts.Fallback, fontDirectory: fonts.Directory, deterministicRendering: fonts.Deterministic);
        using var drawn = new Image<Rgba32>(width, height);
        using (var canvas = drawn.Frames.RootFrame.CreateCanvas(Configuration.Default, new()))
        {
            foreach (var item in items)
            {
                ImageSharpPainter.PaintItem(context, canvas, item);
            }
        }

        var pixels = new byte[width * height * 4];
        drawn.CopyPixelDataTo(pixels);
        PixelAlpha.Multiply(pixels);
        return pixels;
    }

    /// <inheritdoc/>
    public byte[]? Bake(byte[] data, ImageRecolor? recolor, double opacity)
    {
        try
        {
            using var image = Load(data, recolor);
            image.Mutate(_ => Apply(_, recolor, opacity));

            // PNG regardless of what came in: the effects can introduce colours a palette or a
            // greyscale source has no room for, and an alpha channel the source may not have had.
            using var buffer = new MemoryStream();
            image.SaveAsPng(buffer);
            return buffer.ToArray();
        }
        catch
        {
            // Undecodable bytes — the caller draws the original image, as it did before any
            // effects existed.
            return null;
        }
    }
}
