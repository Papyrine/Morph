/// <summary>
/// A picture's blip effects as Skia primitives. <see cref="SkiaPainter"/> draws through
/// <see cref="Paint"/> — a colour filter for the recolour and the paint's own alpha for the
/// transparency, so neither costs a decode — but for a recolour that is no filter
/// (<see cref="ImageRecolor.NeedsPixels"/>), which <see cref="Recolored"/> decodes the picture with.
/// <see cref="Bake"/> writes the same effects into PNG bytes for the PDF backend and the HTML export, which
/// embed images rather than filtering them.
/// </summary>
sealed class SkiaImageEffects : IImageEffects
{
    /// <summary>
    /// The paint a picture carrying <paramref name="recolor"/> and <paramref name="opacity"/> draws
    /// with, or null when it carries neither and the untouched draw applies. The caller owns the
    /// result. Alpha rides on the paint's colour, whose RGB is ignored when drawing a bitmap. A recolour
    /// of the pixels is not in it: the bitmap drawn is <see cref="Recolored"/>'s.
    /// </summary>
    public static SKPaint? Paint(ImageRecolor? recolor, double opacity)
    {
        var filter = Filter(recolor);
        if (filter is null &&
            opacity >= 1)
        {
            return null;
        }

        return new()
        {
            ColorFilter = filter,
            Color = SKColors.White.WithAlpha(Alpha(opacity))
        };
    }

    /// <summary>
    /// The colour filter for a recolour, or null when there is none to apply: its matrices one after
    /// another, each clamping what it hands on. Skia's colour matrix is 4 rows of 5 (one row per output
    /// channel: its red, green, blue and alpha weights, then a constant), applied to unpremultiplied 0-1
    /// channels — the space <see cref="ImageColorMatrix"/> states its weights in. Alpha is the identity
    /// row, so a transparent PNG keeps its cut-out.
    /// </summary>
    static SKColorFilter? Filter(ImageRecolor? recolor)
    {
        if (recolor is null or {NeedsPixels: true})
        {
            return null;
        }

        SKColorFilter? filter = null;
        foreach (var (red, green, blue) in recolor.Matrices)
        {
            var next = SKColorFilter.CreateColorMatrix([
                red.Red, red.Green, red.Blue, 0, red.Offset,
                green.Red, green.Green, green.Blue, 0, green.Offset,
                blue.Red, blue.Green, blue.Blue, 0, blue.Offset,
                0, 0, 0, 1, 0
            ]);
            if (filter == null)
            {
                filter = next;
                continue;
            }

            using var before = filter;
            using var after = next;
            filter = SKColorFilter.CreateCompose(after, before);
        }

        return filter;
    }

    /// <summary>
    /// The picture decoded and recoloured in one pass over its pixels, before anything scales it, or null
    /// when it cannot be decoded. Its colours are multiplied by their alpha, as Skia draws and scales
    /// them, unless they are asked for <paramref name="straight"/>.
    /// </summary>
    public static SKBitmap? Recolored(byte[] data, ImageRecolor recolor, bool straight = false)
    {
        using var source = SKData.CreateCopy(data);
        using var codec = SKCodec.Create(source);
        if (codec == null)
        {
            return null;
        }

        var bitmap = new SKBitmap(codec.Info.Width, codec.Info.Height, SKColorType.Rgba8888, straight ? SKAlphaType.Unpremul : SKAlphaType.Premul);
        var result = codec.GetPixels(bitmap.Info.WithAlphaType(SKAlphaType.Unpremul), bitmap.GetPixels());
        if (result is not (SKCodecResult.Success or SKCodecResult.IncompleteInput))
        {
            bitmap.Dispose();
            return null;
        }

        var pixels = bitmap.GetPixelSpan();
        recolor.Apply(pixels);
        if (!straight)
        {
            PixelAlpha.Multiply(pixels);
        }

        bitmap.NotifyPixelsChanged();
        return bitmap;
    }

    /// <inheritdoc/>
    public byte[]? Bake(byte[] data, ImageRecolor? recolor, double opacity)
    {
        if (recolor is {NeedsPixels: true})
        {
            // Written as it is, its colours not multiplied by their alpha, so a colour made clear is
            // still under it: a viewer that scales the colours apart from the alpha would otherwise
            // bring black into the edge of what is left.
            using var recolored = Recolored(data, recolor, true);
            if (recolored == null)
            {
                return null;
            }

            PixelAlpha.Fade(recolored.GetPixelSpan(), opacity);
            using var png = recolored.Encode(SKEncodedImageFormat.Png, 100);
            return png?.ToArray();
        }

        using var source = SkiaRenderContext.Decode(data);
        if (source is null)
        {
            return null;
        }

        using var target = new SKBitmap(source.Width, source.Height, SKColorType.Rgba8888, SKAlphaType.Premul);
        using (var canvas = new SKCanvas(target))
        using (var paint = Paint(recolor, opacity))
        {
            canvas.Clear(SKColors.Transparent);
            canvas.DrawBitmap(source, 0, 0, paint);
        }

        // PNG regardless of what came in: the effects can introduce colours a palette or a
        // greyscale source has no room for, and an alpha channel the source may not have had.
        using var encoded = target.Encode(SKEncodedImageFormat.Png, 100);
        return encoded?.ToArray();
    }

    /// <inheritdoc/>
    public byte[]? Draw(IReadOnlyList<PlacedItem> items, int width, int height, int dpi, RenderFonts fonts)
    {
        using var context = new SkiaRenderContext(new(), dpi, fontWidthScale: fonts.WidthScale, fontFallback: fonts.Fallback, fontDirectory: fonts.Directory, deterministicRendering: fonts.Deterministic);
        using var bitmap = new SKBitmap(width, height, SKColorType.Rgba8888, SKAlphaType.Premul);
        using (var canvas = new SKCanvas(bitmap))
        {
            canvas.Clear(SKColors.Transparent);
            foreach (var item in items)
            {
                SkiaPainter.PaintItem(context, canvas, item);
            }
        }

        return bitmap.GetPixelSpan().ToArray();
    }

    // a:alphaModFix is a multiplier and may legally exceed 100%, which on an opaque source means
    // no change; clamping here keeps the byte conversion in range.
    static byte Alpha(double opacity) =>
        (byte) Math.Round(Math.Clamp(opacity, 0, 1) * 255);
}
