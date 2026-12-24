/// <summary>
/// The pictures with soft edges or a blur (<see cref="ImageSoftening"/>) of one conversion, each drawn once
/// into pixels of its own and handed back as a plain picture: a soft edge depends on the outline the picture
/// is cut to, on its line and on the holes in it, which no painter's filter knows of. So every output draws
/// the same pixels, as Word does, which prints such a picture as a 120-dpi bitmap to its XPS and its PDF.
/// </summary>
/// <param name="effects">The raster backend that draws them; with none, a picture stays as sharp as it is.</param>
/// <param name="dpi">The resolution they are drawn at, unless that would make one too large.</param>
sealed class SoftPictures(IImageEffects? effects, int dpi)
{
    /// <summary>The resolution one is embedded at in a PDF or an HTML file: a quarter finer than Word's 120.</summary>
    public const int EmbeddedDpi = 150;

    // The most pixels one may have, which a Letter page of 300 dpi is inside; a larger one is drawn at the
    // resolution that brings it down to this.
    const double mostPixels = 9_000_000;

    readonly Dictionary<PlacedImage, PlacedImage?> drawn = [];

    /// <summary>
    /// The picture to draw in place of <paramref name="image"/>, which is itself when it has nothing to
    /// soften: a bitmap of what it shows, grown by what its line and its blur put outside its box, turned and
    /// mirrored about the same middle.
    /// </summary>
    public PlacedImage Soften(PlacedImage image)
    {
        if (image.Softening == null ||
            effects == null)
        {
            return image;
        }

        var key = image with
        {
            X = 0,
            Y = 0,
            RotationDegrees = 0,
            FlipHorizontal = false,
            FlipVertical = false
        };
        if (!drawn.TryGetValue(key, out var picture))
        {
            picture = Draw(effects, key, image.Softening);
            drawn[key] = picture;
        }

        if (picture == null)
        {
            return image;
        }

        return picture with
        {
            X = image.X + picture.X,
            Y = image.Y + picture.Y,
            RotationDegrees = image.RotationDegrees,
            FlipHorizontal = image.FlipHorizontal,
            FlipVertical = image.FlipVertical
        };
    }

    PlacedImage? Draw(IImageEffects backend, PlacedImage image, ImageSoftening softening)
    {
        if (image.Width <= 0 ||
            image.Height <= 0)
        {
            return null;
        }

        var line = image.Outline is { } outline ? Math.Max(outline.PathOffset + outline.WidthPoints / 2, 0) : 0;
        var margin = line + (softening.BlurSpreads ? softening.BlurPoints : 0);
        var resolution = Math.Min(dpi, (int) (72 * Math.Sqrt(mostPixels / ((image.Width + 2 * margin) * (image.Height + 2 * margin)))));
        if (resolution < 1)
        {
            return null;
        }

        // The picture's box is a whole number of pixels, so its own edge is sharp and the softening starts
        // from where it stands.
        var scale = resolution / 72.0;
        var across = Math.Max(1, (int) Math.Round(image.Width * scale));
        var down = Math.Max(1, (int) Math.Round(image.Height * scale));
        var around = (int) Math.Ceiling(margin * scale);
        var width = across + 2 * around;
        var height = down + 2 * around;
        var place = image with
        {
            X = (float) (around / scale),
            Y = (float) (around / scale),
            Width = (float) (across / scale),
            Height = (float) (down / scale),
            Softening = null
        };
        if (backend.Draw(place, width, height, resolution) is not { } pixels ||
            pixels.AsSpan().IndexOfAnyExcept((byte) 0) < 0)
        {
            // Not a picture the backend decodes, so it is left to whatever the output makes of it.
            return null;
        }

        if (softening.EdgePoints > 0)
        {
            PixelSoftening.SoftenEdges(pixels, width, height, ImageSoftening.Inset(softening.EdgePoints) * scale, ImageSoftening.Deviation(softening.EdgePoints) * scale);
        }

        if (softening.BlurPoints > 0)
        {
            PixelSoftening.Blur(pixels, width, height, ImageSoftening.Deviation(softening.BlurPoints) * scale);
        }

        PixelAlpha.Divide(pixels);
        using var png = new MemoryStream();
        PngWriter.Write(png, pixels, width, height, width * 4);
        var pixelWidth = image.Width / across;
        var pixelHeight = image.Height / down;
        return new(-around * pixelWidth, -around * pixelHeight, width * pixelWidth, height * pixelHeight, png.ToArray());
    }
}
