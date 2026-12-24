/// <summary>
/// The pictures and shapes with soft edges or a blur (<see cref="ImageSoftening"/>) of one conversion, each
/// drawn once into pixels of its own and handed back as a plain picture: a soft edge depends on the outline
/// of what is drawn, on its line and on the holes in it, which no painter's filter knows of. So every output
/// draws the same pixels, as Word does, which prints such a picture or shape as a 120-dpi bitmap to its XPS
/// and its PDF.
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

    /// <summary>
    /// What a painter paints for a picture or a shape with soft edges or a blur: the bitmap
    /// <see cref="Soften"/> makes, or the picture or shape without them where it makes none. Null for a
    /// picture with neither.
    /// </summary>
    public IReadOnlyList<PlacedItem>? Drawn(PlacedImage image)
    {
        if (image.Softening == null)
        {
            return null;
        }

        var soft = Soften(image);
        return ReferenceEquals(soft, image) ? Fragmenter.Sharp(image) : [soft];
    }

    PlacedImage? Draw(IImageEffects backend, PlacedImage image, ImageSoftening softening)
    {
        if (image.Width <= 0 ||
            image.Height <= 0)
        {
            return null;
        }

        var (besides, above) = image.Shape is { } shape
            ? Reach(shape, softening)
            : image.Outline is { } outline && Math.Max(outline.PathOffset + outline.WidthPoints / 2, 0) is var line
                ? (line, line)
                : (0, 0);
        if (softening.BlurSpreads)
        {
            besides += softening.BlurPoints;
            above += softening.BlurPoints;
        }

        var resolution = Math.Min(dpi, (int) (72 * Math.Sqrt(mostPixels / ((image.Width + 2 * besides) * (image.Height + 2 * above)))));
        if (resolution < 1)
        {
            return null;
        }

        // The box is a whole number of pixels, so its own edge is sharp and the softening starts from where
        // it stands.
        var scale = resolution / 72.0;
        var across = Math.Max(1, (int) Math.Round(image.Width * scale));
        var down = Math.Max(1, (int) Math.Round(image.Height * scale));
        var left = (int) Math.Ceiling(besides * scale);
        var top = (int) Math.Ceiling(above * scale);
        var width = across + 2 * left;
        var height = down + 2 * top;
        var place = image with
        {
            X = (float) (left / scale),
            Y = (float) (top / scale),
            Width = (float) (across / scale),
            Height = (float) (down / scale)
        };
        if (backend.Draw(Fragmenter.Sharp(place), width, height, resolution) is not { } pixels ||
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
        return new(-left * pixelWidth, -top * pixelHeight, width * pixelWidth, height * pixelHeight, png.ToArray());
    }

    // How far a shape reaches out of its box on the further side, turned as it is and with its line, which a
    // corner takes further than the half of its width that lies outside an edge. A blur that does not spread
    // is cut at that half.
    static (double Besides, double Above) Reach(FloatingShapeElement shape, ImageSoftening softening)
    {
        var turn = shape.RotationDegrees * Math.PI / 180;
        var (sine, cosine) = (Math.Abs(Math.Sin(turn)), Math.Abs(Math.Cos(turn)));
        double across = 0;
        double down = 0;
        var contours = (shape.Subpaths ?? []).Concat((shape.Layers ?? []).SelectMany(_ => _.Subpaths));
        foreach (var (x, y) in contours.SelectMany(_ => _).Append((0, 0)))
        {
            // The furthest a point as far from the middle gets, whichever way round the shape is
            var fromMiddle = (X: Math.Abs(x - 0.5) * shape.WidthPoints, Y: Math.Abs(y - 0.5) * shape.HeightPoints);
            across = Math.Max(across, fromMiddle.X * cosine + fromMiddle.Y * sine);
            down = Math.Max(down, fromMiddle.X * sine + fromMiddle.Y * cosine);
        }

        var line = shape.LineColorHex == null ? 0 : shape.LineWidthPoints ?? 0;
        if (!softening.BlurSpreads)
        {
            line /= 2;
        }

        return (Math.Max(0, across - shape.WidthPoints / 2 + line), Math.Max(0, down - shape.HeightPoints / 2 + line));
    }
}
