/// <summary>
/// The pictures and shapes with soft edges or a blur (<see cref="ImageSoftening"/>) of one conversion, each
/// drawn once into pixels of its own and handed back as a plain picture: a soft edge depends on the outline
/// of what is drawn, on its line and on the holes in it, which no painter's filter knows of. So every output
/// draws the same pixels, as Word does, which prints such a picture or shape as a 120-dpi bitmap to its XPS
/// and its PDF.
///
/// So is the shadow of a drawing (<see cref="ImageSoftening.Shadow"/>), which is as clear as the drawing is.
///
/// So is a metafile's picture whose blip is half clear or loses a colour (<see cref="PlacedImage.Metafile"/>):
/// what lies over another thing in it hides that all the same, which it would not drawn one by one.
/// </summary>
/// <param name="effects">The raster backend that draws them; with none, a picture stays as sharp as it is and has no shadow.</param>
/// <param name="dpi">The resolution they are drawn at, unless that would make one too large.</param>
/// <param name="fonts">The fonts of the conversion, for the text of a metafile.</param>
sealed class SoftPictures(IImageEffects? effects, int dpi, RenderFonts? fonts = null)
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
    /// <see cref="Soften"/> makes, or the picture or shape without them where it makes none. For a metafile that
    /// has to be pixels, it is a picture of those, with all else the picture says. Null for any other picture.
    /// </summary>
    public IReadOnlyList<PlacedItem>? Drawn(PlacedImage image)
    {
        if (image.Softening == null)
        {
            return image.Metafile == null
                ? null
                : Flat(image) is { } flat
                    ? [flat]
                    : Fragmenter.Played(image);
        }

        var soft = Soften(image);
        if (!ReferenceEquals(soft, image))
        {
            return [soft];
        }

        return image.Softening.Shadow == null ? Fragmenter.Sharp(image) : [];
    }

    // A metafile's picture as one of pixels: what the crop leaves of it, sharp and in its own colours.
    PlacedImage? Flat(PlacedImage image)
    {
        if (effects == null ||
            image.Width <= 0 ||
            image.Height <= 0)
        {
            return null;
        }

        var key = new PlacedImage(0, 0, image.Width, image.Height, null, Metafile: image.Metafile);
        if (!drawn.TryGetValue(key, out var picture))
        {
            if (Resolution(image.Width, image.Height) is { } resolution)
            {
                var (width, height) = (Pixels(image.Width, resolution), Pixels(image.Height, resolution));
                if (Pixels(effects, Fragmenter.Played(key), width, height, resolution) is { } pixels)
                {
                    picture = Picture(pixels, width, height, 0, 0, image.Width, image.Height);
                }
            }

            drawn[key] = picture;
        }

        return picture == null
            ? null
            : image with
            {
                Data = picture.Data,
                Crop = null,
                Metafile = null
            };
    }

    // The resolution a picture is drawn at, or null for one too large to draw at all
    int? Resolution(double width, double height)
    {
        var resolution = Math.Min(dpi, (int) (72 * Math.Sqrt(mostPixels / (width * height))));
        return resolution < 1 ? null : resolution;
    }

    static int Pixels(double points, int resolution) =>
        Math.Max(1, (int) Math.Round(points * resolution / 72));

    // What the backend draws, or null where nothing comes of it: a picture it does not decode is left to whatever
    // the output makes of it.
    byte[]? Pixels(IImageEffects backend, IReadOnlyList<PlacedItem> items, int width, int height, int resolution) =>
        backend.Draw(items, width, height, resolution, fonts ?? new()) is { } pixels &&
        pixels.AsSpan().IndexOfAnyExcept((byte) 0) >= 0
            ? pixels
            : null;

    static PlacedImage Picture(byte[] pixels, int width, int height, float x, float y, float widthPoints, float heightPoints)
    {
        PixelAlpha.Divide(pixels);
        using var png = new MemoryStream();
        PngWriter.Write(png, pixels, width, height, width * 4);
        return new(x, y, widthPoints, heightPoints, png.ToArray());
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
            : Reach(image);
        if (softening.BlurSpreads)
        {
            besides += softening.BlurPoints;
            above += softening.BlurPoints;
        }

        if (Resolution(image.Width + 2 * besides, image.Height + 2 * above) is not { } resolution)
        {
            return null;
        }

        // The box is a whole number of pixels, so its own edge is sharp and the softening starts from where
        // it stands.
        var scale = resolution / 72.0;
        var across = Pixels(image.Width, resolution);
        var down = Pixels(image.Height, resolution);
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
        if (Pixels(backend, Fragmenter.Sharp(place), width, height, resolution) is not { } pixels)
        {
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

        if (softening.Shadow is { } shadow)
        {
            PixelAlpha.Paint(pixels, shadow.ColorHex, shadow.Alpha);
        }

        var pixelWidth = image.Width / across;
        var pixelHeight = image.Height / down;
        return Picture(pixels, width, height, -left * pixelWidth, -top * pixelHeight, width * pixelWidth, height * pixelHeight);
    }

    // How far a shape reaches out of its box on the further side, turned as it is and with its line, which a
    // corner takes further than the half of its width that lies outside an edge. A blur that does not spread
    // is cut at that half.
    static (double Besides, double Above) Reach(FloatingShapeElement shape, ImageSoftening softening)
    {
        var line = shape.LineColorHex == null ? 0 : shape.LineWidthPoints ?? 0;
        if (!softening.BlurSpreads)
        {
            line /= 2;
        }

        var contours = (shape.Subpaths ?? []).Concat((shape.Layers ?? []).SelectMany(_ => _.Subpaths));
        return Reach(contours, shape.WidthPoints, shape.HeightPoints, shape.RotationDegrees, line);
    }

    // How far a picture reaches out of its box, which is drawn before it is turned: with the line round it, and with
    // what of its outline is past the box
    static (double Besides, double Above) Reach(PlacedImage image)
    {
        var contours = CutPictureLine.Reach(image.Width, image.Height, image.Outline, image.ClipSubpaths, image.ClipLayers);
        var line = image is {Outline: { } outline, ClipSubpaths: null, ClipLayers: null} ? Math.Max(outline.PathOffset + outline.WidthPoints / 2, 0) : 0;
        return Reach(contours, image.Width, image.Height, 0, line);
    }

    static (double Besides, double Above) Reach(IEnumerable<IReadOnlyList<(double X, double Y)>> contours, double width, double height, double rotationDegrees, double line)
    {
        var turn = rotationDegrees * Math.PI / 180;
        var (sine, cosine) = (Math.Abs(Math.Sin(turn)), Math.Abs(Math.Cos(turn)));
        double across = 0;
        double down = 0;
        foreach (var (x, y) in contours.SelectMany(_ => _).Append((0, 0)))
        {
            // The furthest a point as far from the middle gets, whichever way round the shape is
            var fromMiddle = (X: Math.Abs(x - 0.5) * width, Y: Math.Abs(y - 0.5) * height);
            across = Math.Max(across, fromMiddle.X * cosine + fromMiddle.Y * sine);
            down = Math.Max(down, fromMiddle.X * sine + fromMiddle.Y * cosine);
        }

        return (Math.Max(0, across - width / 2 + line), Math.Max(0, down - height / 2 + line));
    }
}
