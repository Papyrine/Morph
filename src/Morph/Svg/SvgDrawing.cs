/// <summary>
/// An SVG picture as a flat list of paths to fill and stroke, back to front — what
/// <see cref="SvgReader"/> makes of a document, and what a painter draws with its own vector calls
/// instead of handing the markup to an SVG library. Office stores an icon or an illustration twice,
/// as the SVG and as a PNG it rendered from it; drawing the SVG is drawing the original, sharp at
/// any size, where the PNG is a copy at one size (and, in a file another tool wrote, not always a
/// copy of the same thing).
///
/// The frame — <see cref="X"/>, <see cref="Y"/>, <see cref="Width"/>, <see cref="Height"/> — is the
/// document's <c>viewBox</c>, and every path is already in its coordinates: no transform, style or
/// reference is left to resolve. The frame is stretched over the picture's box, as the PNG would
/// be, and nothing outside it is drawn.
/// </summary>
sealed class SvgDrawing(double x, double y, double width, double height, IReadOnlyList<SvgPath> paths, double padX = 0, double padY = 0)
{
    /// <summary>The media type a picture part carries when it is one of these.</summary>
    public const string ContentType = "image/svg+xml";

    // One reading per part: a picture part's bytes are one array for the whole parse, however many
    // pictures point at it and however many pages draw them. Weakly keyed, so the reading goes
    // when the parsed document does, and a document read concurrently shares it.
    static readonly ConditionalWeakTable<byte[], SvgReadResult> readings = [];

    // The arrays read before, by length. Every parse copies a part's bytes out afresh, so after an edit
    // each picture part is a new array of the bytes read before, which would be read again: the app's
    // sample's illustration (1,330 paths, 324 KB) took about 9 ms of every edit on the AOT build (20 ms
    // the first time, when the document opens; 8 ms on the host), where comparing the bytes takes a
    // fraction of a millisecond. An array whose bytes match one still read takes that one's reading; the
    // edited document's are, while the next parse runs. The references are weak, so the list holds no
    // document's pictures alive.
    static readonly Dictionary<int, List<WeakReference<byte[]>>> earlier = [];
    static readonly System.Threading.Lock earlierLock = new();

    // The picture parts a slide drew, which PowerPoint frames without Word's half-pixel border.
    static readonly ConditionalWeakTable<byte[], object> slidePictures = [];

    public double X { get; } = x;

    public double Y { get; } = y;

    public double Width { get; } = width;

    public double Height { get; } = height;

    public IReadOnlyList<SvgPath> Paths { get; } = paths;

    /// <summary>
    /// The half image pixel Word leaves round the drawing on each side, already within the frame
    /// (<see cref="SvgReader"/>'s ReadFrame).
    /// </summary>
    public double PadX { get; } = padX;

    public double PadY { get; } = padY;

    /// <summary>Marks a picture part's bytes as a slide's, read without Word's half-pixel border.</summary>
    public static void ReadAsSlidePicture(byte[] data) => slidePictures.AddOrUpdate(data, data);

    /// <summary>
    /// The drawing for a picture's bytes, or null when they are not SVG, or are an SVG that uses
    /// something <see cref="SvgReader"/> does not draw — a caller then falls back to the picture's
    /// raster twin, exactly as it did before there was a reader.
    /// </summary>
    public static SvgDrawing? For(byte[]? data, string? contentType)
    {
        if (contentType != ContentType || data is not {Length: > 0})
        {
            return null;
        }

        var drawing = readings.GetValue(data, Read).Drawing;
        if (drawing != null && slidePictures.TryGetValue(data, out _))
        {
            return drawing.Unpadded();
        }

        return drawing;
    }

    static SvgReadResult Read(byte[] data)
    {
        lock (earlierLock)
        {
            if (!earlier.TryGetValue(data.Length, out var arrays))
            {
                arrays = [];
                earlier[data.Length] = arrays;
            }

            arrays.RemoveAll(Dead);
            SvgReadResult? known = null;
            foreach (var weak in arrays)
            {
                if (weak.TryGetTarget(out var array) &&
                    readings.TryGetValue(array, out var reading) &&
                    array.AsSpan().SequenceEqual(data))
                {
                    known = reading;
                    break;
                }
            }

            arrays.Add(new(data));
            if (known != null)
            {
                return known;
            }

            if (earlier.Count > 64)
            {
                foreach (var (length, list) in earlier.ToList())
                {
                    list.RemoveAll(Dead);
                    if (list.Count == 0)
                    {
                        earlier.Remove(length);
                    }
                }
            }
        }

        return SvgReader.Read(data);
    }

    static bool Dead(WeakReference<byte[]> weak) => !weak.TryGetTarget(out _);

    SvgDrawing? unpadded;

    /// <summary>The drawing framed by its image alone, without the half-pixel border.</summary>
    public SvgDrawing Unpadded() =>
        unpadded ??= PadX == 0 && PadY == 0 ? this : new(X + PadX, Y + PadY, Width - PadX * 2, Height - PadY * 2, Paths);

    /// <summary>
    /// Where the drawing lands in a picture's box: its frame stretched over the box, or — through an
    /// <c>a:srcRect</c> crop — over the larger rectangle that puts the cropped part on the box
    /// (<see cref="ImageCrop.Expand"/>; a negative crop gives a smaller one inside it).
    /// </summary>
    public SvgPlacement Place(double boxX, double boxY, double boxWidth, double boxHeight, ImageCrop? crop)
    {
        var (frameX, frameY, frameWidth, frameHeight) = crop?.Expand(boxX, boxY, boxWidth, boxHeight) ?? (boxX, boxY, boxWidth, boxHeight);
        var scaleX = frameWidth / Width;
        var scaleY = frameHeight / Height;
        return new(
            scaleX,
            scaleY,
            frameX - X * scaleX,
            frameY - Y * scaleY,
            Math.Max(boxX, frameX),
            Math.Max(boxY, frameY),
            Math.Min(boxX + boxWidth, frameX + frameWidth),
            Math.Min(boxY + boxHeight, frameY + frameHeight));
    }

    /// <summary>
    /// The drawing with a blip's recolour applied to every colour in it. A recolour takes each pixel by
    /// itself, and a drawing is flat colours, so mapping the colours is the same picture that recolouring
    /// its pixels would give, and it keeps the recoloured picture a vector one. Null leaves the drawing as
    /// it is.
    /// </summary>
    public SvgDrawing Recolored(ImageRecolor? recolor)
    {
        if (recolor == null)
        {
            return this;
        }

        var recolored = new SvgPath[Paths.Count];
        for (var index = 0; index < recolored.Length; index++)
        {
            var path = Paths[index];
            if (path.FillColorHex != null)
            {
                var (hex, alpha) = Map(path.FillColorHex, path.FillAlpha);
                path = path with
                {
                    FillColorHex = hex,
                    FillAlpha = alpha
                };
            }

            if (path.Stroke != null)
            {
                var (hex, alpha) = Map(path.Stroke.ColorHex, path.Stroke.Alpha);
                path = path with
                {
                    Stroke = path.Stroke with
                    {
                        ColorHex = hex,
                        Alpha = alpha
                    }
                };
            }

            recolored[index] = path;
        }

        return new(X, Y, Width, Height, recolored, PadX, PadY);

        (string Hex, double Alpha) Map(string hex, double alpha)
        {
            if (!hex.TryParse(out var red, out var green, out var blue))
            {
                return (hex, alpha);
            }

            var level = (byte) Math.Round(Math.Clamp(alpha, 0, 1) * 255);
            Span<byte> pixel = [red, green, blue, level];
            recolor.Apply(pixel);
            return (HexColor.ToHex(pixel[0], pixel[1], pixel[2]), pixel[3] == level ? alpha : pixel[3] / 255d);
        }
    }
}
