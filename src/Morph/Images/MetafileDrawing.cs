/// <summary>
/// What a Windows metafile (EMF or WMF) draws, read into shapes and text in the unit square of the
/// picture's frame: x from its left edge to its right, y from its top to its bottom. A text's size and a
/// line's width are fractions of the frame's height, so the drawing scales with whatever box it is put in.
///
/// It is what <see cref="MetafileReader"/> makes of a picture, or of the preview of a legacy OLE object —
/// PowerPoint keeps an MS Graph chart only as such a picture — and is drawn by turning each item into an
/// ordinary shape or text box (<see cref="MetafileComposer"/>, <c>SlideShapeParser.ParseOle</c>), so no
/// painter needs to know about metafiles.
/// </summary>
sealed record MetafileDrawing(IReadOnlyList<MetafileItem> Items)
{
    // One reading per picture part, as an SVG's is (SvgDrawing.For).
    static readonly ConditionalWeakTable<byte[], MetafileDrawing?> readings = [];

    /// <summary>
    /// The width of the frame over its height, by which the letters are stretched that a box of another shape
    /// holds; 0 when it is not known.
    /// </summary>
    public double Aspect { get; init; }

    public static bool IsMetafile(string? contentType) =>
        contentType is "image/x-emf" or "image/emf" or "image/x-wmf" or "image/wmf";

    /// <summary>
    /// The drawing of a picture's bytes, or null when they are no metafile's or draw nothing that
    /// <see cref="MetafileReader"/> plays.
    /// </summary>
    public static MetafileDrawing? For(byte[]? data, string? contentType) =>
        data is {Length: > 0} &&
        IsMetafile(contentType)
            ? readings.GetValue(data, MetafileReader.Read)
            : null;

    /// <summary>
    /// The drawing with a blip's recolour applied to every colour in it, which is what recolouring its pixels
    /// would give. Null when that makes one of them clear: what lies under it in the drawing does not show
    /// through then (Word 16, 2026-12-25), so it is the pixels of the whole that have to be recoloured.
    /// </summary>
    public MetafileDrawing? Recolored(ImageRecolor recolor)
    {
        var clear = false;
        var known = new Dictionary<string, string>();
        var items = Items
            .Select(MetafileItem (item) => item switch
            {
                MetafilePath path => path with
                {
                    FillHex = Map(path.FillHex),
                    LineHex = Map(path.LineHex)
                },
                MetafileText text => text with
                {
                    ColorHex = Map(text.ColorHex)!
                },
                _ => item
            })
            .ToList();
        return clear
            ? null
            : this with
            {
                Items = items
            };

        string? Map(string? hex)
        {
            if (hex == null ||
                !hex.TryParse(out var red, out var green, out var blue))
            {
                return hex;
            }

            if (!known.TryGetValue(hex, out var mapped))
            {
                Span<byte> pixel = [red, green, blue, 255];
                recolor.Apply(pixel);
                clear |= pixel[3] < 255;
                known[hex] = mapped = $"{pixel[0]:X2}{pixel[1]:X2}{pixel[2]:X2}";
            }

            return mapped;
        }
    }

    /// <summary>
    /// The drawing in stretches of items cut to the same clip, or to none, in the order they are drawn: a
    /// clip is set once for all that follows it.
    /// </summary>
    public IEnumerable<(MetafileClip? Clip, MetafileDrawing Part)> Parts()
    {
        var start = 0;
        for (var index = 1; index <= Items.Count; index++)
        {
            if (index < Items.Count &&
                ReferenceEquals(Items[index].Clip, Items[start].Clip))
            {
                continue;
            }

            yield return (
                Items[start].Clip,
                this with
                {
                    Items = [.. Items.Skip(start).Take(index - start)]
                });
            start = index;
        }
    }
}

/// <summary>
/// What an item is cut to, in the unit square of the frame: a box, and the figures inside it where it is not
/// the whole box, none of which lies over another. The items a clip was in force for share the one object.
/// </summary>
sealed record MetafileClip(double Left, double Top, double Right, double Bottom, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Figures = null);

abstract record MetafileItem
{
    /// <summary>The clip it is drawn under, null when it is drawn whole.</summary>
    public MetafileClip? Clip { get; init; }
}

/// <summary>
/// One or more figures drawn together (a polygon, a polyline, a rectangle, a polypolygon's parts): each
/// figure a list of points, filled when <see cref="FillHex"/> is set (figures closed) and stroked when
/// <see cref="LineHex"/> is. <see cref="EvenOdd"/> fills by the even-odd rule, which leaves the hole of a
/// ring open whichever way its two outlines run, and not by the nonzero one.
/// </summary>
sealed record MetafilePath(IReadOnlyList<IReadOnlyList<(double X, double Y)>> Figures, bool Closed, string? FillHex, string? LineHex, double LineWidth, bool EvenOdd = false) : MetafileItem;

/// <summary>
/// A run of text drawn at a reference point, aligned to it as <c>SetTextAlign</c> said: horizontally
/// left, centre or right, vertically top, baseline or bottom. <see cref="Degrees"/> turns it
/// anticlockwise about the point (the font's escapement).
/// </summary>
sealed record MetafileText(
    string Text,
    double X,
    double Y,
    string FontFamily,
    double Size,
    bool Bold,
    bool Italic,
    bool Underline,
    string ColorHex,
    MetafileTextAlign Horizontal,
    MetafileTextBaseline Vertical,
    double Degrees) : MetafileItem
{
    /// <summary>
    /// The text in a frame drawn at a width and a height of another shape than its own, which stretches the
    /// letters with all else (Word 16 and its PDF, 2026-12-25): their size, how much wider they are than that
    /// size makes them, and the angle they run at. An upright text keeps its height and grows wide, one that
    /// runs up the page grows tall, and one between the two is taken along its line and across it, without the
    /// slant it has.
    /// </summary>
    public (double Size, double Widened, double Degrees) In(double width, double height, double aspect)
    {
        var size = Size * height;
        var stretch = aspect > 0 && height > 0 ? Math.Clamp(width / height / aspect, 0.01, 100) : 1;

        // A frame is a whole number of hundredths of a millimetre, and its box one of EMU
        if (Math.Abs(stretch - 1) < 0.01)
        {
            return (size, 1, Degrees);
        }

        var (sine, cosine) = Math.SinCos(Degrees * Math.PI / 180);
        var along = Math.Sqrt(stretch * cosine * stretch * cosine + sine * sine);
        return (size * stretch / along, along * along / stretch, Math.Atan2(sine, stretch * cosine) * 180 / Math.PI);
    }
}

enum MetafileTextAlign
{
    Left,
    Centre,
    Right
}

enum MetafileTextBaseline
{
    Top,
    Baseline,
    Bottom
}
