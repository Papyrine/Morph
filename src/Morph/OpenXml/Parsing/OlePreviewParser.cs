using A = OfficeOpenXml.Drawing;
using OoxmlEmbeddedObject = OfficeOpenXml.Wordprocessing.EmbeddedObject;
using OoxmlRun = OfficeOpenXml.Wordprocessing.Run;

/// <summary>
/// The preview picture an embedded OLE object stores, which is how Word draws one: the server that
/// made it — LibreOffice's or MS Graph's chart, an embedded workbook — is not here to draw it again.
/// The object is a <c>w:object</c> (or a <c>w:pict</c> holding an <c>o:OLEObject</c>) whose VML
/// <c>v:shape</c> carries the picture as <c>v:imagedata</c>; the shape's CSS style says how big it is
/// and, under <c>position:absolute</c>, where it floats. A metafile preview (EMF, WMF) is played into
/// a <see cref="MetafileDrawing"/>, which layout composes into its box; any other picture is placed as
/// one. An object with no preview, or one that cannot be read, is not drawn. What it reads of a shape is
/// VML's own, so the pictures and text boxes of a <c>w:pict</c> are read with it too
/// (<c>DocumentParser.VmlPictures.cs</c>, <c>DocumentParser.VmlTextBoxes.cs</c>).
/// </summary>
static class OlePreviewParser
{
    const string vml = "urn:schemas-microsoft-com:vml";
    const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>
    /// The OLE objects in a child of a run, in document order. Inside an <c>mc:AlternateContent</c> only the
    /// branch the parser draws counts: the first that holds a drawing or an object, and an object
    /// only when that branch holds no <c>w:drawing</c>, which the drawing path draws instead.
    /// </summary>
    public static IEnumerable<OpenXmlElement> Objects(OpenXmlElement child) =>
        child.Descendants()
            .Prepend(child)
            .Where(IsObject)
            .Where(Chosen);

    static bool IsObject(OpenXmlElement element) =>
        element is OoxmlEmbeddedObject ||
        (element is Picture && element.Descendants().Any(_ => _.LocalName == "OLEObject"));

    static bool Chosen(OpenXmlElement element)
    {
        foreach (var branch in element.Ancestors().TakeWhile(_ => _ is not OoxmlRun))
        {
            if (branch.LocalName is not ("Choice" or "Fallback") ||
                branch.Parent is not {LocalName: "AlternateContent"} alternate)
            {
                continue;
            }

            var drawn = alternate.ChildElements.FirstOrDefault(_ => _.Descendants().Any(descendant => descendant is Drawing || IsObject(descendant)));
            if (!ReferenceEquals(drawn, branch) ||
                branch.Descendants<Drawing>().Any())
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// The object's preview, sized and placed: by the VML shape's style <c>width</c> and
    /// <c>height</c>, else by the object's <c>w:dxaOrig</c> and <c>w:dyaOrig</c>. Null when the object
    /// has no picture that can be drawn, or no size.
    /// </summary>
    public static VmlPicture? Read(OpenXmlElement container, OpenXmlPart hostPart, Func<OpenXmlPart, byte[]> partBytes, PageSettings? page)
    {
        var shapeId = container.Descendants().FirstOrDefault(_ => _.LocalName == "OLEObject")?.AttributeValue("ShapeID");
        var shapes = container.Descendants()
            .Where(_ => _ is {LocalName: "shape", NamespaceUri: vml})
            .ToList();
        var shape = shapes.FirstOrDefault(_ => shapeId != null && _.AttributeValue("id") == shapeId && HasPicture(_)) ??
                    shapes.FirstOrDefault(HasPicture);
        if (shape == null)
        {
            return null;
        }

        var style = Style(shape.AttributeValue("style"));
        var width = Length(style, "width") ?? OoxmlUnits.TwipsToPoints(container.AttributeValue("dxaOrig"));
        var height = Length(style, "height") ?? OoxmlUnits.TwipsToPoints(container.AttributeValue("dyaOrig"));
        if (width is not > 0 ||
            height is not > 0 ||
            Picture(shape, width.Value, height.Value, hostPart, partBytes) is not { } picture)
        {
            return null;
        }

        return style.GetValueOrDefault("position") == "absolute"
            ? picture with
            {
                Float = Float(shape, style, width.Value, height.Value, page)
            }
            : picture;
    }

    /// <summary>
    /// The picture a VML shape holds (<c>v:imagedata</c>), at this size: cropped, turned, mirrored, recoloured and
    /// cut to the shape's outline as VML says. Null when it has none that can be drawn.
    /// </summary>
    public static VmlPicture? Picture(OpenXmlElement shape, double width, double height, OpenXmlPart hostPart, Func<OpenXmlPart, byte[]> partBytes)
    {
        var imageData = shape.Descendants().FirstOrDefault(_ => _ is {LocalName: "imagedata", NamespaceUri: vml});
        var id = imageData?.GetAttributes().FirstOrDefault(_ => _ is {LocalName: "id", NamespaceUri: relationships} or {LocalName: "relid"}).Value;
        if (imageData == null ||
            string.IsNullOrEmpty(id) ||
            !hostPart.TryGetPartById(id, out var part))
        {
            return null;
        }

        var data = partBytes(part);
        if (data.Length == 0)
        {
            return null;
        }

        var contentType = part.ContentType;
        var crop = Crop(imageData);
        MetafileDrawing? metafile = null;
        if (MetafileDrawing.IsMetafile(contentType))
        {
            metafile = MetafileDrawing.For(data, contentType);
            if (metafile == null)
            {
                return null;
            }

            // A metafile draws only its marks, so the shape's own fill shows through it: LibreOffice's
            // chart previews have no background, and stand on the white of the filled shape. It fills the
            // box, which is more than the metafile where the crop leaves room round that.
            if (Fill(shape) is { } fill)
            {
                var (left, top, right, bottom) = (crop?.Left ?? 0, crop?.Top ?? 0, 1 - (crop?.Right ?? 0), 1 - (crop?.Bottom ?? 0));
                metafile = metafile with
                {
                    Items = [new MetafilePath([[(left, top), (right, top), (right, bottom), (left, bottom)]], true, fill, null, 0), .. metafile.Items]
                };
            }
        }

        string? description = null;
        if (imageData.AttributeValue("title").TryTrim(out var title))
        {
            description = title;
        }
        else if (shape.AttributeValue("alt").TryTrim(out var alt))
        {
            description = alt;
        }

        var (degrees, flipHorizontal, flipVertical) = Turn(Style(shape.AttributeValue("style")));
        return new(data, contentType, metafile, width, height, description)
        {
            Crop = crop,
            Recolor = Recolor(imageData, metafile != null),
            RotationDegrees = degrees,
            FlipHorizontal = flipHorizontal,
            FlipVertical = flipVertical,
            Outline = Stroke(shape) is ({ } color, > 0, _) stroke
                ? new(stroke.Weight, color, 1, IsPictureFrame(shape) ? ImageOutlinePlacement.Outside : ImageOutlinePlacement.Centred, stroke.Join)
                : null,
            ClipToEllipse = shape.LocalName == "oval",
            ClipSubpaths = shape.LocalName == "roundrect" ? Rounded(shape, width, height) : null
        };
    }

    // What a v:imagedata cuts off its picture, by the share of each side; less than nothing leaves room there.
    static ImageCrop? Crop(OpenXmlElement imageData)
    {
        var crop = new ImageCrop
        {
            Left = Side("cropleft"),
            Top = Side("croptop"),
            Right = Side("cropright"),
            Bottom = Side("cropbottom")
        };
        return crop.IsCropped && crop.Left + crop.Right < 1 && crop.Top + crop.Bottom < 1 ? crop : null;

        // Within what BlipReader.ReadCrop takes of a DrawingML one
        double Side(string name) =>
            Math.Clamp(Fraction(imageData.AttributeValue(name), 0), -10, 1);
    }

    // What a v:imagedata does to its picture's colours, as what DrawingML has for the same buttons of Word's:
    // the washout is gain="19661f" blacklevel="22938f" here and a:lum bright="70000" contrast="-70000" there, and
    // is drawn alike. The transparent colour (chromakey) of a metafile Word draws all the same.
    static ImageRecolor? Recolor(OpenXmlElement imageData, bool isMetafile)
    {
        var steps = new List<ImageRecolorStep>();
        if (!isMetafile &&
            imageData.AttributeValue("chromakey") is { } key &&
            Color(key) is {Length: 6} cleared)
        {
            steps.Add(new ImageColorChange(cleared, $"00{cleared}"));
        }

        if (IsTrue(imageData.AttributeValue("bilevel")))
        {
            steps.Add(new ImageBlackAndWhite(0.5));
        }

        if (IsTrue(imageData.AttributeValue("grayscale")))
        {
            steps.Add(ImageColorMatrix.Grayscale);
        }

        var gain = Math.Max(Fraction(imageData.AttributeValue("gain"), 1), 0);
        if (ImageColorMatrix.Brightness(2 * Fraction(imageData.AttributeValue("blacklevel"), 0), gain > 1 ? 1 - 1 / gain : gain - 1) is { } levels)
        {
            steps.Add(levels);
        }

        return ImageRecolor.For(steps);
    }

    static bool IsTrue(string? value) =>
        value is "t" or "true" or "1";

    // A number of VML's that is a share of something: in 65536ths where it ends in an f, as Word writes it.
    static double Fraction(string? value, double absent)
    {
        var number = (value ?? "").AsSpan().Trim();
        var fixedPoint = number.EndsWith("f", StringComparison.OrdinalIgnoreCase);
        if (!double.TryParse(fixedPoint ? number[..^1] : number, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed) ||
            !double.IsFinite(parsed))
        {
            return absent;
        }

        return fixedPoint ? parsed / 65536 : parsed;
    }

    /// <summary>
    /// How a VML shape is turned and mirrored, as DrawingML has it: mirrored, then turned clockwise. VML turns it
    /// first, so one mirrored one way turns the other way round: with <c>rotation:30;flip:x</c> Word draws what a
    /// <c>flipH="1"</c> turned by -30 degrees is (Word 16's PDF, 2026-12-25).
    /// </summary>
    internal static (double Degrees, bool FlipHorizontal, bool FlipVertical) Turn(Dictionary<string, string> style)
    {
        var flip = style.GetValueOrDefault("flip") ?? "";
        var horizontal = flip.Contains('x', StringComparison.OrdinalIgnoreCase);
        var vertical = flip.Contains('y', StringComparison.OrdinalIgnoreCase);
        var number = (style.GetValueOrDefault("rotation") ?? "").AsSpan();

        // Word writes one that is no whole number of degrees in 65536ths of one.
        var fixedPoint = number.EndsWith("fd", StringComparison.OrdinalIgnoreCase);
        if (!double.TryParse(fixedPoint ? number[..^2] : number, NumberStyles.Float, CultureInfo.InvariantCulture, out var degrees) ||
            !double.IsFinite(degrees))
        {
            degrees = 0;
        }

        degrees = (fixedPoint ? degrees / 65536 : degrees) % 360;
        return (horizontal == vertical ? degrees : -degrees, horizontal, vertical);
    }

    // The frame Word gives a picture (_x0000_t75), whose line stands round it where another shape's is centred on
    // its edge.
    static bool IsPictureFrame(OpenXmlElement shape) =>
        ShapeType(shape)?.GetAttributes().Any(_ => _ is {LocalName: "spt", Value: "75"}) == true;

    // A v:roundrect's outline, whose corners take arcsize of its shorter side: a fifth where it does not say, 20pt
    // of a 200 by 100pt one (Word 16's PDF, 2026-12-25).
    static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Rounded(OpenXmlElement shape, double width, double height)
    {
        var share = Math.Clamp(Fraction(shape.AttributeValue("arcsize"), 0.2), 0, 0.5);
        var geometry = new A.PresetGeometry(
            new A.AdjustValueList(
                new A.ShapeGuide
                {
                    Name = "adj",
                    Formula = string.Create(CultureInfo.InvariantCulture, $"val {Math.Round(share * 100000)}")
                }))
        {
            Preset = A.ShapeTypeValues.RoundRectangle
        };
        return PresetShapeGeometry.TryBuild(geometry, width, height);
    }

    /// <summary>
    /// The line a VML shape is stroked with, or null for one that is not: its <c>v:stroke</c>'s, else its own
    /// attributes', else its <c>v:shapetype</c>'s, else VML's defaults of a black line 0.75pt wide, as
    /// <see cref="Fill"/> resolves the fill.
    /// </summary>
    internal static (string? Color, double Weight, StrokeJoin Join)? Stroke(OpenXmlElement shape)
    {
        var shapeType = ShapeType(shape);
        var stroke = shape.Elements().FirstOrDefault(_ => _ is {LocalName: "stroke", NamespaceUri: vml});
        if ((shape.AttributeValue("stroked") ?? shapeType?.AttributeValue("stroked")) is "f" or "false" ||
            stroke?.AttributeValue("on") is "f" or "false")
        {
            return null;
        }

        var color = stroke?.AttributeValue("color") ?? shape.AttributeValue("strokecolor") ?? shapeType?.AttributeValue("strokecolor");
        var weight = stroke?.AttributeValue("weight") ?? shape.AttributeValue("strokeweight") ?? shapeType?.AttributeValue("strokeweight") ?? "0.75pt";
        return (Color(color ?? "black"), Length(new(StringComparer.Ordinal) {["w"] = weight}, "w") ?? 0.75, StrokeJoinReader.Vml(stroke, isText: false));
    }

    // A colour may carry the palette index Office wrote it from ("#ffc000 [3207]").
    static string? Color(string value) =>
        HtmlParser.NormalizeColor(value.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "");

    static bool HasPicture(OpenXmlElement shape) =>
        shape.Descendants().Any(_ => _ is {LocalName: "imagedata", NamespaceUri: vml});

    // The colour a VML shape is filled with, or null when it is not filled: its own filled and
    // fillcolor, else its v:shapetype's (the picture frame Word writes for an object, _x0000_t75, says
    // filled="f"), else VML's defaults of filled and white. A v:fill with on="f" turns it off; a
    // gradient or picture fill is taken as its colour.
    internal static string? Fill(OpenXmlElement shape)
    {
        var shapeType = ShapeType(shape);
        var filled = shape.AttributeValue("filled") ?? shapeType?.AttributeValue("filled");
        if (filled is "f" or "false" ||
            shape.Elements().FirstOrDefault(_ => _ is {LocalName: "fill", NamespaceUri: vml})?.AttributeValue("on") is "f" or "false")
        {
            return null;
        }

        return Color(shape.AttributeValue("fillcolor") ?? shapeType?.AttributeValue("fillcolor") ?? "white");
    }

    // The v:shapetype a VML shape's type attribute names, from which it takes what it does not say itself.
    internal static OpenXmlElement? ShapeType(OpenXmlElement shape)
    {
        var typeId = shape.AttributeValue("type")?.TrimStart('#');
        if (typeId == null)
        {
            return null;
        }

        return shape.Ancestors().Last().Descendants().FirstOrDefault(_ => _ is {LocalName: "shapetype", NamespaceUri: vml} && _.AttributeValue("id") == typeId);
    }

    // Where a shape with position:absolute floats: its left and top (with their margins) from what
    // mso-position-horizontal-relative and -vertical-relative name, the column and the paragraph when
    // they name nothing, as Word reads them; an mso-position-horizontal or -vertical alignment folded
    // into the offset against the page or its margins, as a DrawingML wp:align is.
    internal static VmlFloat Float(OpenXmlElement shape, Dictionary<string, string> style, double width, double height, PageSettings? page)
    {
        var horizontalRelative = style.GetValueOrDefault("mso-position-horizontal-relative");
        var verticalRelative = style.GetValueOrDefault("mso-position-vertical-relative");
        var horizontalAnchor = horizontalRelative switch
        {
            "page" => HorizontalAnchor.Page,
            "margin" => HorizontalAnchor.Margin,
            "char" => HorizontalAnchor.Character,
            _ => HorizontalAnchor.Column
        };
        var verticalAnchor = verticalRelative switch
        {
            "page" => VerticalAnchor.Page,
            "margin" => VerticalAnchor.Margin,
            "line" => VerticalAnchor.Line,
            _ => VerticalAnchor.Paragraph
        };

        var x = (Length(style, "left") ?? 0) + (Length(style, "margin-left") ?? 0);
        var y = (Length(style, "top") ?? 0) + (Length(style, "margin-top") ?? 0);
        double? alignedAcross = null;
        double? alignedDown = null;
        if (page != null &&
            style.GetValueOrDefault("mso-position-horizontal") is { } alignH and not "absolute")
        {
            double? referenceWidth = horizontalAnchor switch
            {
                HorizontalAnchor.Page => page.WidthPoints,
                HorizontalAnchor.Margin => page.WidthPoints - page.MarginLeft - page.MarginRight,
                // Placed from the left of its anchor's column (Fragmenter.FloatX), so aligned within one.
                HorizontalAnchor.Column => page.ColumnWidth,
                _ => null
            };
            if (referenceWidth is { } reference)
            {
                alignedAcross = alignH switch
                {
                    "center" => 0.5,
                    "right" or "outside" => 1,
                    _ => 0
                };
                x = (reference - width) * alignedAcross.Value;
            }
        }

        if (page != null &&
            style.GetValueOrDefault("mso-position-vertical") is { } alignV and not "absolute")
        {
            double? referenceHeight = verticalAnchor switch
            {
                VerticalAnchor.Page => page.HeightPoints,
                VerticalAnchor.Margin => page.HeightPoints - page.MarginTop - page.MarginBottom,
                _ => null
            };
            if (referenceHeight is { } reference)
            {
                alignedDown = alignV switch
                {
                    "center" => 0.5,
                    "bottom" or "outside" => 1,
                    _ => 0
                };
                y = (reference - height) * alignedDown.Value;
            }
        }

        // A negative z-index puts the shape behind the text (Word writes behind-text shapes from
        // -251658240 up); its size orders floats as wp:anchor's relativeHeight does.
        long.TryParse(style.GetValueOrDefault("z-index"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var zIndex);

        // No w10:wrap is text that does not wrap: the shape is in front of the text or behind it.
        var wrap = shape.Elements().FirstOrDefault(_ => _.LocalName == "wrap");
        var wrapType = wrap?.AttributeValue("type") switch
        {
            "square" => WrapType.Square,
            "tight" => WrapType.Tight,
            "through" => WrapType.Through,
            "topAndBottom" => WrapType.TopAndBottom,
            _ => WrapType.None
        };
        var wrapSide = wrap?.AttributeValue("side") switch
        {
            "left" => WrapTextSide.Left,
            "right" => WrapTextSide.Right,
            "largest" => WrapTextSide.Largest,
            _ => WrapTextSide.BothSides
        };

        return new(
            x,
            y,
            horizontalAnchor,
            verticalAnchor,
            zIndex < 0,
            (uint) Math.Min(Math.Abs(zIndex), uint.MaxValue),
            wrapType,
            wrapSide,
            Length(style, "mso-wrap-distance-left") ?? 0,
            Length(style, "mso-wrap-distance-top") ?? 0,
            Length(style, "mso-wrap-distance-right") ?? 0,
            Length(style, "mso-wrap-distance-bottom") ?? 0,
            alignedAcross,
            alignedDown);
    }

    // A VML style attribute ("position:absolute;width:322.8pt;…") as its properties, keyed in lower case.
    internal static Dictionary<string, string> Style(string? style)
    {
        var properties = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var declaration in (style ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries))
        {
            var colon = declaration.IndexOf(':');
            if (colon > 0)
            {
                properties[declaration.AsSpan(0, colon).Trim().ToString()] = declaration.AsSpan(colon + 1).Trim().ToString();
            }
        }

        return properties;
    }

    /// <summary>
    /// The points nothing on a page is as long as, or as far away: a file can say 1e300, of which no painter makes
    /// anything.
    /// </summary>
    const double longest = 1_000_000;

    /// <summary>Whether a box stands where something can be drawn in it, whatever its shape's groups made of it.</summary>
    internal static bool IsBox(double x, double y, double width, double height) =>
        x is >= -longest and <= longest &&
        y is >= -longest and <= longest &&
        width is > 0 and <= longest &&
        height is > 0 and <= longest;

    // A CSS length in points: pt, in, cm, mm, pc or px, a bare number being pixels.
    internal static double? Length(Dictionary<string, string> style, string name)
    {
        if (!style.TryGetValue(name, out var value))
        {
            return null;
        }

        var number = value.AsSpan();
        var scale = UnitScale(number);
        if (scale != null)
        {
            number = number[..^2];
        }

        if (!double.TryParse(number.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed) ||
            !double.IsFinite(parsed))
        {
            return null;
        }

        return Math.Clamp(parsed * (scale ?? 0.75), -longest, longest);
    }

    // Points per unit of a length's two-letter unit; null when it ends in none.
    static double? UnitScale(CharSpan value)
    {
        if (value.EndsWith("pt", StringComparison.OrdinalIgnoreCase))
        {
            return 1;
        }

        if (value.EndsWith("in", StringComparison.OrdinalIgnoreCase))
        {
            return 72;
        }

        if (value.EndsWith("cm", StringComparison.OrdinalIgnoreCase))
        {
            return 72 / 2.54;
        }

        if (value.EndsWith("mm", StringComparison.OrdinalIgnoreCase))
        {
            return 72 / 25.4;
        }

        if (value.EndsWith("pc", StringComparison.OrdinalIgnoreCase))
        {
            return 12;
        }

        if (value.EndsWith("px", StringComparison.OrdinalIgnoreCase))
        {
            return 0.75;
        }

        return null;
    }
}
