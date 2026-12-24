using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;

/// <summary>
/// The pictures VML holds: the preview an OLE object stores (<see cref="OlePreviewParser"/>), and the picture of
/// a <c>w:pict</c>'s own <c>v:shape</c>, <c>v:rect</c>, <c>v:roundrect</c> or <c>v:oval</c>, alone or in a
/// <c>v:group</c>, which is how Word wrote every picture before 2007 and still writes one it reads out of RTF or
/// HTML. Of a group only the pictures are drawn, and its text boxes (<c>DocumentParser.VmlTextBoxes.cs</c>).
/// </summary>
sealed partial class DocumentParser
{
    /// <summary>
    /// Adds the VML pictures in a child of a run: those that stand in the line to <paramref name="runs"/>, and
    /// those that float to <paramref name="floating"/>, with what the text goes round of each, or of the group it
    /// is in. One with a DrawingML twin is left to that, and a watermark in a header to
    /// <see cref="ExtractWatermarks"/>.
    /// </summary>
    void AddVmlPictures(OpenXmlElement child, OoxmlRun run, MainDocumentPart mainPart, string? paragraphStyleId, string? linkUrl, List<Run> runs, List<DocumentElement> floating, Action<WrapArea?> addWrap)
    {
        foreach (var oleObject in OlePreviewParser.Objects(child))
        {
            if (OlePreviewParser.Read(oleObject, ResolveHostPart(oleObject, mainPart), GetPartBytes, anchorAlignmentPage) is { } preview)
            {
                Add(preview);
            }
        }

        foreach (var pict in child.Descendants().Prepend(child).OfType<Picture>())
        {
            if (!ReferenceEquals(pict.Ancestors<OoxmlRun>().First(), run) ||
                pict.Descendants().Any(_ => _.LocalName == "OLEObject") ||
                pict.Ancestors<Drawing>().Any() ||
                HasDrawingAlternative(pict, run))
            {
                continue;
            }

            var hostPart = ResolveHostPart(pict, mainPart);
            foreach (var shape in pict.Elements().Where(_ => _.NamespaceUri == vmlNamespace))
            {
                if (shape.LocalName == "group")
                {
                    AddGroup(shape, pict, hostPart);
                    continue;
                }

                if (!IsPicture(shape, pict, hostPart))
                {
                    continue;
                }

                var style = OlePreviewParser.Style(shape.AttributeValue("style"));
                var width = OlePreviewParser.Length(style, "width") ?? 0;
                var height = OlePreviewParser.Length(style, "height") ?? 0;
                if (width <= 0 ||
                    height <= 0 ||
                    OlePreviewParser.Picture(shape, width, height, hostPart, GetPartBytes) is not { } picture)
                {
                    continue;
                }

                if (style.GetValueOrDefault("position") != "absolute")
                {
                    // Hidden or not: Word draws one in the line all the same (Word 16's PDF, 2026-12-25)
                    Add(picture);
                }
                else if (!IsHidden(shape))
                {
                    Add(
                        picture with
                        {
                            Float = OlePreviewParser.Float(shape, style, width, height, anchorAlignmentPage)
                        });
                }
            }
        }

        void Add(VmlPicture picture)
        {
            if (picture.Float is { } placement)
            {
                var floated = FloatingPicture(picture, placement, 0, 0);
                floating.Add(floated);
                addWrap(WrapArea.Of(floated));
                return;
            }

            AddRun(
                new()
                {
                    Text = "",
                    Properties = Properties(),
                    InlineImageData = picture.Data,
                    InlineImageContentType = picture.ContentType,
                    InlineMetafile = picture.Metafile,
                    InlineImageDescription = picture.Description,
                    InlineImageWidthPoints = picture.WidthPoints,
                    InlineImageHeightPoints = picture.HeightPoints,
                    InlineImageCrop = picture.Crop,
                    InlineImageRecolor = picture.Recolor,
                    InlineImageRotationDegrees = picture.RotationDegrees,
                    InlineImageFlipHorizontal = picture.FlipHorizontal,
                    InlineImageFlipVertical = picture.FlipVertical,
                    InlineImageClipToEllipse = picture.ClipToEllipse,
                    InlineImageClipSubpaths = picture.ClipSubpaths,
                    InlineImageEffectExtent = TurnedRoom(picture.WidthPoints, picture.HeightPoints, picture.RotationDegrees),
                    InlineImageUncut = true
                });
        }

        // The pictures of a group, each where the groups it is in put it
        void AddGroup(OpenXmlElement group, Picture pict, OpenXmlPart hostPart)
        {
            var style = OlePreviewParser.Style(group.AttributeValue("style"));
            var width = OlePreviewParser.Length(style, "width") ?? 0;
            var height = OlePreviewParser.Length(style, "height") ?? 0;
            var isFloating = style.GetValueOrDefault("position") == "absolute";
            if (width <= 0 ||
                height <= 0)
            {
                return;
            }

            // A group in the line whose text box is drawn at the paragraph (ParseVmlTextBox) has its pictures there
            var placement = isFloating || group.Descendants().Any(_ => _ is {LocalName: "textbox", NamespaceUri: vmlNamespace})
                ? OlePreviewParser.Float(group, style, width, height, anchorAlignmentPage)
                : null;
            var members = new List<InlineMember>();
            WrapArea? around = null;
            foreach (var shape in group.Descendants())
            {
                if (!IsPicture(shape, pict, hostPart) ||
                    (isFloating && IsHidden(shape)))
                {
                    continue;
                }

                var shapeStyle = OlePreviewParser.Style(shape.AttributeValue("style"));
                var (x, y, memberWidth, memberHeight, degrees, mirrored) = GroupTransform(shape, width, height)
                    .MapRectangle(GroupLength(shapeStyle, "left"), GroupLength(shapeStyle, "top"), GroupLength(shapeStyle, "width"), GroupLength(shapeStyle, "height"));
                if (!OlePreviewParser.IsBox(x, y, memberWidth, memberHeight) ||
                    OlePreviewParser.Picture(shape, memberWidth, memberHeight, hostPart, GetPartBytes) is not { } picture)
                {
                    continue;
                }

                // As ParsePicture composes a DrawingML picture's turn with its groups'
                picture = picture with
                {
                    RotationDegrees = degrees + (mirrored ? -picture.RotationDegrees : picture.RotationDegrees),
                    FlipVertical = picture.FlipVertical ^ mirrored
                };
                if (placement != null)
                {
                    floating.Add(FloatingPicture(picture, placement, x, y));

                    // The text goes round the box of the group, whatever of it is drawn
                    around ??= WrapArea.Of(
                        FloatingPicture(
                            picture with
                            {
                                WidthPoints = width,
                                HeightPoints = height,
                                RotationDegrees = 0
                            },
                            placement,
                            0,
                            0));
                    continue;
                }

                members.Add(new(0, FloatingPicture(picture, null, x, y)));
            }

            addWrap(around);
            if (members.Count == 0)
            {
                return;
            }

            AddRun(
                new()
                {
                    Text = "",
                    Properties = Properties(),
                    InlineImageWidthPoints = width,
                    InlineImageHeightPoints = height,
                    InlineImageEffectExtent = TurnedRoom(width, height, OlePreviewParser.Turn(style).Degrees),
                    InlineShapeGroup = new()
                    {
                        ChildExtentX = width,
                        ChildExtentY = height,
                        Shapes = [],
                        Members = members,
                        Box = (width, height),
                        Extent = (0, 0, width, height)
                    }
                });
        }

        void AddRun(Run inline) =>
            runs.Add(linkUrl == null ? inline : inline.WithHyperlink(linkUrl));

        RunProperties Properties() =>
            ApplyRevisionMark(ParseRunProperties(run.RunProperties, mainPart, paragraphStyleId), RevisionOf(run));
    }

    // Whether a shape of a w:pict is a picture to draw: not one of a w:pict nested in its text, not one whose
    // text is drawn over it as a box, and not a watermark, which the pages of the header's sections draw.
    static bool IsPicture(OpenXmlElement shape, Picture pict, OpenXmlPart hostPart) =>
        shape is {LocalName: "shape" or "rect" or "roundrect" or "oval", NamespaceUri: vmlNamespace} &&
        shape.Elements().Any(_ => _ is {LocalName: "imagedata", NamespaceUri: vmlNamespace}) &&
        !shape.Elements().Any(_ => _ is {LocalName: "textbox", NamespaceUri: vmlNamespace}) &&
        ReferenceEquals(shape.Ancestors<Picture>().First(), pict) &&
        !(hostPart is HeaderPart && IsWatermarkShape(shape));

    static FloatingImageElement FloatingPicture(VmlPicture picture, VmlFloat? placement, double x, double y) =>
        new()
        {
            ImageData = picture.Data,
            ContentType = picture.ContentType,
            Metafile = picture.Metafile,
            Description = picture.Description,
            WidthPoints = picture.WidthPoints,
            HeightPoints = picture.HeightPoints,
            Crop = picture.Crop,
            Recolor = picture.Recolor,
            RotationDegrees = picture.RotationDegrees,
            FlipHorizontal = picture.FlipHorizontal,
            FlipVertical = picture.FlipVertical,
            ClipToEllipse = picture.ClipToEllipse,
            ClipSubpaths = picture.ClipSubpaths,

            // Word lines a floating one, and not one in the line (its PDF, 2026-12-25)
            Outline = placement == null ? null : picture.Outline,
            HorizontalPositionPoints = (placement?.HorizontalPositionPoints ?? 0) + x,
            VerticalPositionPoints = (placement?.VerticalPositionPoints ?? 0) + y,
            HorizontalAnchor = placement?.HorizontalAnchor ?? HorizontalAnchor.Column,
            VerticalAnchor = placement?.VerticalAnchor ?? VerticalAnchor.Paragraph,
            BehindText = placement?.BehindText ?? false,
            RelativeHeight = placement?.RelativeHeight ?? 0,
            WrapType = placement?.WrapType ?? WrapType.None,
            WrapTextSide = placement?.WrapTextSide ?? WrapTextSide.BothSides,
            WrapDistanceLeftPoints = placement?.WrapDistanceLeftPoints ?? 0,
            WrapDistanceTopPoints = placement?.WrapDistanceTopPoints ?? 0,
            WrapDistanceRightPoints = placement?.WrapDistanceRightPoints ?? 0,
            WrapDistanceBottomPoints = placement?.WrapDistanceBottomPoints ?? 0
        };

    // Where the v:groups a shape is in put it, in points from the corner of the outermost, whose own place is the
    // line's or its anchor's: each puts its child space (coordorigin, coordsize) into its box, and turns and
    // mirrors that.
    static AccumulatedTransform GroupTransform(OpenXmlElement shape, double width, double height)
    {
        var transform = AccumulatedTransform.Identity;
        for (var group = shape.Parent; group is {LocalName: "group", NamespaceUri: vmlNamespace}; group = group.Parent)
        {
            var style = OlePreviewParser.Style(group.AttributeValue("style"));
            var isOutermost = group.Parent is not {LocalName: "group", NamespaceUri: vmlNamespace};
            var (groupWidth, groupHeight) = isOutermost ? (width, height) : (GroupLength(style, "width"), GroupLength(style, "height"));
            var (originX, originY) = GroupPair(group.AttributeValue("coordorigin"), 0);
            var (sizeX, sizeY) = GroupPair(group.AttributeValue("coordsize"), 1000);
            var (degrees, flipHorizontal, flipVertical) = OlePreviewParser.Turn(style);
            transform = transform.Within(
                isOutermost ? 0 : GroupLength(style, "left"),
                isOutermost ? 0 : GroupLength(style, "top"),
                groupWidth,
                groupHeight,
                originX,
                originY,
                sizeX == 0 ? 0 : groupWidth / sizeX,
                sizeY == 0 ? 0 : groupHeight / sizeY,
                degrees * Math.PI / 180,
                flipHorizontal,
                flipVertical);
        }

        return transform;
    }

    /// <summary>
    /// The room a turned VML picture takes in its line past its own box, as the effect edges a DrawingML one has:
    /// that of its turned bounds, where a DrawingML one takes its extent whatever the turn. The picture stands at
    /// the top left of it and not in its middle, by its box as it is before the turn, or, for a turn nearer a
    /// quarter, by that box on its side. Read off Word 16's PDF of a 200 by 100pt one (2026-12-25): turned 30, -30
    /// or 45 degrees it left 224, 224 and 213pt of the line to the text after it, in lines 188, 188 and 213pt high,
    /// its middle 100 and 50pt from their corner, or 50 and 100pt at 45; turned 90 it took 100 by 200pt.
    /// </summary>
    static ImageEffectExtent? TurnedRoom(double width, double height, double rotationDegrees)
    {
        var degrees = (rotationDegrees % 360 + 360) % 360;
        if (degrees % 180 == 0)
        {
            return null;
        }

        var radians = degrees * Math.PI / 180;
        var (cos, sin) = (Math.Abs(Math.Cos(radians)), Math.Abs(Math.Sin(radians)));
        var onItsSide = degrees is >= 45 and < 135 or >= 225 and < 315;
        var left = onItsSide ? (height - width) / 2 : 0;
        return new(
            left,
            -left,
            width * cos + height * sin - width - left,
            width * sin + height * cos - height + left);
    }

    // A length in a v:group's coordinate space: a bare number.
    static double GroupLength(Dictionary<string, string> style, string name)
    {
        if (style.TryGetValue(name, out var value) &&
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
        {
            return number;
        }

        return 0;
    }

    static (double X, double Y) GroupPair(string? value, double fallback)
    {
        var parts = (value ?? "").Split(',');
        return (Parse(parts.ElementAtOrDefault(0)), Parse(parts.ElementAtOrDefault(1)));

        double Parse(string? part)
        {
            if (double.TryParse(part, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            {
                return number;
            }

            return fallback;
        }
    }
}
