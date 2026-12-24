using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;

/// <summary>
/// Legacy VML text boxes. Word 2007, and later Words saving in Word 97-2003 compatibility mode,
/// write a text box as a <c>w:pict</c> holding a <c>v:shape</c> with a <c>v:textbox</c>, without the
/// DrawingML twin a 2010+ document carries in an <c>mc:AlternateContent</c>. Morph draws no VML, so the
/// box's text was lost; here it is read as a <see cref="FloatingTextBoxElement"/>, placed as the shape's
/// CSS style says (<see cref="OlePreviewParser.Float"/>), framed and filled as VML says. Only the box and
/// its text: the shape's geometry, gradients, shadows and the like are not drawn.
/// </summary>
sealed partial class DocumentParser
{
    const string vmlNamespace = "urn:schemas-microsoft-com:vml";

    /// <summary>
    /// The VML text boxes in a run, in document order. A box inside an <c>mc:AlternateContent</c> whose
    /// other branch holds a <c>w:drawing</c> is skipped: that drawing is the box, and is drawn instead. So
    /// is a box in a text box nested in this run's, which that box's own paragraphs read.
    /// </summary>
    List<FloatingTextBoxElement> ParseVmlTextBoxes(OoxmlRun run, MainDocumentPart mainPart)
    {
        List<FloatingTextBoxElement>? result = null;
        foreach (var textBox in run.Descendants())
        {
            if (textBox is not {LocalName: "textbox", NamespaceUri: vmlNamespace} ||
                textBox.Parent is not {LocalName: "shape" or "rect" or "roundrect" or "oval", NamespaceUri: vmlNamespace} shape ||
                !ReferenceEquals(textBox.Ancestors<OoxmlRun>().FirstOrDefault(), run) ||
                textBox.Ancestors<Drawing>().Any() ||
                HasDrawingAlternative(textBox, run) ||
                IsHidden(shape))
            {
                continue;
            }

            if (ParseVmlTextBox(shape, textBox, mainPart) is { } element)
            {
                (result ??= []).Add(element);
            }
        }

        return result ?? [];
    }

    static bool HasDrawingAlternative(OpenXmlElement element, OoxmlRun run) =>
        element.Ancestors()
            .TakeWhile(_ => !ReferenceEquals(_, run))
            .Any(_ => _.LocalName == "AlternateContent" && _.Descendants<Drawing>().Any());

    FloatingTextBoxElement? ParseVmlTextBox(OpenXmlElement shape, OpenXmlElement textBox, MainDocumentPart mainPart)
    {
        var txbxContent = textBox.GetFirstChild<TextBoxContent>();
        if (txbxContent == null ||
            !txbxContent.Descendants().Any(static _ => _.LocalName == "altChunk" || (_ is Text text && !string.IsNullOrWhiteSpace(text.Text))))
        {
            return null;
        }

        var content = new List<DocumentElement>();
        foreach (var element in txbxContent.UnwrappedChildren())
        {
            AddBlock(element, mainPart, content);
        }

        if (content.Count == 0)
        {
            return null;
        }

        // The box in its outermost group's frame: a shape in a v:group is sized and placed in the group's
        // coordinate space (coordorigin, coordsize), which maps onto the group's own box.
        var shapeStyle = OlePreviewParser.Style(shape.AttributeValue("style"));
        var style = shapeStyle;
        var placed = shape;
        double x, y, width, height;

        // What Float aligns (mso-position-horizontal:center and the like): the outermost group's box when
        // the shape is in one, as the group is what is aligned, the shape's own otherwise.
        double placedWidth, placedHeight;
        if (shape.Parent is {LocalName: "group", NamespaceUri: vmlNamespace})
        {
            (placedWidth, placedHeight) = (0, 0);
            (x, y, width, height) = (Number(style, "left"), Number(style, "top"), Number(style, "width"), Number(style, "height"));
            for (var group = shape.Parent; group is {LocalName: "group", NamespaceUri: vmlNamespace}; group = group.Parent)
            {
                var groupStyle = OlePreviewParser.Style(group.AttributeValue("style"));
                var (originX, originY) = Pair(group.AttributeValue("coordorigin"), 0);
                var (sizeX, sizeY) = Pair(group.AttributeValue("coordsize"), 1000);
                var outer = group.Parent is {LocalName: "group", NamespaceUri: vmlNamespace};
                var groupWidth = outer ? Number(groupStyle, "width") : OlePreviewParser.Length(groupStyle, "width") ?? 0;
                var groupHeight = outer ? Number(groupStyle, "height") : OlePreviewParser.Length(groupStyle, "height") ?? 0;
                var groupLeft = outer ? Number(groupStyle, "left") : 0;
                var groupTop = outer ? Number(groupStyle, "top") : 0;
                var scaleX = sizeX == 0 ? 0 : groupWidth / sizeX;
                var scaleY = sizeY == 0 ? 0 : groupHeight / sizeY;
                (x, y, width, height) = (groupLeft + (x - originX) * scaleX, groupTop + (y - originY) * scaleY, width * scaleX, height * scaleY);
                placed = group;
                style = groupStyle;
                (placedWidth, placedHeight) = (groupWidth, groupHeight);
            }
        }
        else
        {
            (x, y) = (0, 0);
            width = OlePreviewParser.Length(style, "width") ?? 0;
            height = OlePreviewParser.Length(style, "height") ?? 0;
            (placedWidth, placedHeight) = (width, height);
        }

        if (width <= 0 ||
            height <= 0)
        {
            return null;
        }

        var textBoxStyle = OlePreviewParser.Style(textBox.AttributeValue("style"));

        // The outline: the shape's v:stroke, else its own attributes, else its v:shapetype's, else VML's
        // defaults of a black line 0.75pt wide, as Fill resolves the fill.
        var shapeType = OlePreviewParser.ShapeType(shape);
        var stroke = shape.Elements().FirstOrDefault(_ => _ is {LocalName: "stroke", NamespaceUri: vmlNamespace});
        var stroked = (shape.AttributeValue("stroked") ?? shapeType?.AttributeValue("stroked")) is not ("f" or "false") &&
                      stroke?.AttributeValue("on") is not ("f" or "false");
        var strokeColor = (stroke?.AttributeValue("color") ?? shape.AttributeValue("strokecolor") ?? shapeType?.AttributeValue("strokecolor"))?
            .Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "black";
        var strokeWeightText = stroke?.AttributeValue("weight") ?? shape.AttributeValue("strokeweight") ?? shapeType?.AttributeValue("strokeweight") ?? "0.75pt";
        var strokeWeight = OlePreviewParser.Length(new(StringComparer.Ordinal) {["w"] = strokeWeightText}, "w") ?? 0.75;

        var halfLine = stroked ? strokeWeight / 2 : 0;

        // Not absolutely positioned, the box stands in the line as an inline DrawingML box does: at its
        // paragraph, in the column, with the text after it below it.
        var floating = OlePreviewParser.Style(placed.AttributeValue("style")).GetValueOrDefault("position") == "absolute"
            ? OlePreviewParser.Float(placed, style, placedWidth, placedHeight, anchorAlignmentPage)
            : null;
        return new()
        {
            Content = content,

            // A VML box grows to its text only when its v:textbox says so; otherwise it keeps its size.
            FitsText = textBoxStyle.GetValueOrDefault("mso-fit-shape-to-text") is "t" or "true",
            InGroup = placed != shape,
            AlignedAcross = placed == shape ? floating?.AlignedAcross : null,
            AlignedDown = placed == shape ? floating?.AlignedDown : null,
            WidthPoints = width,
            HeightPoints = height,
            HorizontalPositionPoints = (floating?.HorizontalPositionPoints ?? 0) + x,
            VerticalPositionPoints = (floating?.VerticalPositionPoints ?? 0) + y,
            HorizontalAnchor = floating?.HorizontalAnchor ?? HorizontalAnchor.Column,
            VerticalAnchor = floating?.VerticalAnchor ?? VerticalAnchor.Paragraph,
            WrapType = floating?.WrapType ?? WrapType.TopAndBottom,
            WrapTextSide = floating?.WrapTextSide ?? WrapTextSide.BothSides,
            WrapDistanceLeftPoints = floating?.WrapDistanceLeftPoints ?? 0,
            WrapDistanceTopPoints = floating?.WrapDistanceTopPoints ?? 0,
            WrapDistanceRightPoints = floating?.WrapDistanceRightPoints ?? 0,
            WrapDistanceBottomPoints = floating?.WrapDistanceBottomPoints ?? 0,
            BehindText = floating?.BehindText ?? false,
            RelativeHeight = floating?.RelativeHeight ?? 0,
            BackgroundColorHex = OlePreviewParser.Fill(shape),
            LineColorHex = stroked ? HtmlParser.NormalizeColor(strokeColor) : null,
            LineWidthPoints = stroked ? strokeWeight : 0,
            // The half of the line inside the box counts, as for a DrawingML one: a 12pt line moved the text
            // 6pt, and one that is not stroked nothing (Word-probed 2026-12-24).
            Insets = VmlInsets(textBox.AttributeValue("inset")) + new WordArtInsets(halfLine, halfLine, halfLine, halfLine),
            // v-text-anchor is the shape's, in its style attribute, not the v:textbox's.
            VerticalAlignment = shapeStyle.GetValueOrDefault("v-text-anchor") switch
            {
                "middle" or "middle-left" or "middle-center" or "middle-right" or "middle-baseline" => CellVerticalAlignment.Center,
                "bottom" or "bottom-left" or "bottom-center" or "bottom-right" or "bottom-baseline" => CellVerticalAlignment.Bottom,
                _ => CellVerticalAlignment.Top
            }
        };

        // A length in a group's coordinate space: a bare number.
        static double Number(Dictionary<string, string> style, string name)
        {
            if (style.TryGetValue(name, out var value) &&
                double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            {
                return number;
            }

            return 0;
        }

        static (double, double) Pair(string? value, double fallback)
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

    // Whether a VML shape is hidden (visibility:hidden), itself or in a group that is: Word draws neither
    // the shape nor its text.
    static bool IsHidden(OpenXmlElement shape)
    {
        for (var element = shape; element is {NamespaceUri: vmlNamespace}; element = element.Parent)
        {
            if (OlePreviewParser.Style(element.AttributeValue("style")).GetValueOrDefault("visibility") == "hidden")
            {
                return true;
            }
        }

        return false;
    }

    // v:textbox's inset: left, top, right, bottom as CSS lengths, an empty or missing one taking VML's
    // default (0.1in at the sides, 0.05in top and bottom, as DrawingML's).
    static WordArtInsets VmlInsets(string? inset)
    {
        var defaults = WordArtInsets.Default;
        var parts = (inset ?? "").Split(',');
        return new(Part(0, defaults.Left), Part(1, defaults.Top), Part(2, defaults.Right), Part(3, defaults.Bottom));

        double Part(int index, double fallback)
        {
            if (parts.ElementAtOrDefault(index) is {Length: > 0} part)
            {
                return OlePreviewParser.Length(new(StringComparer.Ordinal) {["v"] = part.Trim()}, "v") ?? fallback;
            }

            return fallback;
        }
    }
}
