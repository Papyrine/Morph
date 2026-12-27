using OoxmlRun = OfficeOpenXml.Wordprocessing.Run;

/// <summary>
/// Legacy VML WordArt: a <c>w:pict</c> holding a <c>v:shape</c> whose <c>v:textpath</c> is on, the text set
/// along the shape's path rather than in a box. Word still writes its text watermark this way — Design ›
/// Watermark puts a 315° rotated, half transparent silver "CONCEPT" or "DRAFT" in each header, with an id of
/// <c>PowerPlusWaterMarkObject…</c> (or <c>WordTextWatermark…</c> in some templates). Morph draws no VML,
/// so the watermark was lost; here the shape is read as a <see cref="FloatingWordArtElement"/>, placed as its
/// CSS style says (<see cref="OlePreviewParser.Float"/>), turned by its <c>rotation</c> and filled as VML
/// says. With <c>fitshape</c> (every watermark) the text is stretched to fill the shape, which the
/// <see cref="WordArtTransform.Plain"/> envelope does; without it the text keeps its own size, centred in the
/// shape. Only plain text: the path of a curved Word 2003 WordArt (another <c>o:spt</c>) is not followed.
/// </summary>
sealed partial class DocumentParser
{
    /// <summary>
    /// The VML WordArt shapes in a run, in document order, skipping those
    /// <see cref="ParseVmlTextBoxes"/> skips: a shape with a <c>w:drawing</c> twin, in a nested text box, or
    /// hidden. A shape in a <c>v:group</c> is left out too: its frame is the group's.
    /// </summary>
    List<FloatingWordArtElement> ParseVmlWordArt(OoxmlRun run)
    {
        List<FloatingWordArtElement>? result = null;
        foreach (var textPath in run.Descendants())
        {
            if (textPath is not {LocalName: "textpath", NamespaceUri: vmlNamespace} ||
                textPath.Parent is not {LocalName: "shape", NamespaceUri: vmlNamespace} shape ||
                shape.Parent is {LocalName: "group", NamespaceUri: vmlNamespace} ||
                !ReferenceEquals(textPath.Ancestors<OoxmlRun>().FirstOrDefault(), run) ||
                textPath.Ancestors<Drawing>().Any() ||
                HasDrawingAlternative(textPath, run) ||
                IsHidden(shape))
            {
                continue;
            }

            if (ParseVmlWordArtShape(shape, textPath) is { } element)
            {
                (result ??= []).Add(element);
            }
        }

        return result ?? [];
    }

    FloatingWordArtElement? ParseVmlWordArtShape(OpenXmlElement shape, OpenXmlElement textPath)
    {
        // What the shape does not say itself it takes from its v:shapetype: Word's _x0000_t136 carries the
        // textpath's on="t" fitshape="t", the shape's own textpath only the string and the font.
        var typeTextPath = OlePreviewParser.ShapeType(shape)?
            .Elements()
            .FirstOrDefault(_ => _ is {LocalName: "textpath", NamespaceUri: vmlNamespace});
        if (!IsTrue(textPath.AttributeValue("on") ?? typeTextPath?.AttributeValue("on")) ||
            textPath.AttributeValue("string") is not { } text ||
            string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        var style = OlePreviewParser.Style(shape.AttributeValue("style"));

        // A VML WordArt in the line (no position:absolute) is rare enough to leave out.
        if (style.GetValueOrDefault("position") != "absolute")
        {
            return null;
        }

        var width = OlePreviewParser.Length(style, "width") ?? 0;
        var height = OlePreviewParser.Length(style, "height") ?? 0;
        if (width <= 0 ||
            height <= 0)
        {
            return null;
        }

        var floating = OlePreviewParser.Float(shape, style, width, height, anchorAlignmentPage);

        // The font, from the textpath's CSS style (font-family:"Calibri";font-size:1pt, or the font
        // shorthand "bold italic 36pt Arial"). VML's own default face is Arial.
        var fontStyle = OlePreviewParser.Style(textPath.AttributeValue("style"));
        var fontFamily = Unquote(fontStyle.GetValueOrDefault("font-family"));
        var fontSize = OlePreviewParser.Length(fontStyle, "font-size");
        var bold = fontStyle.GetValueOrDefault("font-weight") is "bold" or "bolder" or "600" or "700" or "800" or "900";
        var italic = fontStyle.GetValueOrDefault("font-style") is "italic" or "oblique";
        if (fontStyle.GetValueOrDefault("font") is { } shorthand)
        {
            // CSS's order: the style and weight, then the size (with an optional /line-height), then the
            // family, which runs to the end and may have spaces in it ("Times New Roman", quoted or not)
            // or be a list of which the first is taken.
            var tokens = shorthand.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            for (var index = 0; index < tokens.Length; index++)
            {
                var token = tokens[index];
                if (token.Equals("bold", StringComparison.OrdinalIgnoreCase))
                {
                    bold = true;
                }
                else if (token.Equals("italic", StringComparison.OrdinalIgnoreCase))
                {
                    italic = true;
                }
                else if (char.IsDigit(token[0]) ||
                         token[0] == '.')
                {
                    // The size: a number, never a word, so a family named after a weight or a style is
                    // not taken for one.
                    if (OlePreviewParser.Length(new(StringComparer.Ordinal) {["v"] = token.Split('/')[0]}, "v") is { } size)
                    {
                        fontSize = size;
                    }

                    if (index + 1 < tokens.Length)
                    {
                        fontFamily = Unquote(string.Join(' ', tokens[(index + 1)..]).Split(',')[0]);
                    }

                    break;
                }
            }
        }

        // fitshape stretches the text to the shape whatever its declared size (a watermark says 1pt): the
        // Plain envelope does that from the ink at any size, so it is set at a size the outline flattens well.
        var fitsShape = IsTrue(textPath.AttributeValue("fitshape") ?? typeTextPath?.AttributeValue("fitshape"));

        // The outline: the shape's v:stroke, else its own attributes, else its v:shapetype's, else VML's
        // defaults of a black line 0.75pt wide, as ParseVmlTextBox reads a box's.
        var shapeType = OlePreviewParser.ShapeType(shape);
        var stroke = shape.Elements().FirstOrDefault(_ => _ is {LocalName: "stroke", NamespaceUri: vmlNamespace});
        var stroked = (shape.AttributeValue("stroked") ?? shapeType?.AttributeValue("stroked")) is not ("f" or "false") &&
                      stroke?.AttributeValue("on") is not ("f" or "false");
        var strokeColor = (stroke?.AttributeValue("color") ?? shape.AttributeValue("strokecolor") ?? shapeType?.AttributeValue("strokecolor"))?
            .Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "black";
        var strokeWeightText = stroke?.AttributeValue("weight") ?? shape.AttributeValue("strokeweight") ?? shapeType?.AttributeValue("strokeweight") ?? "0.75pt";
        var strokeWeight = OlePreviewParser.Length(new(StringComparer.Ordinal) {["w"] = strokeWeightText}, "w") ?? 0.75;

        var fill = shape.Elements().FirstOrDefault(_ => _ is {LocalName: "fill", NamespaceUri: vmlNamespace});

        return new()
        {
            Text = text,
            WidthPoints = width,
            HeightPoints = height,
            HorizontalPositionPoints = floating.HorizontalPositionPoints,
            VerticalPositionPoints = floating.VerticalPositionPoints,
            HorizontalAnchor = floating.HorizontalAnchor,
            VerticalAnchor = floating.VerticalAnchor,
            BehindText = floating.BehindText,
            RelativeHeight = floating.RelativeHeight,
            FontFamily = fontFamily ?? "Arial",
            FontSizePoints = fitsShape || fontSize is not > 0 ? 36 : fontSize.Value,
            Bold = bold,
            Italic = italic,
            FillColorHex = FillColor(OlePreviewParser.Fill(shape), Opacity(fill?.AttributeValue("opacity"))),
            OutlineColorHex = stroked ? HtmlParser.NormalizeColor(strokeColor) : null,
            OutlineWidthPoints = stroked ? strokeWeight : 0,
            OutlineJoin = StrokeJoinReader.Vml(stroke, isText: true),
            Transform = fitsShape ? WordArtTransform.Plain : WordArtTransform.None,
            Insets = new(0, 0, 0, 0),
            TextAlignment = TextAlignment.Center,
            RotationDegrees = Rotation(style.GetValueOrDefault("rotation")),
            IsWatermark = IsWatermarkShape(shape)
        };

        static bool IsTrue(string? value) =>
            value is "t" or "true" or "1";

        // The fill as the drawers read a WordArt's: RRGGBB when opaque, AARRGGBB with v:fill's opacity, so
        // the opacity fades the fill alone and never the outline (VML's v:stroke has an opacity of its own).
        // An unfilled shape (filled="f") is a transparent fill rather than null, which every drawer reads
        // as WordArt's default black.
        static string FillColor(string? color, double opacity)
        {
            if (color is not {Length: 6})
            {
                return "00FFFFFF";
            }

            if (opacity >= 1)
            {
                return color;
            }

            return $"{(byte) Math.Round(opacity * 255):X2}{color}";
        }

        static string? Unquote(string? value)
        {
            if (value?.Trim().Trim('"', '\'').Trim() is {Length: > 0} unquoted)
            {
                return unquoted;
            }

            return null;
        }

        // A VML fraction: "0.5", ".5", "50%", or fixed point over 65536 ("32768f").
        static double Opacity(string? value)
        {
            if (value is not {Length: > 0})
            {
                return 1;
            }

            var number = value.AsSpan().Trim();
            var scale = 1.0;
            if (number.EndsWith("f"))
            {
                number = number[..^1];
                scale = 1 / 65536.0;
            }
            else if (number.EndsWith("%"))
            {
                number = number[..^1];
                scale = 0.01;
            }

            if (double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed))
            {
                return Math.Clamp(parsed * scale, 0, 1);
            }

            return 1;
        }

        // The style's rotation, clockwise degrees ("315"), or fixed point over 65536 ("20643840fd").
        static double Rotation(string? value)
        {
            if (value is not {Length: > 0})
            {
                return 0;
            }

            var number = value.AsSpan().Trim();
            var scale = 1.0;
            if (number.EndsWith("fd"))
            {
                number = number[..^2];
                scale = 1 / 65536.0;
            }

            if (double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed))
            {
                return parsed * scale % 360;
            }

            return 0;
        }
    }

    /// <summary>
    /// Whether a header's VML shape is Word's watermark: Word names it <c>PowerPlusWaterMarkObject…</c>
    /// (Design › Watermark) or <c>WordPictureWatermark…</c> / <c>WordTextWatermark…</c>, in its id or, in some
    /// templates, its <c>o:cls</c> or <c>class</c>.
    /// </summary>
    static bool IsWatermarkShape(OpenXmlElement shape) =>
        shape.GetAttributes()
            .Any(_ =>
                _.Value is { } value &&
                (value.Contains("WordPictureWatermark", StringComparison.OrdinalIgnoreCase) ||
                 value.Contains("WordTextWatermark", StringComparison.OrdinalIgnoreCase) ||
                 value.Contains("PowerPlusWaterMark", StringComparison.OrdinalIgnoreCase)));
}
