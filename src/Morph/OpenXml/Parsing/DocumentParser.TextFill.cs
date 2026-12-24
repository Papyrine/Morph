using W14 = DocumentFormat.OpenXml.Office2010.Word;

/// <summary>
/// Reads <c>w14:textFill</c>, the fill of a run's glyphs that Word 2010 added beside <c>w:color</c>.
/// </summary>
sealed partial class DocumentParser
{
    // More stops than any document has, and few enough that a run's gradient costs little however many runs
    // of a style there are. Word's own dialog stops at ten.
    const int maxTextFillStops = 256;

    // The fills styles declare, each read once: a style's comes as markup the SDK has not read, and every run
    // of the style asks for it
    readonly Dictionary<OpenXmlElement, (string? ColorHex, GradientFill? Gradient)?> styleTextFills = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The colour and the gradient a run is drawn in, of the nearest rung of the style ladder that declares a
    /// <c>w14:textFill</c>: that of <paramref name="rungs"/> which comes first and is not null.
    /// </summary>
    /// <remarks>
    /// The fill is a property of its own and outranks <c>w:color</c> wherever either is declared: a green
    /// run in a paragraph whose style has a gradient is drawn in the gradient (Word 16, 2026-12-24, in
    /// compatibility modes 12, 14 and 15 alike). <c>w14:noFill</c> draws neither the glyphs nor their
    /// underline and leaves their room, so it is a colour that is wholly clear.
    /// </remarks>
    (string? ColorHex, GradientFill? Gradient) Filled(string? colorHex, params ReadOnlySpan<OpenXmlElement?> rungs)
    {
        foreach (var rung in rungs)
        {
            if (rung != null)
            {
                return ReadTextFill(rung) ?? (colorHex, null);
            }
        }

        return (colorHex, null);
    }

    // Null for a fill that says nothing usable, which leaves the text its w:color.
    (string? ColorHex, GradientFill? Gradient)? ReadTextFill(OpenXmlElement element)
    {
        // Typed in a run's rPr and unknown in a style's (W14Effect)
        if (element is W14.FillTextEffect typed)
        {
            return ReadTextFill(typed);
        }

        if (!styleTextFills.TryGetValue(element, out var read))
        {
            read = ReadTextFill(new W14.FillTextEffect(element.OuterXml));
            styleTextFills[element] = read;
        }

        return read;
    }

    (string? ColorHex, GradientFill? Gradient)? ReadTextFill(W14.FillTextEffect fill)
    {
        if (fill.GetFirstChild<W14.NoFillEmpty>() != null)
        {
            return ("00000000", null);
        }

        if (fill.GetFirstChild<W14.SolidColorFillProperties>() is { } solid)
        {
            return ReadW14Fill(solid) is var (colorHex, opacity) ? (colorHex.WithOpacity(opacity), null) : null;
        }

        if (fill.GetFirstChild<W14.GradientFillProperties>() is { } properties &&
            ReadTextGradient(properties) is { } gradient)
        {
            return (GradientBlend.Average(gradient), GradientBlend.AsDrawn(gradient));
        }

        return null;
    }

    GradientFill? ReadTextGradient(W14.GradientFillProperties element)
    {
        var stops = new List<GradientStop>();
        foreach (var stop in element.GetFirstChild<W14.GradientStopList>()?.Elements<W14.GradientStop>().Take(maxTextFillStops) ?? [])
        {
            if (ReadW14Fill(stop) is var (colorHex, opacity))
            {
                stops.Add(new(Math.Clamp((stop.StopPosition?.Value ?? 0) / 100000.0, 0, 1), colorHex, opacity));
            }
        }

        // Word orders the stops itself. Text in a gradient of one stop, which the schema does not allow, it
        // does not draw at all, and here it keeps its w:color
        if (stops.Count < 2)
        {
            return null;
        }

        stops = [.. stops.OrderBy(_ => _.Position)];
        var first = stops[0];
        var last = stops[^1];
        var line = element.GetFirstChild<W14.LinearShadeProperties>();
        var path = element.GetFirstChild<W14.PathShadeProperties>();
        return new()
        {
            StartColorHex = first.ColorHex,
            StartAlpha = first.Alpha,
            EndColorHex = last.ColorHex,
            EndAlpha = last.Alpha,
            Stops = stops is [{Position: 0}, {Position: 1}] ? null : stops,
            DirectionDegrees = (line?.Angle?.Value ?? 0) / 60000.0,
            Scaled = line?.Scaled?.Value == W14.OnOffValues.True || line?.Scaled?.Value == W14.OnOffValues.One,

            // Text has no outline a gradient follows: Word draws path="shape" as it does path="rect"
            Path = path?.Path?.Value is { } kind
                ? kind == W14.PathShadeTypeValues.Circle ? GradientPath.Circle : GradientPath.Rectangle
                : null,
            Focus = path?.GetFirstChild<W14.FillToRectangle>() is { } focus
                ? new(Fraction(focus.Left), Fraction(focus.Top), Fraction(focus.Right), Fraction(focus.Bottom))
                : GradientBox.Centre
        };

        static double Fraction(Int32Value? value) =>
            (value?.Value ?? 0) / 100000.0;
    }

    // The colour an element holds, and its opacity: w14:alpha says how clear a colour is, where DrawingML's
    // a:alpha says how opaque. Word 16 draws red at w14:alpha 60000 as #66FF0000, 40% opaque (2026-12-24).
    (string ColorHex, double Opacity)? ReadW14Fill(OpenXmlElement element)
    {
        var rgb = element.GetFirstChild<W14.RgbColorModelHex>();
        var scheme = element.GetFirstChild<W14.SchemeColor>();
        if ((rgb?.Val?.Value ?? (scheme == null ? null : ResolveW14Scheme(scheme))) is not { } colorHex)
        {
            return null;
        }

        var alpha = ((OpenXmlElement?) rgb ?? scheme)?.GetFirstChild<W14.Alpha>()?.Val?.Value ?? 0;
        return (colorHex, 1 - Math.Clamp(alpha / 100000.0, 0, 1));
    }
}
