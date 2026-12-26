using A = OfficeOpenXml.Drawing;

/// <summary>
/// An <c>a:headEnd</c> / <c>a:tailEnd</c> decoration as PowerPoint draws it, probed in PowerPoint 16
/// (2026-11-30) at every type and size: sm / med / lg are 2 / 3 / 5 line widths, a line thinner than
/// 2pt counting as 2pt. A triangle and a stealth arrow stand their tip on the line's end point, the
/// stealth's back notched 40% of its length; a diamond and an oval are centred on it; an open arrow
/// is a chevron stroked at the line's own width with round ends.
/// </summary>
sealed class SlideLineEnd
{
    const double minimumSizingWidth = 2;

    /// <summary>
    /// The outline to fill, as distances in points back along the line from its end point and across it.
    /// </summary>
    public IReadOnlyList<(double Back, double Across)> Outline { get; }

    /// <summary>
    /// How far short of its end point the line itself stops, so that its square end does not show
    /// either side of the decoration's tip.
    /// </summary>
    public double Trim { get; }

    SlideLineEnd(IReadOnlyList<(double Back, double Across)> outline, double trim)
    {
        Outline = outline;
        Trim = trim;
    }

    /// <summary>The decoration an end names; null for none, or for an end the line does not declare.</summary>
    public static SlideLineEnd? Read(A.LineEndPropertiesType? end, double lineWidth)
    {
        if (end?.Type?.Value is not { } type ||
            type == A.LineEndValues.None)
        {
            return null;
        }

        var unit = Math.Max(lineWidth, minimumSizingWidth);
        var length = Name(end.Length?.Value);
        var width = Name(end.Width?.Value);

        if (type == A.LineEndValues.Arrow)
        {
            return OpenArrow(Multiple(length, 2, 3, 4.5) * unit, Multiple(width, 2.5, 3.5, 5) * unit / 2, lineWidth / 2);
        }

        var along = Multiple(length, 2, 3, 5) * unit;
        var half = Multiple(width, 2, 3, 5) * unit / 2;

        if (type == A.LineEndValues.Triangle)
        {
            return new([(0, 0), (along, half), (along, -half)], along * 0.9);
        }

        if (type == A.LineEndValues.Stealth)
        {
            return new([(0, 0), (along, half), (along * 0.6, 0), (along, -half)], along * 0.55);
        }

        if (type == A.LineEndValues.Diamond)
        {
            return new([(-along / 2, 0), (0, half), (along / 2, 0), (0, -half)], 0);
        }

        if (type == A.LineEndValues.Oval)
        {
            return new(Arc(0, 0, along / 2, half, 0, 2 * Math.PI, 32).ToArray(), 0);
        }

        return null;
    }

    static string? Name<T>(T? value)
        where T : struct, IEnumValue =>
        value?.Value;

    static double Multiple(string? size, double small, double medium, double large) =>
        size switch
        {
            "sm" => small,
            "lg" => large,
            _ => medium
        };

    // The stroked chevron as the polygon it covers: its tip mitred onto the end point, its two ends round.
    static SlideLineEnd OpenArrow(double along, double half, double halfStroke)
    {
        var angle = Math.Atan2(half, along);
        var miter = halfStroke / Math.Sin(angle);
        var end = Arc(miter + along, half, halfStroke, halfStroke, angle + Math.PI / 2, angle - Math.PI / 2, 12).ToArray();
        return new(
            [
                (0, 0),
                .. end,
                (2 * miter, 0),
                .. end.Reverse()
                    .Select(_ => (_.Back, -_.Across))
            ],
            miter);
    }

    static IEnumerable<(double Back, double Across)> Arc(double back, double across, double radiusBack, double radiusAcross, double from, double to, int steps)
    {
        for (var i = 0; i <= steps; i++)
        {
            var angle = from + (to - from) * i / steps;
            yield return (back + Math.Cos(angle) * radiusBack, across + Math.Sin(angle) * radiusAcross);
        }
    }
}
