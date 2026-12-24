/// <summary>
/// A run's gradient (<c>w14:textFill</c>) as CSS: a background cut to the letters, which are clear over it.
/// </summary>
static class TextFillCss
{
    /// <summary>
    /// The declarations. The run's <c>color</c> stays the one colour that stands for its gradient, for the
    /// lines under and through the text. Each line of the text takes the whole gradient, as in Word.
    /// </summary>
    public static string Declarations(GradientFill gradient, bool highlighted)
    {
        // The highlight is painted in the box of the last background: past the letters
        var image = highlighted ? $"{Image(gradient)}, none" : Image(gradient);
        var clip = highlighted ? "text, border-box" : "text";
        return $"background-image: {image}; -webkit-background-clip: {clip}; background-clip: {clip}; -webkit-text-fill-color: transparent; -webkit-box-decoration-break: clone; box-decoration-break: clone; ";
    }

    static string Image(GradientFill gradient)
    {
        var stops = string.Join(", ", gradient.AllStops.Select(_ => $"{Color(_)} {Percent(_.Position)}"));
        if (gradient.Path is { } path)
        {
            // CSS has no gradient out to a box's sides. An ellipse through them has their colours there.
            var shape = path == GradientPath.Circle ? "circle farthest-corner" : "ellipse farthest-side";
            var focus = gradient.Focus;
            return $"radial-gradient({shape} at {Percent((focus.Left + 1 - focus.Right) / 2)} {Percent((focus.Top + 1 - focus.Bottom) / 2)}, {stops})";
        }

        return $"linear-gradient({Direction(gradient)}, {stops})";
    }

    /// <summary>CSS counts its angle from straight up; a diagonal that is the box's own it names by its corner.</summary>
    static string Direction(GradientFill gradient)
    {
        var degrees = (gradient.DirectionDegrees % 360 + 360) % 360;
        var corner = gradient.Scaled
            ? degrees switch
            {
                45 => "to bottom right",
                135 => "to bottom left",
                225 => "to top left",
                315 => "to top right",
                _ => null
            }
            : null;
        return corner ?? $"{Number((degrees + 90) % 360)}deg";
    }

    static string Color(GradientStop stop)
    {
        var alpha = (int) Math.Round(Math.Clamp(stop.Alpha, 0, 1) * 255);
        return DocumentExportHelpers.NormalizeColor(alpha == 255 ? stop.ColorHex : $"{alpha:X2}{stop.ColorHex}") ?? "#000000";
    }

    static string Percent(double share) =>
        $"{Number(share * 100)}%";

    static string Number(double value) =>
        value.ToString("0.##", CultureInfo.InvariantCulture);
}
