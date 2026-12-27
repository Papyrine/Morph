/// <summary>
/// Gradient fill for a shape (a:gradFill): its stops, and either the angle they run at (a:lin) or the
/// path they run out to (a:path). <see cref="GradientPlacement"/> says where on a shape that is.
/// </summary>
sealed record GradientFill
{
    /// <summary>
    /// Every stop, in order, where there are more than two or they do not sit at the ends, those
    /// <see cref="GradientBlend"/> lays between two colours included; null for a plain two-stop gradient
    /// from <see cref="StartColorHex"/> to <see cref="EndColorHex"/>.
    /// gradient's frames run blue, pink, orange: from the first stop to the last alone they ran
    /// blue to orange through a muddy brown.
    /// </summary>
    public IReadOnlyList<GradientStop>? Stops { get; init; }

    /// <summary>The stops to draw, positions 0..1 along the gradient.</summary>
    public IReadOnlyList<GradientStop> AllStops =>
        Stops ??
        [
            new(0, StartColorHex, StartAlpha),
            new(1, EndColorHex, EndAlpha)
        ];

    /// <summary>First stop colour as 6-digit hex (e.g. "FF0000").</summary>
    public required string StartColorHex { get; init; }

    /// <summary>Last stop colour as 6-digit hex.</summary>
    public required string EndColorHex { get; init; }

    /// <summary>Direction in degrees, clockwise from left-to-right (<c>a:lin/@ang</c> divided by 60000).</summary>
    public required double DirectionDegrees { get; init; }

    /// <summary>
    /// The direction is that of a square and is stretched with the box (<c>a:lin/@scaled</c>): 45° runs
    /// square to the box's other diagonal, whatever its proportions.
    /// </summary>
    public bool Scaled { get; init; }

    /// <summary>
    /// What the gradient runs out to from <see cref="Focus"/> (<c>a:path/@path</c>); null for one that runs
    /// along a line at <see cref="DirectionDegrees"/>.
    /// </summary>
    public GradientPath? Path { get; init; }

    /// <summary>
    /// The rectangle a path gradient runs from (<c>a:path/a:fillToRect</c>), of the shape's box: its first
    /// stop fills it.
    /// </summary>
    public GradientBox Focus { get; init; } = GradientBox.Centre;

    /// <summary>
    /// The box the gradient runs over, of the shape's (<c>a:tileRect</c>). What it leaves of the shape is
    /// filled by repeating it, mirrored from one to the next (<see cref="GradientPlacement"/>);
    /// <c>a:gradFill/@flip</c> says whether to and Office takes no notice of it.
    /// </summary>
    public GradientBox Tile { get; init; }

    /// <summary>
    /// The gradient turns and flips with its shape (<c>a:gradFill/@rotWithShape</c>). Without it the
    /// gradient stays level, over the bounds of the shape as it stands turned.
    /// </summary>
    public bool TurnsWithShape { get; init; } = true;

    /// <summary>
    /// Opacity of the first and last stops, 0..1 (<c>a:alpha</c> on the stop colour, 1 when absent).
    /// A soft template accent — labels/04's pale hexagons — declares its gradient stops at 20-40%
    /// alpha over the page, and drawing them opaque saturated every one.
    /// </summary>
    public double StartAlpha { get; init; } = 1.0;

    public double EndAlpha { get; init; } = 1.0;

    /// <summary>
    /// Whether two gradients are drawn alike: their stops too, which each reading of a file lists afresh. Runs
    /// of one look are drawn as one, and a gradient is part of a run's look.
    /// </summary>
    public bool Equals(GradientFill? other)
    {
        if (ReferenceEquals(this, other))
        {
            return true;
        }

        return other != null &&
               DirectionDegrees.Equals(other.DirectionDegrees) &&
               Scaled == other.Scaled &&
               Path == other.Path &&
               Focus == other.Focus &&
               Tile == other.Tile &&
               TurnsWithShape == other.TurnsWithShape &&
               AllStops.SequenceEqual(other.AllStops);
    }

    public override int GetHashCode() =>
        HashCode.Combine(StartColorHex, EndColorHex, DirectionDegrees, Path, Focus, Stops?.Count);

    /// <summary>The one colour of the gradient seen from too far off to tell its stops apart.</summary>
    public GradientStop Average()
    {
        var stops = AllStops;
        double red = 0, green = 0, blue = 0, alpha = 0;
        Add(stops[0], stops[0].Position);
        Add(stops[^1], 1 - stops[^1].Position);
        for (var index = 1; index < stops.Count; index++)
        {
            var share = (stops[index].Position - stops[index - 1].Position) / 2;
            Add(stops[index - 1], share);
            Add(stops[index], share);
        }

        return new(0, $"{Channel(red)}{Channel(green)}{Channel(blue)}", alpha);

        void Add(GradientStop stop, double share)
        {
            if (stop.ColorHex.TryParse(out var stopRed, out var stopGreen, out var stopBlue))
            {
                red += stopRed * share;
                green += stopGreen * share;
                blue += stopBlue * share;
            }

            alpha += stop.Alpha * share;
        }

        static string Channel(double value) =>
            ((int) Math.Clamp(Math.Round(value), 0, 255)).ToString("X2", CultureInfo.InvariantCulture);
    }

    /// <summary>The gradient run from its last stop to its first.</summary>
    public GradientFill Reversed() =>
        this with
        {
            StartColorHex = EndColorHex,
            StartAlpha = EndAlpha,
            EndColorHex = StartColorHex,
            EndAlpha = StartAlpha,
            Stops = Stops is { } stops
                ?
                [
                    .. stops
                        .Reverse()
                        .Select(_ => _ with
                        {
                            Position = 1 - _.Position
                        })
                ]
                : null
        };

    /// <summary>The gradient with each stop's colour <see cref="HexColor.Shaded"/>.</summary>
    public GradientFill Shaded(double shade) =>
        this with
        {
            Stops = Stops?.Select(_ => _ with
            {
                ColorHex = _.ColorHex.Shaded(shade)
            }).ToList(),
            StartColorHex = StartColorHex.Shaded(shade),
            EndColorHex = EndColorHex.Shaded(shade)
        };

    /// <summary>
    /// The gradient of a shape flipped left to right, for a shape that has no flip of its own to give it
    /// (<see cref="FloatingTextBoxElement"/>, whose outline is mirrored instead).
    /// </summary>
    public GradientFill Mirrored()
    {
        if (!TurnsWithShape)
        {
            return this;
        }

        return this with
        {
            DirectionDegrees = Path == null ? 180 - DirectionDegrees : DirectionDegrees,
            Focus = Focus.Mirrored(),
            Tile = Tile.Mirrored()
        };
    }

    /// <summary>
    /// Where the first and the last stop stand for a box: on the line through its centre in the
    /// gradient's direction, just far enough apart that the box's corners take the end colours. Read
    /// off PowerPoint 16's export of a 220 by 110pt box at 0, 30, 45, 90, 135 and 210 degrees, scaled
    /// and not (2026-12-24), to a pixel each.
    /// </summary>
    public ((double X, double Y) Start, (double X, double Y) End) Axis(double x, double y, double width, double height)
    {
        var radians = DirectionDegrees * Math.PI / 180;

        // Rounded so that a right angle's zero is one, not 6e-17
        var across = Math.Round(Math.Cos(radians), 12) * (Scaled ? height : 1);
        var down = Math.Round(Math.Sin(radians), 12) * (Scaled ? width : 1);
        var length = Math.Sqrt(across * across + down * down);
        if (length > 0)
        {
            across /= length;
            down /= length;
        }

        var half = (Math.Abs(across) * width + Math.Abs(down) * height) / 2;
        var centreX = x + width / 2;
        var centreY = y + height / 2;
        return (
            (centreX - across * half, centreY - down * half),
            (centreX + across * half, centreY + down * half));
    }
}

/// <summary>One stop of a <see cref="GradientFill"/>: where along it (0..1), its colour and opacity.</summary>
sealed record GradientStop(double Position, string ColorHex, double Alpha);
