/// <summary>
/// How an outline goes round its corners (<c>a:round</c>, <c>a:bevel</c>, <c>a:miter</c>). The default is
/// <see cref="Round"/>, which is what Word, PowerPoint and Excel draw a line with that names none and has no
/// theme line to take one from.
/// </summary>
/// <param name="Kind">The corner's shape.</param>
/// <param name="Limit">
/// How far a mitre may run, as its length over the line's width: past that the corner is a bevel. 0 for a join
/// that is not a mitre.
/// </param>
readonly record struct StrokeJoin(StrokeJoinKind Kind, double Limit)
{
    /// <summary>The limit of a mitre that says none.</summary>
    public const double PlainLimit = 8;

    /// <summary>A corner rounded off, half the line's width round.</summary>
    public static StrokeJoin Round => default;

    /// <summary>A corner cut straight across.</summary>
    public static StrokeJoin Bevel { get; } = new(StrokeJoinKind.Bevel, 0);

    /// <summary>A corner drawn out to its point, up to the limit an unsaid one has.</summary>
    public static StrokeJoin Miter { get; } = new(StrokeJoinKind.Miter, PlainLimit);

    /// <summary>A mitre of that limit. No corner is under 1, a straight line's.</summary>
    public static StrokeJoin MiterTo(double limit) =>
        new(StrokeJoinKind.Miter, Math.Max(1, limit));

    /// <summary>
    /// The join as SVG says it, beginning with a space, or nothing where it is what SVG draws anyway: a mitre of
    /// limit 4.
    /// </summary>
    public string SvgAttributes =>
        Kind switch
        {
            StrokeJoinKind.Round => " stroke-linejoin=\"round\"",
            StrokeJoinKind.Bevel => " stroke-linejoin=\"bevel\"",
            _ when Math.Abs(Limit - 4) < 0.001 => "",
            _ => string.Create(CultureInfo.InvariantCulture, $" stroke-miterlimit=\"{Limit:0.###}\"")
        };

    /// <summary>The <see cref="SvgAttributes"/> of a box, whose corners run to 1.41 of the line's width.</summary>
    public string SvgBoxAttributes =>
        this is {Kind: StrokeJoinKind.Miter, Limit: > 1.42} ? "" : SvgAttributes;
}

/// <summary>The shape of a corner in a stroked outline.</summary>
enum StrokeJoinKind
{
    /// <summary>Rounded off.</summary>
    Round,

    /// <summary>Cut straight across.</summary>
    Bevel,

    /// <summary>Drawn out to its point.</summary>
    Miter
}
