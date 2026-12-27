/// <summary>
/// Pattern fill for a shape (a:pattFill): two colours laid in a cell of 8 by 8 (<see cref="PatternCells"/>)
/// that repeats over the page.
/// </summary>
/// <remarks>
/// Probed in PowerPoint 16 (2026-12-24) with all 54 presets on 100 by 76pt boxes, exported at 1280, 1920 and
/// 3840 pixels across. A pattern pixel is <see cref="PixelPoints"/> square whatever the shape's size, so a
/// cell is 6pt, and it grows with the export. The cells are laid from the SLIDE's corner, not the shape's:
/// the same preset on twelve boxes at fractional offsets reads on across all of them. Nothing turns, flips
/// or stretches it, neither the shape's own transform nor its group's.
/// </remarks>
sealed record PatternFill
{
    /// <summary>The side of a pattern pixel in points: 1/96 inch.</summary>
    public const double PixelPoints = 0.75;

    /// <summary>The side of the cell that repeats, in points.</summary>
    public const double CellPoints = PatternCells.Size * PixelPoints;

    /// <summary>The pattern (<c>a:pattFill/@prst</c>).</summary>
    public required string Preset { get; init; }

    /// <summary>The colour of the pattern's own pixels (<c>a:fgClr</c>), as 6-digit hex; black where none is given.</summary>
    public string ForeColorHex { get; init; } = "000000";

    /// <summary>Opacity of the pattern's own pixels, 0..1, over what is behind the shape.</summary>
    public double ForeAlpha { get; init; } = 1;

    /// <summary>The colour of the pixels between them (<c>a:bgClr</c>), as 6-digit hex; white where none is given.</summary>
    public string BackColorHex { get; init; } = "FFFFFF";

    /// <summary>Opacity of the pixels between, 0..1. It is not under the pattern's own pixels.</summary>
    public double BackAlpha { get; init; } = 1;

    /// <summary>The pattern with its two colours changed about.</summary>
    public PatternFill Inverted() =>
        this with
        {
            ForeColorHex = BackColorHex,
            ForeAlpha = BackAlpha,
            BackColorHex = ForeColorHex,
            BackAlpha = ForeAlpha
        };

    /// <summary>The pattern with both colours <see cref="HexColor.Shaded"/>.</summary>
    public PatternFill Shaded(double shade) =>
        this with
        {
            ForeColorHex = ForeColorHex.Shaded(shade),
            BackColorHex = BackColorHex.Shaded(shade)
        };

    /// <summary>
    /// The pattern's cell as what to paint, bottom first, for an output that can repeat it itself. Where a
    /// colour is not opaque nothing lies under anything else, so that no colour shows through another.
    /// </summary>
    public IReadOnlyList<PatternLayer> Layers()
    {
        var shares = PatternCells.Shares(Preset);
        var opaque = this is {ForeAlpha: >= 1, BackAlpha: >= 1};
        var layers = new List<PatternLayer>();
        if (opaque)
        {
            layers.Add(new(BackColorHex, 1, [(0, 0, PatternCells.Size, PatternCells.Size)]));
        }

        foreach (var share in shares.Distinct().Order())
        {
            var (color, alpha) = Mixed(share);
            if (share > 0 ||
                !opaque)
            {
                layers.Add(new(color, alpha, PatternCells.Rectangles(shares, share)));
            }
        }

        return layers;
    }

    /// <summary>What a pixel shows that is this much foreground, and the rest background.</summary>
    public (string ColorHex, double Alpha) Mixed(double share)
    {
        var fore = share * Math.Clamp(ForeAlpha, 0, 1);
        var back = (1 - share) * Math.Clamp(BackAlpha, 0, 1);
        var alpha = fore + back;
        if (alpha <= 0)
        {
            return (BackColorHex, 0);
        }

        ForeColorHex.TryParseArgb(out _, out var foreRed, out var foreGreen, out var foreBlue);
        BackColorHex.TryParseArgb(out _, out var backRed, out var backGreen, out var backBlue);
        return (HexColor.ToHex(Mix(foreRed, backRed), Mix(foreGreen, backGreen), Mix(foreBlue, backBlue)), alpha);

        byte Mix(byte ofFore, byte ofBack) =>
            (byte) Math.Round((ofFore * fore + ofBack * back) / alpha);
    }

    /// <summary>The one colour that stands for the pattern where only one can be drawn: its average.</summary>
    public string Average() =>
        Mixed(PatternCells.Shares(Preset).Average()).ColorHex;
}
