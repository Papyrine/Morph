/// <summary>
/// What text keeps clear of round one floating drawing: where the drawing stands, its box there and its
/// clearances. Held by the paragraph the drawing is anchored to (<see cref="ParagraphElement.Wraps"/>), and not
/// by what it is drawn as, since a group is drawn as many elements or none and text goes round it once.
/// </summary>
sealed record WrapArea
{
    public required WrapType Wrap { get; init; }

    public WrapTextSide Side { get; init; }

    public double DistanceLeftPoints { get; init; }

    public double DistanceTopPoints { get; init; }

    public double DistanceRightPoints { get; init; }

    public double DistanceBottomPoints { get; init; }

    public HorizontalAnchor HorizontalAnchor { get; init; }

    public double HorizontalPositionPoints { get; init; }

    public double? HorizontalPositionPercent { get; init; }

    public VerticalAnchor VerticalAnchor { get; init; }

    public double VerticalPositionPoints { get; init; }

    public double? VerticalPositionPercent { get; init; }

    public MarginStrip? VerticalStrip { get; init; }

    public double WidthPoints { get; init; }

    public double HeightPoints { get; init; }

    public double RotationDegrees { get; init; }

    /// <summary>What the drawing's effects take beyond its size (<c>wp:effectExtent</c>).</summary>
    public ImageEffectExtent? EffectExtent { get; init; }

    /// <summary>The text box text goes round, whose size and place are what its own text gives it, or null.</summary>
    public FloatingTextBoxElement? TextBox { get; init; }

    /// <summary>
    /// The box text goes round, from the drawing's own corner: the one seen, for a drawing turned a quarter,
    /// and otherwise the drawing unturned, with its effect extents on every side. Word-probed 2026-12-25 with
    /// pictures and shapes of 100 by 40pt: turned 45 to under 135 degrees the text left a hole 40 by 100 about
    /// the middle, and at 30, 44 and 135 the hole it left at none. Extents of 5, 10, 15 and 20pt widened it as
    /// they are written, for a picture, a shape, a text box and a group, and for one turned 90 degrees too; the
    /// clearances are added to them.
    /// </summary>
    public (double Left, double Top, double Width, double Height) Box
    {
        get
        {
            var (left, top, width, height) = IsQuarterTurned(RotationDegrees)
                ? ((WidthPoints - HeightPoints) / 2, (HeightPoints - WidthPoints) / 2, HeightPoints, WidthPoints)
                : (0, 0, WidthPoints, HeightPoints);
            return EffectExtent is { } effect
                ? (left - effect.Left, top - effect.Top, width + effect.Left + effect.Right, height + effect.Top + effect.Bottom)
                : (left, top, width, height);
        }
    }

    /// <summary>
    /// Whether a drawing is turned nearer a quarter round than upright, which is when Word goes by it as it is
    /// seen, as wide as it is tall.
    /// </summary>
    public static bool IsQuarterTurned(double rotationDegrees) =>
        (rotationDegrees % 180 + 180) % 180 is >= 45 and < 135;

    /// <summary>What text keeps clear of round a picture that says so itself, or null.</summary>
    public static WrapArea? Of(FloatingImageElement image) =>
        image.WrapType == WrapType.None
            ? null
            : new()
            {
                Wrap = image.WrapType,
                Side = image.WrapTextSide,
                DistanceLeftPoints = image.WrapDistanceLeftPoints,
                DistanceTopPoints = image.WrapDistanceTopPoints,
                DistanceRightPoints = image.WrapDistanceRightPoints,
                DistanceBottomPoints = image.WrapDistanceBottomPoints,
                HorizontalAnchor = image.HorizontalAnchor,
                HorizontalPositionPoints = image.HorizontalPositionPoints,
                HorizontalPositionPercent = image.HorizontalPositionPercent,
                VerticalAnchor = image.VerticalAnchor,
                VerticalPositionPoints = image.VerticalPositionPoints,
                VerticalPositionPercent = image.VerticalPositionPercent,
                VerticalStrip = image.VerticalStrip,
                WidthPoints = image.WidthPoints,
                HeightPoints = image.HeightPoints,
                RotationDegrees = image.RotationDegrees
            };

    /// <summary>What text keeps clear of round a text box that says so itself, or null.</summary>
    public static WrapArea? Of(FloatingTextBoxElement textBox) =>
        textBox.WrapType == WrapType.None
            ? null
            : new WrapArea
            {
                Wrap = textBox.WrapType,
                Side = textBox.WrapTextSide,
                DistanceLeftPoints = textBox.WrapDistanceLeftPoints,
                DistanceTopPoints = textBox.WrapDistanceTopPoints,
                DistanceRightPoints = textBox.WrapDistanceRightPoints,
                DistanceBottomPoints = textBox.WrapDistanceBottomPoints
            }.Round(textBox);

    /// <summary>This round a text box where it stands, at the size it has.</summary>
    public WrapArea Round(FloatingTextBoxElement textBox) =>
        this with
        {
            TextBox = textBox,
            HorizontalAnchor = textBox.HorizontalAnchor,
            HorizontalPositionPoints = textBox.HorizontalPositionPoints,
            HorizontalPositionPercent = textBox.HorizontalPositionPercent,
            VerticalAnchor = textBox.VerticalAnchor,
            VerticalPositionPoints = textBox.VerticalPositionPoints,
            VerticalPositionPercent = textBox.VerticalPositionPercent,
            VerticalStrip = textBox.VerticalStrip,
            WidthPoints = textBox.WidthPoints,
            HeightPoints = textBox.HeightPoints,
            RotationDegrees = textBox.RotationDegrees
        };
}
