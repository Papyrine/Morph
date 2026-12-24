/// <summary>
/// A point's data label set in its lines: what it says, cut short where there is no room for all of it, and the box
/// round it, which has its insets in it and is turned with it.
/// </summary>
sealed record DataLabelBlock(string Text, ChartDataLabels Look, float Width, float Height)
{
    /// <summary>The width its lines are set in, in the middle of its box.</summary>
    public required float Room { get; init; }

    /// <summary>
    /// Whether the text and its box are not as wide as each other: it has several lines, or the file gives the box
    /// a size, or keeps the text in one line however long that is.
    /// </summary>
    public bool Apart { get; init; }

    double Sine => Math.Abs(Math.Sin(Look.Rotation * Math.PI / 180));

    double Cosine => Math.Abs(Math.Cos(Look.Rotation * Math.PI / 180));

    /// <summary>What its box, turned as it is, takes across the chart.</summary>
    public float Across => (float) (Width * Cosine + Height * Sine);

    /// <summary>What its box, turned as it is, takes down the chart.</summary>
    public float Down => (float) (Width * Sine + Height * Cosine);
}
