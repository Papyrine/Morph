/// <summary>
/// The names up the side of a chart's bars, one to a category. Read off PowerPoint 16 (2026-12-24) on 190 charts
/// of 2 to 12 categories: names of 1 to 30 words and of one long one, at 12 and 24pt, turned by six angles. Upright
/// they wrap in half of what the plot could be wide, a word longer than that broken, on as many lines as the bands
/// of their categories hold, and end in an ellipsis where there is more. Turned, they are the labels under a level
/// axis (<see cref="CategoryLabels"/>) with the whole axis turned a quarter.
/// </summary>
sealed class SideLabels(CanonicalParagraphMeasurer measurer, IReadOnlyList<string> texts, ChartAxis? axis, ChartTextStyle style, float line, bool beyond)
{
    readonly LabelSetter setter = new(measurer, style, line);
    readonly List<SideLabel> upright = [];

    /// <summary>The labels as they are under a level axis, where these are turned.</summary>
    public CategoryLabels? Turned { get; } = axis?.LabelRotation is { } rotation && rotation != 0
        ? new(measurer, texts, axis with { LabelRotation = Math.Abs(rotation) == 90 ? 0 : rotation < 0 ? rotation + 90 : rotation - 90 }, style, line)
        {
            Over = beyond
        }
        : null;

    /// <summary>They stand to the right of their axis.</summary>
    public bool Beyond => beyond;

    /// <summary>How many categories there are to a label drawn.</summary>
    public int Step { get; private set; } = 1;

    /// <summary>The upright ones that are drawn.</summary>
    public IReadOnlyList<SideLabel> Upright => upright;

    /// <summary>How far they are turned, in degrees clockwise.</summary>
    public double Rotation => axis?.LabelRotation ?? 0;

    /// <summary>Whether any is set, be it one with no text.</summary>
    public bool Any => upright.Count > 0 || Turned?.Drawn.Count > 0;

    /// <summary>How far across the widest of them reaches from where they start.</summary>
    public float Across => Turned?.Depth ?? upright.Select(_ => _.Width).DefaultIfEmpty(0).Max();

    /// <summary>
    /// Settles how the labels are set, with a <paramref name="band"/> of the axis to each category and
    /// <paramref name="room"/> across from it.
    /// </summary>
    public void Fit(float band, float room)
    {
        if (Turned != null)
        {
            Turned.Fit(band, room);
            Step = Turned.Step;
            return;
        }

        upright.Clear();
        if (texts.Count == 0 ||
            band <= 0)
        {
            return;
        }

        Step = Math.Clamp(axis?.LabelSkip ?? (int) Math.Min(Math.Ceiling(line / band), texts.Count), 1, texts.Count);
        var most = Math.Max(1, (int) Math.Floor(Step * band / line + 1e-4));
        for (var category = 0; category < texts.Count; category += Step)
        {
            upright.Add(setter.Set(category, texts[category], Math.Max(room, line), most));
        }
    }
}
