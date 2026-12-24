/// <summary>
/// The names up the side of a chart's bars, one to a category. Read off PowerPoint 16 (2026-12-24) on 190 charts
/// of 2 to 12 categories: names of 1 to 30 words and of one long one, at 12 and 24pt, turned by six angles. Upright
/// they wrap in half of what the plot could be wide, a word longer than that broken, on as many lines as the bands
/// of their categories hold, and end in an ellipsis where there is more. Turned, they are the labels under a level
/// axis (<see cref="CategoryLabels"/>) with the whole axis turned a quarter.
/// </summary>
sealed class SideLabels(CanonicalParagraphMeasurer measurer, IReadOnlyList<string> texts, ChartAxis? axis, ChartTextStyle style, float line, bool beyond)
{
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

    /// <summary>The upright ones that are drawn.</summary>
    public IReadOnlyList<SideLabel> Upright => upright;

    /// <summary>How far they are turned, in degrees clockwise.</summary>
    public double Rotation => axis?.LabelRotation ?? 0;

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
            return;
        }

        upright.Clear();
        if (texts.Count == 0 ||
            band <= 0)
        {
            return;
        }

        var step = Math.Clamp(axis?.LabelSkip ?? (int) Math.Min(Math.Ceiling(line / band), texts.Count), 1, texts.Count);
        var most = Math.Max(1, (int) Math.Floor(step * band / line + 1e-4));
        for (var category = 0; category < texts.Count; category += step)
        {
            upright.Add(Set(category, Math.Max(room, line), most));
        }
    }

    SideLabel Set(int category, float room, int most)
    {
        var text = texts[category];
        var lines = Lines(text, room);
        if (lines <= most)
        {
            return new(category, text, Width(text, room), lines * line)
            {
                Room = room
            };
        }

        // One cut short is as wide as it is without its ellipsis, and each of its lines is in the middle of that:
        // the ellipsis hangs past the last
        text = ChartTextCut.Shortened(measurer, [new(text, style)], room, _ => Lines(_[0].Text, room) <= most)[0].Text;
        var whole = text[..^1];
        var start = LastLine(whole, room);
        return new(category, whole[..start].TrimEnd(' '), Width(whole, room), Lines(whole, room) * line)
        {
            Room = room,
            Ending = text[start..],
            EndingWidth = Width(text[start..]),
            Hang = (Width(text[start..]) - Width(whole[start..])) / 2
        };
    }

    // Where the last line of a text starts: at the word that takes the text to it, or where that is broken
    int LastLine(string text, float room)
    {
        var count = Lines(text, room);
        if (count <= 1)
        {
            return 0;
        }

        var (least, most) = (1, text.Length);
        while (least < most)
        {
            var middle = least + (most - least) / 2;
            if (Lines(text[..middle], room) < count)
            {
                least = middle + 1;
            }
            else
            {
                most = middle;
            }
        }

        var word = text.LastIndexOfAny([' ', '\n', '-'], least - 1) + 1;
        return word > 0 &&
               word < least &&
               Lines(text[..word], room) < count &&
               Lines(text[word..least], room) == 1
            ? word
            : least - 1;
    }

    int Lines(string text, float room) =>
        Math.Max(1, measurer.LayoutLines(ChartComposer.Paragraph(text, style, TextAlignment.Center), room).Count);

    float Width(string text, float room = 10000) =>
        measurer.MeasureParagraphNaturalWidth(ChartComposer.Paragraph(text, style, TextAlignment.Center), room);
}
