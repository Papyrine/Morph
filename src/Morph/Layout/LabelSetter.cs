/// <summary>
/// Sets the labels of an axis that wrap in a width of their own, each a block as wide as its longest line: the
/// names up the side of bars (<see cref="SideLabels"/>) and those of the outer levels of categories
/// (<see cref="CategoryTiers"/>).
/// </summary>
sealed class LabelSetter(CanonicalParagraphMeasurer measurer, ChartTextStyle style, float line)
{
    /// <summary>The width of a text's longest word, which nothing is broken in.</summary>
    public float LongestWord(string text) =>
        measurer.MeasureLongestTokenWidth(ChartComposer.Paragraph(text, style, TextAlignment.Center));

    /// <summary>
    /// A category's label in a width of <paramref name="room"/>, a word longer than that broken, on as many
    /// lines as it needs or else <paramref name="most"/>, the last of them ended in an ellipsis.
    /// </summary>
    public SideLabel Set(int category, string text, float room, int most)
    {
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
