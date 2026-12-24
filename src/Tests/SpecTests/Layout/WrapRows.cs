/// <summary>
/// A <see cref="WrapProbe"/> page read as its rows, one string each: where every stretch of the row starts, with
/// its first and last word. Rows are told apart by their baselines.
/// </summary>
static class WrapRows
{
    public static string Text(string text, string properties = "") =>
        $"""<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";

    /// <summary>A page of <paramref name="content"/> between a paragraph "before" and one "tail".</summary>
    public static LaidOutPage Page(string content, string properties = "", int mode = 15) =>
        WrapProbe.Layout(WrapProbe.Paragraph("before") + WrapProbe.Paragraph(content, properties) + WrapProbe.Paragraph("tail"), mode)[0];

    /// <summary>The rows after the first <paramref name="skip"/> lines, down the page.</summary>
    public static List<string> Rows(LaidOutPage page, int skip = 1) =>
    [
        .. WrapProbe.TextLines(page)
            .Skip(skip)
            .GroupBy(_ => MathF.Round(_.Baseline, 1))
            .OrderBy(_ => _.Key)
            .Select(_ => string.Join(" | ", _.OrderBy(line => line.X).Select(Stretch)))
    ];

    static string Stretch(PlacedLine line)
    {
        var words = WrapProbe.TextOf(line).Split(' ');
        var start = line.Runs[0].X.ToString("0.#", CultureInfo.InvariantCulture);
        return words.Length == 1 ? $"{start} {words[0]}" : $"{start} {words[0]}-{words[^1]}";
    }

    /// <summary>The first rows are the ones <paramref name="expected"/>.</summary>
    public static async Task Reads(List<string> rows, params string[] expected) =>
        await Assert.That(string.Join('\n', rows.Take(expected.Length))).IsEqualTo(string.Join('\n', expected));
}
