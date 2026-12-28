using A = OfficeOpenXml.Drawing;

/// <summary>
/// The dashes of a DrawingML line, as the lengths of each and of the gap after it, in multiples of the line's width.
/// </summary>
static class LineDashReader
{
    // What a:ds counts its lengths in: thousandths of a percent of the line's width
    const double unitsPerWidth = 100_000;

    static readonly Dictionary<A.PresetLineDashValues, IReadOnlyList<double>> presets = new()
    {
        [A.PresetLineDashValues.Dot] = [1, 3],
        [A.PresetLineDashValues.SystemDot] = [1, 1],
        [A.PresetLineDashValues.Dash] = [4, 3],
        [A.PresetLineDashValues.SystemDash] = [3, 1],
        [A.PresetLineDashValues.LargeDash] = [8, 3],
        [A.PresetLineDashValues.DashDot] = [4, 3, 1, 3],
        [A.PresetLineDashValues.LargeDashDot] = [8, 3, 1, 3],
        [A.PresetLineDashValues.LargeDashDotDot] = [8, 3, 1, 3, 1, 3],
        [A.PresetLineDashValues.SystemDashDot] = [3, 1, 1, 1],
        [A.PresetLineDashValues.SystemDashDotDot] = [3, 1, 1, 1, 1, 1]
    };

    /// <summary>
    /// A line's <c>a:prstDash</c> (ECMA-376 ST_PresetLineDashVal) or <c>a:custDash</c>; null for a whole line, and for
    /// a dash that says nothing that can be drawn. Word 16 draws a custom one round a shape and round a picture alike:
    /// its XPS has 3 1 1 2 for stops of 300% and 100%, then 100% and 200% (2026-12-28).
    /// </summary>
    /// <remarks>
    /// A dash's round ends are within its length, where a painter puts them past it. So it is a line's width shorter
    /// here, and the gap as much longer: Word's XPS has 3 4 for a <c>dash</c> of 4 3, and 0 2 for a <c>sysDot</c> of
    /// 1 1, dots that touch (2026-12-28). A square cap is that of the line's two ends alone.
    /// </remarks>
    public static IReadOnlyList<double>? Read(A.Outline? line)
    {
        if (Declared(line) is not { } lengths ||
            line?.CapType?.Value != A.LineCapValues.Round)
        {
            return Declared(line);
        }

        var rounded = new List<double>(lengths.Count);
        for (var index = 0; index < lengths.Count; index += 2)
        {
            var dash = Math.Max(0, lengths[index] - 1);
            rounded.Add(dash);
            rounded.Add(lengths[index] + lengths[index + 1] - dash);
        }

        return rounded;
    }

    static IReadOnlyList<double>? Declared(A.Outline? line)
    {
        if (line?.GetFirstChild<A.PresetDash>()?.Val?.Value is { } preset)
        {
            return presets.GetValueOrDefault(preset);
        }

        if (line?.GetFirstChild<A.CustomDash>() is not { } custom)
        {
            return null;
        }

        var lengths = custom
            .Elements<A.DashStop>()
            .SelectMany(_ => new[] {Length(_, "d"), Length(_, "sp")})
            .ToList();
        return lengths.Any(_ => _ < 0) || lengths.Sum() <= 0 ? null : lengths;
    }

    // In thousandths of a percent, or with the sign of one that is written as such
    static double Length(A.DashStop stop, string name)
    {
        var value = stop.AttributeValue(name).AsSpan();
        var isPercentage = value.EndsWith("%");
        return double.TryParse(isPercentage ? value[..^1] : value, NumberStyles.Float, CultureInfo.InvariantCulture, out var length)
            ? length / (isPercentage ? 100 : unitsPerWidth)
            : 0;
    }
}
