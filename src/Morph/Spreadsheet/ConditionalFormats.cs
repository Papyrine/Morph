using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A sheet's conditional formatting, resolved against cached cell values.
///
/// A rule pairs a condition with a <em>differential</em> format (<c>dxf</c>) — a partial style that
/// overlays the cell's own rather than replacing it, so a rule supplying only a fill leaves the font
/// alone. That partiality is the whole design, and it is why this returns an overlay rather than a
/// <see cref="CellStyle"/>.
///
/// Rules are decided from the cells' cached values, their formulas worked out by the formula engine
/// over those values. A formula is written against the top-left cell of the box around all of the
/// rule's ranges, whichever range is named first and whether or not that cell is in any of them
/// (<c>C5:C10 A1:A3</c> is written against A1), and is moved to each cell as a relative reference
/// moves; one resting on TODAY, NOW or RAND is skipped, since what it gave when the reference was
/// printed is not what it gives now. <c>dataBar</c> and <c>iconSet</c> draw inside the cell
/// (<see cref="DataBarFor"/>, <see cref="IconFor"/>).
///
/// A rule that says <c>stopIfTrue</c> and holds at a cell keeps every rule of a lower priority from
/// it, the bars, icons and scales included, whether or not it has a format of its own.
/// </summary>
sealed partial class ConditionalFormats
{
    // By priority, the highest (1) first. Two of one priority: the later in the file is above.
    readonly List<Rule> rules;
    readonly bool stops;
    S.Stylesheet? stylesheet;
    ThemeColors? themeColors;
    Func<(FormulaWorkbook Book, int Sheet)?>? formulas;
    (FormulaWorkbook Book, int Sheet)? context;
    bool contextRead;

    /// <param name="worksheet">The sheet whose rules and cached values are read.</param>
    /// <param name="stylesheet">The workbook's styles, for the rules' differential formats.</param>
    /// <param name="themeColors">The theme, for the rules' theme colours.</param>
    /// <param name="formulas">The workbook's formula engine and this sheet's index in it, asked for
    /// only when a rule needs a cell's value or a formula; null leaves such rules unapplied.</param>
    public ConditionalFormats(S.Worksheet worksheet, S.Stylesheet? stylesheet, ThemeColors? themeColors, Func<(FormulaWorkbook Book, int Sheet)?>? formulas = null)
    {
        this.stylesheet = stylesheet;
        this.themeColors = themeColors;
        this.formulas = formulas;
        ParseIconSets(worksheet);

        List<Rule> parsed = [];
        foreach (var formatting in worksheet.Elements<S.ConditionalFormatting>())
        {
            var ranges = Ranges(formatting.SequenceOfReferences?.InnerText);
            if (ranges.Length == 0)
            {
                continue;
            }

            foreach (var element in formatting.Elements<S.ConditionalFormattingRule>())
            {
                if (ParseDataBar(worksheet, element, ranges) is { } bar)
                {
                    dataBars.Add((ranges, element.Priority?.Value ?? int.MaxValue, bar));
                }
                else if (Parse(element, worksheet, ranges) is { } rule)
                {
                    parsed.Add(rule);
                }
            }
        }

        parsed.Reverse();
        rules = [.. parsed.OrderBy(_ => _.Priority)];
        stops = rules.Any(_ => _.StopIfTrue);
    }

    /// <summary>The space-separated ranges a rule applies to, whole columns and rows (<c>A:A</c>) among them.</summary>
    static SheetRange[] Ranges(string? references) =>
        (references ?? string.Empty)
        .Split(' ', StringSplitOptions.RemoveEmptyEntries)
        .Select(CellReference.ParseArea)
        .OfType<SheetRange>()
        .ToArray();

    static (int Row, int Column) Origin(SheetRange[] ranges) =>
        (ranges.Min(_ => _.FirstRow), ranges.Min(_ => _.FirstColumn));

    static bool Covers(ReadOnlySpan<SheetRange> ranges, int row, int column)
    {
        foreach (var range in ranges)
        {
            if (row >= range.FirstRow &&
                row <= range.LastRow &&
                column >= range.FirstColumn &&
                column <= range.LastColumn)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>Whether a rule of a higher priority than <paramref name="priority"/> holds at the cell and stops the rest.</summary>
    bool Stopped(int priority, int row, int column, string text, double? number) =>
        stops &&
        rules
            .TakeWhile(_ => _.Priority < priority)
            .Any(_ => _.StopIfTrue && Covers(_.Ranges, row, column) && Matches(_, text, number, row, column));

    readonly List<(SheetRange[] Ranges, int Priority, DataBar Bar)> dataBars = [];

    public bool IsEmpty => rules.Count == 0 && dataBars.Count == 0 && iconSets.Count == 0;

    /// <summary>
    /// The data bar a cell holding <paramref name="number"/> draws, as the fraction of the cell it
    /// fills, its colour and whether the value still shows; null when no data bar covers it. Of
    /// several, the highest priority's.
    /// </summary>
    public (double Fraction, string ColorHex, bool ShowValue)? DataBarFor(int row, int column, string text, double? number)
    {
        if (number is not { } value)
        {
            return null;
        }

        foreach (var (ranges, priority, bar) in dataBars.OrderBy(_ => _.Priority))
        {
            if (!Covers(ranges, row, column))
            {
                continue;
            }

            if (Stopped(priority, row, column, text, number))
            {
                return null;
            }

            var share = bar.High > bar.Low ? Math.Clamp((value - bar.Low) / (bar.High - bar.Low), 0, 1) : value >= bar.High ? 1 : 0;
            return ((bar.MinLength + share * (bar.MaxLength - bar.MinLength)) / 100, bar.ColorHex, bar.ShowValue);
        }

        return null;
    }

    /// <summary>
    /// A <c>dataBar</c> rule with its two ends worked out over the numbers its ranges hold. Excel 2010
    /// writes the bar's lengths and fill in a twin rule under the worksheet's <c>extLst</c>, joined by
    /// id: <c>minLength</c>/<c>maxLength</c> default to 10 and 90 percent (to-do-list-for-projects'
    /// 0% task draws a sliver, its 100% one 90% of the cell), and to-do-list says 0 and 100. Without the
    /// twin a bar is Excel 2007's, which draws 10 to 90 percent too.
    /// </summary>
    DataBar? ParseDataBar(S.Worksheet worksheet, S.ConditionalFormattingRule rule, SheetRange[] ranges)
    {
        if (rule.GetFirstChild<S.DataBar>() is not { } bar ||
            Resolve(bar.GetFirstChild<S.Color>()) is not { } color)
        {
            return null;
        }

        var ends = bar.Elements<S.ConditionalFormatValueObject>().ToArray();
        if (ends.Length < 2)
        {
            return null;
        }

        var id = rule.Descendants().FirstOrDefault(_ => _.LocalName == "id")?.InnerText;
        var twin = id == null
            ? null
            : worksheet.GetFirstChild<S.WorksheetExtensionList>()?
                .Descendants()
                .FirstOrDefault(_ => _.LocalName == "cfRule" &&
                                     _.GetAttributes().Any(attribute => attribute.LocalName == "id" && attribute.Value == id))?
                .ChildElements.FirstOrDefault(_ => _.LocalName == "dataBar");

        double Length(string name, double fallback)
        {
            if (twin?.GetAttributes().FirstOrDefault(_ => _.LocalName == name).Value is { } text &&
                double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var length))
            {
                return length;
            }

            return fallback;
        }

        var numbers = Numbers(worksheet, ranges);
        double? End(S.ConditionalFormatValueObject end, string otherwise) =>
            Stop(Kind(end) ?? otherwise, end.Val?.Value, numbers, ranges);
        if (End(ends[0], "min") is not { } min ||
            End(ends[1], "max") is not { } max)
        {
            return null;
        }

        return new(min, max, Length("minLength", 10), Length("maxLength", 90), color, bar.ShowValue?.Value != false);
    }

    static string? Kind(S.ConditionalFormatValueObject end) =>
        end.Type?.Value is { } value ? ((IEnumValue) value).Value : null;

    /// <summary>
    /// The value a bar's end, a scale's stop or an icon's threshold stands at, over the range's
    /// <paramref name="sorted"/> numbers: a stated number or formula, the least or the greatest of
    /// them, a share of the way between those two (<c>percent</c>), or the number that share of them
    /// stand under (<c>percentile</c>). Null where it is none of these.
    /// </summary>
    double? Stop(string? type, string? text, List<double> sorted, SheetRange[] ranges)
    {
        if (type is not ("num" or "formula") &&
            sorted.Count == 0)
        {
            return null;
        }

        switch (type)
        {
            case "min":
                return sorted[0];
            case "max":
                return sorted[^1];
            case "autoMin":
                return Math.Min(0, sorted[0]);
            case "autoMax":
                return Math.Max(0, sorted[^1]);
        }

        if (!double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var stated))
        {
            var origin = Origin(ranges);
            if (string.IsNullOrWhiteSpace(text) ||
                Worked(text, origin, origin.Row, origin.Column) is not {IsNumber: true} worked)
            {
                return null;
            }

            stated = worked.Number;
        }

        return type switch
        {
            "percent" => sorted[0] + (sorted[^1] - sorted[0]) * stated / 100,
            "percentile" => Percentile(sorted, stated / 100),
            _ => stated
        };
    }

    // The sheet's numeric cells in document order, read once for every rule that needs them
    List<(int Row, int Column, double Number)>? numericCells;

    /// <summary>The cached numbers of the cells in <paramref name="ranges"/>, the least first.</summary>
    List<double> Numbers(S.Worksheet worksheet, SheetRange[] ranges)
    {
        numericCells ??= NumericCells(worksheet);
        List<double> numbers = [];
        foreach (var (row, column, number) in numericCells)
        {
            if (Covers(ranges, row, column))
            {
                numbers.Add(number);
            }
        }

        numbers.Sort();
        return numbers;
    }

    static List<(int Row, int Column, double Number)> NumericCells(S.Worksheet worksheet)
    {
        List<(int Row, int Column, double Number)> cells = [];
        foreach (var row in worksheet.GetFirstChild<S.SheetData>()?.Elements<S.Row>() ?? [])
        {
            foreach (var cell in row.Elements<S.Cell>())
            {
                if ((cell.DataType == null || cell.DataType.Value == S.CellValues.Number) &&
                    double.TryParse(cell.CellValue?.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out var number))
                {
                    var reference = cell.CellReference?.Value;
                    cells.Add((CellReference.RowOf(reference), CellReference.ColumnOf(reference), number));
                }
            }
        }

        return cells;
    }

    sealed record DataBar(double Low, double High, double MinLength, double MaxLength, string ColorHex, bool ShowValue);

    readonly List<(SheetRange[] Ranges, int Priority, IconRule Rule)> iconSets = [];

    /// <summary>
    /// The icon an icon set gives a cell holding <paramref name="number"/>, as its set and id, and
    /// whether the value still shows; null when no icon set covers it or its place has no icon.
    /// </summary>
    public (string Set, int Id, bool ShowValue)? IconFor(int row, int column, string text, double? number)
    {
        if (number is not { } value)
        {
            return null;
        }

        foreach (var (ranges, priority, rule) in iconSets.OrderBy(_ => _.Priority))
        {
            if (!Covers(ranges, row, column))
            {
                continue;
            }

            if (Stopped(priority, row, column, text, number))
            {
                return null;
            }

            // The highest threshold the value reaches picks the place; the first always holds
            var place = 0;
            for (var index = 1; index < rule.Thresholds.Count; index++)
            {
                var (threshold, inclusive) = rule.Thresholds[index];
                if (inclusive ? value >= threshold : value > threshold)
                {
                    place = index;
                }
            }

            var (set, id) = rule.Icons[place];
            if (set == "NoIcons")
            {
                return (set, -1, rule.ShowValue);
            }

            return (set, id, rule.ShowValue);
        }

        return null;
    }

    /// <summary>
    /// The sheet's icon sets: Excel 2007's in <c>conditionalFormatting</c> and Excel 2010's, which
    /// alone can give each place an icon of its own set (<c>cfIcon</c>) or none, in the worksheet's
    /// <c>extLst</c>. inventory-list-with-highlighting flags an item to reorder with a red flag on 1
    /// and nothing below it, the value hidden.
    /// </summary>
    void ParseIconSets(S.Worksheet worksheet)
    {
        // Every child but the cells, which hold no rule and are nearly all of the sheet
        var elements = worksheet.ChildElements
            .Where(_ => _ is not S.SheetData)
            .SelectMany(_ => _.Descendants())
            .Where(_ => _.LocalName == "cfRule" && Attribute(_, "type") == "iconSet");
        foreach (var rule in elements)
        {
            var block = rule.Parent;
            var sqref = block?.LocalName == "conditionalFormatting"
                ? Attribute(block, "sqref") ?? block.ChildElements.FirstOrDefault(_ => _.LocalName == "sqref")?.InnerText
                : null;
            var ranges = Ranges(sqref);
            if (ranges.Length == 0 ||
                rule.ChildElements.FirstOrDefault(_ => _.LocalName == "iconSet") is not { } set)
            {
                continue;
            }

            var name = Attribute(set, "iconSet") ?? "3TrafficLights1";
            var numbers = Numbers(worksheet, ranges);
            List<(double, bool)> thresholds = [];
            foreach (var end in set.ChildElements.Where(_ => _.LocalName == "cfvo"))
            {
                var text = Attribute(end, "val") ?? end.ChildElements.FirstOrDefault(_ => _.LocalName == "f")?.InnerText;
                thresholds.Add((Stop(Attribute(end, "type"), text, numbers, ranges) ?? 0, Attribute(end, "gte") != "0"));
            }

            if (thresholds.Count == 0)
            {
                continue;
            }

            var reverse = Attribute(set, "reverse") == "1";
            var custom = set.ChildElements.Where(_ => _.LocalName == "cfIcon").ToArray();
            var icons = Enumerable.Range(0, thresholds.Count)
                .Select(place => custom.Length == thresholds.Count
                    ? (Attribute(custom[place], "iconSet") ?? name, int.TryParse(Attribute(custom[place], "iconId"), out var id) ? id : place)
                    : (name, reverse ? thresholds.Count - 1 - place : place))
                .ToList();
            var priority = int.TryParse(Attribute(rule, "priority"), out var ranked) ? ranked : int.MaxValue;
            iconSets.Add((ranges, priority, new(thresholds, icons, Attribute(set, "showValue") != "0")));
        }
    }

    static string? Attribute(OpenXmlElement element, string name) =>
        element.GetAttributes().FirstOrDefault(_ => _.LocalName == name).Value;

    sealed record IconRule(List<(double Threshold, bool Inclusive)> Thresholds, List<(string Set, int Id)> Icons, bool ShowValue);

    /// <summary>
    /// The overlay for a cell, or null when no rule matches.
    ///
    /// Matching rules are applied lowest priority FIRST so the highest-priority one lands last and
    /// wins per property, which is how Excel resolves overlapping rules — they compose rather than
    /// the first simply taking effect.
    /// </summary>
    public ConditionalOverlay? For(int row, int column, string text, double? number)
    {
        List<Rule> matches = [];
        foreach (var rule in rules)
        {
            if (!Covers(rule.Ranges, row, column) ||
                !Matches(rule, text, number, row, column))
            {
                continue;
            }

            matches.Add(rule);
            if (rule.StopIfTrue)
            {
                break;
            }
        }

        ConditionalOverlay? overlay = null;
        for (var index = matches.Count - 1; index >= 0; index--)
        {
            overlay = Apply(overlay, matches[index], number);
        }

        return overlay;
    }

    ConditionalOverlay Apply(ConditionalOverlay? existing, Rule rule, double? number)
    {
        var result = existing ?? new ConditionalOverlay();

        if (rule.ColorScale is { } scale)
        {
            return result with
            {
                BackgroundColorHex = scale.Resolve(number) ?? result.BackgroundColorHex
            };
        }

        var format = rule.DifferentialFormatId is { } id
            ? stylesheet?.DifferentialFormats?.Elements<S.DifferentialFormat>().ElementAtOrDefault((int) id)
            : null;
        if (format == null)
        {
            return result;
        }

        var fill = format.Fill?.PatternFill;
        var background = Resolve(fill?.BackgroundColor) ?? Resolve(fill?.ForegroundColor);

        return result with
        {
            // A dxf fill states its colour in bgColor, the reverse of a cell style's solid fill —
            // one of the few places SpreadsheetML swaps the two.
            BackgroundColorHex = background ?? result.BackgroundColorHex,
            ColorHex = Resolve(format.Font?.Color) ?? result.ColorHex,
            // A dxf states what it turns OFF as well: <i val="0"/> keeps a cell upright, and was read
            // as italic for being present (inventory-list-with-highlighting's highlight rules)
            Bold = format.Font?.Bold is { } bold ? bold.Val?.Value != false : result.Bold,
            Italic = format.Font?.Italic is { } italic ? italic.Val?.Value != false : result.Italic,
            Strikethrough = format.Font?.Strike is { } strike ? strike.Val?.Value != false : result.Strikethrough
        };
    }

    Rule? Parse(S.ConditionalFormattingRule rule, S.Worksheet worksheet, SheetRange[] ranges)
    {
        var type = rule.Type?.Value is { } value ? ((IEnumValue) value).Value : null;
        if (type == null)
        {
            return null;
        }

        var scale = type == "colorScale" ? ParseColorScale(rule, worksheet, ranges) : null;
        if (type == "colorScale" &&
            scale == null)
        {
            return null;
        }

        return new(
            type,
            rule.Operator?.Value is { } op ? ((IEnumValue) op).Value : null,
            [
                .. rule.Elements<S.Formula>()
                    .Select(_ => _.Text.Trim())
            ],
            rule.FormatId?.Value,
            rule.Priority?.Value ?? int.MaxValue,
            rule.StopIfTrue?.Value == true,
            scale,
            type switch
            {
                "top10" => TopLimit(rule, Numbers(worksheet, ranges)),
                "aboveAverage" => AverageLimit(rule, Numbers(worksheet, ranges)),
                _ => null
            },
            ranges,
            Origin(ranges));
    }

    /// <summary>
    /// A colour scale's stops, each a value worked out over the numbers its ranges hold — <c>min</c>,
    /// <c>max</c>, <c>percent</c> of the way between them, <c>percentile</c> of them, or a stated
    /// <c>num</c> — paired with its colour. Two stops or three: a three-colour scale passes through its
    /// middle colour at its middle stop, where blending the ends alone turned red-yellow-green into a
    /// muddy brown at the midpoint.
    /// </summary>
    ColorScale? ParseColorScale(S.ConditionalFormattingRule rule, S.Worksheet worksheet, SheetRange[] ranges)
    {
        var scale = rule.GetFirstChild<S.ColorScale>();
        if (scale == null)
        {
            return null;
        }

        var colors = scale.Elements<S.Color>().Select(Resolve).ToArray();
        var numbers = Numbers(worksheet, ranges);
        var values = scale.Elements<S.ConditionalFormatValueObject>()
            .Select(_ => Stop(Kind(_), _.Val?.Value, numbers, ranges))
            .ToArray();

        // The least first, whichever order they are stated in: 5 and 1 in black and white draw as 1
        // and 5 do
        Array.Sort(values);

        if (colors.Length >= 2)
        {
            return new(colors, values);
        }

        return null;
    }

    // Excel's PERCENTILE.INC over sorted numbers: interpolated between the two ranks either side.
    static double Percentile(List<double> sorted, double fraction)
    {
        var rank = Math.Clamp(fraction, 0, 1) * (sorted.Count - 1);
        var below = (int) Math.Floor(rank);
        var above = Math.Min(below + 1, sorted.Count - 1);
        return sorted[below] + (sorted[above] - sorted[below]) * (rank - below);
    }

    // A rule's colours resolve as a cell style's do, tint included: to-do-list's colour scale and
    // the dxf fills of several templates name a theme colour lightened by a tint, which was dropped.
    string? Resolve(S.ColorType? color) =>
        CellStyles.Resolve(color, themeColors);

    sealed record Rule(
        string Type,
        string? Operator,
        List<string> Formulas,
        uint? DifferentialFormatId,
        int Priority,
        bool StopIfTrue,
        ColorScale? ColorScale,
        (double Number, bool Above, bool Inclusive)? Limit,
        SheetRange[] Ranges,
        (int Row, int Column) Origin)
    {
        /// <summary>How many cells of the ranges hold each value, for a rule about duplicates, counted once.</summary>
        public Dictionary<(FormulaValueKind Kind, string Value), int>? Counts { get; set; }
    }

    sealed record ColorScale(string?[] Colors, double?[] Values)
    {
        /// <summary>
        /// The colour for a value, interpolated between the two stops either side of it; at or past an
        /// end stop, that stop's colour, the greatest's first where both stand at the value. None where
        /// a stop has no value.
        /// </summary>
        public string? Resolve(double? number)
        {
            var count = Math.Min(Colors.Length, Values.Length);
            if (number is not { } value ||
                count < 2 ||
                Values.Take(count).Any(_ => _ == null))
            {
                return null;
            }

            if (value >= Values[count - 1]!.Value)
            {
                return Colors[count - 1];
            }

            if (value <= Values[0]!.Value)
            {
                return Colors[0];
            }

            var index = 1;
            while (value > Values[index]!.Value)
            {
                index++;
            }

            var low = Values[index - 1]!.Value;
            var high = Values[index]!.Value;
            return Blend(Colors[index - 1], Colors[index], (value - low) / (high - low));
        }

        static string? Blend(string? from, string? to, double fraction)
        {
            if (from is not {Length: 6} || to is not {Length: 6})
            {
                return from ?? to;
            }

            // Excel cuts the change short to a whole step: half way is 7F from 00 to FF and 80 from FF
            // to 00
            int Channel(int offset)
            {
                var start = int.Parse(from.AsSpan(offset, 2), NumberStyles.HexNumber);
                var end = int.Parse(to.AsSpan(offset, 2), NumberStyles.HexNumber);
                return start + (int) ((end - start) * fraction);
            }

            return $"{Channel(0):X2}{Channel(2):X2}{Channel(4):X2}";
        }
    }
}

/// <summary>
/// The partial format a conditional rule contributes. Null members mean "leave the cell's own", which
/// is what makes a <c>dxf</c> differential rather than a replacement.
/// </summary>
readonly record struct ConditionalOverlay
{
    public string? BackgroundColorHex { get; init; }
    public string? ColorHex { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool? Strikethrough { get; init; }
}
