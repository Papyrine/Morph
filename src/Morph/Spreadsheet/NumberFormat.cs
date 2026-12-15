/// <summary>
/// Formats a cell value the way Excel would, from an ECMA-376 §18.8.30 format code.
///
/// A spreadsheet stores numbers, not the text a reader sees: <c>44927</c> renders as
/// <c>1/1/2023</c>, <c>-1234.5</c> as <c>$(1,234.50)</c> in red, and the same serial can be a date,
/// a currency or a phone number depending only on the code attached to it. Nothing else in Morph
/// needs this, because no other input format separates value from presentation this way.
///
/// A code is up to four sections separated by <c>;</c> — positive, negative, zero, text — and each
/// may carry a bracketed condition (<c>[&lt;=9999999]</c>) or colour (<c>[Red]</c>). Section choice
/// is the first thing resolved, because it decides whether the value is even shown as a number.
/// </summary>
static partial class NumberFormat
{
    /// <summary>
    /// Where a <c>*x</c> fill stands in a <see cref="FormatWithFill"/> result: the gap that grows to
    /// fill the cell, which only the cell's width decides. A private-use character, so no font draws it.
    /// </summary>
    public const char FillMark = '\uE000';

    /// <summary>
    /// The whole of a <see cref="FormatWithFill"/> result for a date Excel cannot show: the cell is
    /// filled with <c>#</c>, as many as its width holds, so only the cell can say how many.
    /// </summary>
    public const string HashFill = "\uE001";

    /// <summary>
    /// The <c>#</c> run <see cref="Format"/> gives for <see cref="HashFill"/>, where there is no cell
    /// to fill: the run a column of the default width holds.
    /// </summary>
    public const string DefaultHashes = "########";

    /// <summary>
    /// Formats <paramref name="value"/>, or returns text unchanged when the cell holds a string. A
    /// date code reads the value as a serial of <paramref name="dateSystem"/>, the workbook's.
    /// </summary>
    public static FormattedValue Format(double value, string? formatCode, DateSystem dateSystem)
    {
        var formatted = FormatWithFill(value, formatCode, dateSystem);
        if (formatted.Text == HashFill)
        {
            return formatted with
            {
                Text = DefaultHashes
            };
        }

        if (formatted.Text.Contains(FillMark))
        {
            return formatted with
            {
                Text = formatted.Text.Replace(FillMark.ToString(), string.Empty, StringComparison.Ordinal)
            };
        }

        return formatted;
    }

    /// <summary>
    /// As <see cref="Format"/>, keeping a <see cref="FillMark"/> where the code repeats a character to
    /// fill the cell: the accounting formats' <c>_($* #,##0.00_)</c> set the dollar sign against the
    /// cell's left edge and the number against its right.
    /// </summary>
    public static FormattedValue FormatWithFill(double value, string? formatCode, DateSystem dateSystem) =>
        FormatCore(value, string.IsNullOrEmpty(formatCode) ? "General" : formatCode, dateSystem);

    /// <summary>Formats a text cell: only the fourth section, if present, applies.</summary>
    public static FormattedValue FormatText(string text, string? formatCode)
    {
        if (string.IsNullOrEmpty(formatCode))
        {
            return new(text, null);
        }

        var sections = Split(formatCode);
        if (sections.Count < 4)
        {
            return new(text, null);
        }

        var section = sections[3];
        return new(ApplyTextSection(section.Body, text), section.ColorHex);
    }

    static FormattedValue FormatCore(double value, string formatCode, DateSystem dateSystem)
    {
        var sections = Split(formatCode);
        var (section, negated) = Select(sections, value);
        if (section == null)
        {
            return new(General(value), null);
        }

        var body = section.Value.Body;
        if (body.Length == 0)
        {
            // An empty section is Excel's way of hiding a value — "0.00;;" shows nothing for zero.
            return new(string.Empty, section.Value.ColorHex);
        }

        if (IsGeneral(body))
        {
            return new(General(negated ? Math.Abs(value) : value), section.Value.ColorHex);
        }

        // A negative date or time cannot be shown in the 1900 system whichever section takes it: Excel
        // fills the cell with # under yyyy-mm-dd;yyyy-mm-dd and h:mm;-h:mm alike, where a negative
        // section of text alone (yyyy-mm-dd;"neg") is only text, and shows
        var isDateTime = IsDateTime(body);
        if (isDateTime &&
            value < 0 &&
            dateSystem == DateSystem.From1900)
        {
            return new(HashFill, section.Value.ColorHex);
        }

        var magnitude = negated ? Math.Abs(value) : value;
        var text = isDateTime ? FormatDateTime(magnitude, body, dateSystem) : FormatNumber(magnitude, body);
        return new(text, section.Value.ColorHex);
    }

    /// <summary>
    /// Picks the section for a value. Without conditions the order is positive / negative / zero,
    /// and a negative rendered by the SECOND section has its sign consumed by that section (the code
    /// supplies its own minus or parentheses) — hence the <c>negated</c> flag. With explicit
    /// conditions the sections are tested in order and the last acts as the else branch.
    /// </summary>
    static (Section? Section, bool Negated) Select(IReadOnlyList<Section> sections, double value)
    {
        if (sections.Count == 0)
        {
            return (null, false);
        }

        if (sections.Any(_ => _.Condition != null))
        {
            foreach (var candidate in sections)
            {
                if (candidate.Condition == null)
                {
                    // The first unconditional section is the else branch.
                    return (candidate, value < 0 &&
                                       sections.Count > 1);
                }

                if (candidate.Condition.Value.Matches(value))
                {
                    return (candidate, false);
                }
            }

            return (sections[^1], false);
        }

        if (value < 0 &&
            sections.Count > 1)
        {
            return (sections[1], true);
        }

        if (value == 0 &&
            sections.Count > 2)
        {
            return (sections[2], false);
        }

        return (sections[0], false);
    }

    /// <summary>
    /// Splits a code into sections on unquoted semicolons, lifting each section's leading
    /// <c>[condition]</c> and <c>[Color]</c> brackets out of the body.
    /// </summary>
    static List<Section> Split(string formatCode)
    {
        var sections = new List<Section>();
        var current = new StringBuilder();
        var quoted = false;

        for (var i = 0; i < formatCode.Length; i++)
        {
            var ch = formatCode[i];
            if (ch == '"')
            {
                quoted = !quoted;
                current.Append(ch);
                continue;
            }

            if (ch == '\\' &&
                i + 1 < formatCode.Length)
            {
                current.Append(ch).Append(formatCode[++i]);
                continue;
            }

            if (ch == ';' &&
                !quoted)
            {
                sections.Add(Section.Parse(current.ToString()));
                current.Clear();
                continue;
            }

            current.Append(ch);
        }

        sections.Add(Section.Parse(current.ToString()));
        return sections;
    }

    static bool IsGeneral(string body) =>
        body.AsSpan().Trim().Equals("General", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Whether a section is a date/time code rather than a numeric one.
    ///
    /// Any unquoted date token settles it, <c>m</c> included: a numeric code is built from
    /// <c>#</c>, <c>0</c>, <c>?</c>, <c>.</c>, <c>,</c>, <c>%</c> and <c>E</c>, so a bare letter
    /// cannot appear in one. Everything a numeric code could legitimately contain — quoted literals,
    /// escapes, width and fill markers, and bracketed colour/condition/locale groups — is skipped
    /// before the test, which is what keeps <c>[$$-409]#,##0.00</c> numeric despite its letters.
    /// </summary>
    static bool IsDateTime(string body)
    {
        for (var i = 0; i < body.Length; i++)
        {
            var ch = body[i];

            if (ch == '"')
            {
                var quote = body.IndexOf('"', i + 1);
                i = quote < 0 ? body.Length : quote;
                continue;
            }

            if (ch is
                    '\\' or
                    '_' or
                    '*' &&
                i + 1 < body.Length)
            {
                i++;
                continue;
            }

            if (ch == '[')
            {
                var close = body.IndexOf(']', i);
                if (close < 0)
                {
                    break;
                }

                // An elapsed-time bracket is the one bracket group that IS a date token.
                var inner = body[(i + 1)..close];
                if (inner.Length > 0 &&
                    inner.All(_ => _ is 'h' or 'm' or 's' or 'H' or 'M' or 'S'))
                {
                    return true;
                }

                i = close;
                continue;
            }

            if (char.ToLowerInvariant(ch) is 'y' or 'm' or 'd' or 'h' or 's')
            {
                return true;
            }
        }

        return false;
    }

    // The characters General shows a number in, its minus sign aside, however wide the cell.
    const int generalWidth = 11;

    /// <summary>
    /// Excel's General: at most eleven characters, a minus sign aside, in fixed notation rounded to the
    /// decimals that leaves room for, or in scientific notation where that shows more of the number.
    /// Probed 2026-12-04 over COM (<c>Range.Text</c>, a column 60 characters wide): 99999999999 is
    /// itself and 999999999999 1E+12, 123456.789012345 is 123456.789, 0.000012345 stays fixed and
    /// 0.0000001234 is 1.234E-07, which fixed notation would cut to 0.000000123.
    /// </summary>
    static string General(double value)
    {
        if (value == 0)
        {
            return "0";
        }

        var sign = value < 0 ? "-" : string.Empty;
        var magnitude = Math.Abs(value);
        var scientific = GeneralScientific(magnitude);
        if (GeneralFixed(magnitude) is { } fixedText &&
            SignificantDigits(fixedText) >= SignificantDigits(scientific))
        {
            return sign + fixedText;
        }

        return sign + scientific;
    }

    // Fixed notation in General's eleven characters, the trailing zeros trimmed; null where the whole
    // number, rounded, is wider than that.
    static string? GeneralFixed(double magnitude)
    {
        var integerDigits = Math.Floor(magnitude).ToString("F0", CultureInfo.InvariantCulture).Length;
        if (integerDigits > generalWidth)
        {
            return null;
        }

        var decimals = Math.Max(0, generalWidth - integerDigits - 1);
        var text = magnitude.ToString("F" + decimals, CultureInfo.InvariantCulture);
        if (text.Contains('.'))
        {
            text = text.TrimEnd('0').TrimEnd('.');
        }

        // 99999999999.9 rounds to twelve digits
        if (text.Length > generalWidth)
        {
            return null;
        }

        return text;
    }

    // Scientific notation in General's eleven characters: 1.23457E+20, 1.5E-100.
    static string GeneralScientific(double magnitude)
    {
        for (var places = 5; places > 0; places--)
        {
            var text = Scientific(magnitude, places);
            if (text.Length <= generalWidth)
            {
                return text;
            }
        }

        return Scientific(magnitude, 0);
    }

    // The significant digits a General text shows: 0.000000123 three, 1.234E-07 four.
    public static int SignificantDigits(string text)
    {
        var exponent = text.IndexOf('E');
        if (exponent >= 0)
        {
            text = text[..exponent];
        }

        return text
            .Where(char.IsAsciiDigit)
            .SkipWhile(_ => _ == '0')
            .Count();
    }

    /// <summary>
    /// The shorter forms Excel tries, in order, for a General number too wide for its cell, before it
    /// fills the cell with <c>#</c>. Probed 2026-12-03 over COM (<c>Range.Text</c>, nine widths): it
    /// drops decimals first (1234.56789 is 1234.568, 1234.6, then 1235), then turns to scientific
    /// notation with fewer digits (12345678 is 1.2E+07, then 1E+07). A number already scientific drops
    /// its mantissa's decimals, and a small one ends as 0 (0.000012345 is 1.2E-05, 1E-05, then 0)
    /// where a large one ends as <c>#</c>.
    /// </summary>
    public static IEnumerable<string> GeneralShortenings(double value)
    {
        var general = General(value);
        var exponent = general.IndexOf('E');
        if (exponent < 0)
        {
            for (var places = Decimals(general) - 1; places >= 0; places--)
            {
                yield return Rounded(value, places);
            }

            for (var places = 5; places >= 0; places--)
            {
                yield return Scientific(value, places);
            }

            yield break;
        }

        for (var places = Decimals(general[..exponent]) - 1; places >= 0; places--)
        {
            yield return Scientific(value, places);
        }

        if (general[exponent + 1] == '-')
        {
            yield return "0";
        }
    }

    static int Decimals(string text)
    {
        var point = text.IndexOf('.');
        if (point < 0)
        {
            return 0;
        }

        return text.Length - point - 1;
    }

    // General rounded to so many decimals, the trailing zeros trimmed: 99999.9999 to 3 is 100000.
    static string Rounded(double value, int places)
    {
        var rounded = Math.Round(value, places, MidpointRounding.AwayFromZero);
        if (rounded == 0)
        {
            return "0";
        }

        var text = rounded.ToString("F" + places, CultureInfo.InvariantCulture);
        if (text.Contains('.'))
        {
            text = text.TrimEnd('0').TrimEnd('.');
        }

        return text;
    }

    // Scientific with at most so many decimals in the mantissa, the trailing zeros trimmed: 1.2E+07.
    static string Scientific(double value, int places)
    {
        var numericFormat = places == 0 ? "0E+00" : "0." + new string('#', places) + "E+00";
        return value.ToString(numericFormat, CultureInfo.InvariantCulture);
    }

    static string ApplyTextSection(string body, string text)
    {
        var result = new StringBuilder();
        for (var i = 0; i < body.Length; i++)
        {
            var ch = body[i];
            switch (ch)
            {
                case '@':
                    result.Append(text);
                    break;
                case '"':
                    var close = body.IndexOf('"', i + 1);
                    if (close < 0)
                    {
                        return result.ToString();
                    }

                    result.Append(body.AsSpan((i + 1)..close));
                    i = close;
                    break;
                case '\\' when i + 1 < body.Length:
                    result.Append(body[++i]);
                    break;
                case '_' when i + 1 < body.Length:
                    result.Append(' ');
                    i++;
                    break;
                case '*' when i + 1 < body.Length:
                    result.Append(FillMark);
                    i++;
                    break;
                case '[':
                    var end = body.IndexOf(']', i);
                    i = end < 0 ? body.Length : end;
                    break;
                default:
                    result.Append(ch);
                    break;
            }
        }

        return result.ToString();
    }

    [GeneratedRegex(@"^\[(?<op><=|>=|<>|<|>|=)(?<value>-?[0-9.]+)\]", RegexOptions.ExplicitCapture)]
    private static partial Regex ConditionPattern { get; }

    [GeneratedRegex("^\\[(?<name>Red|Black|White|Blue|Green|Magenta|Yellow|Cyan|Color\\s*\\d+)\\]", RegexOptions.IgnoreCase | RegexOptions.ExplicitCapture)]
    private static partial Regex ColorPattern { get; }

    readonly record struct Condition(string Operator, double Value)
    {
        public bool Matches(double candidate) =>
            Operator switch
            {
                "<" => candidate < Value,
                "<=" => candidate <= Value,
                ">" => candidate > Value,
                ">=" => candidate >= Value,
                "<>" => Math.Abs(candidate - Value) > double.Epsilon,
                _ => Math.Abs(candidate - Value) <= double.Epsilon
            };
    }

    readonly record struct Section(string Body, string? ColorHex, Condition? Condition)
    {
        /// <summary>
        /// Lifts the leading bracket groups off a section. Only colour and condition are consumed —
        /// a locale group such as <c>[$$-409]</c> stays in the body, because it carries the currency
        /// symbol that has to be emitted.
        /// </summary>
        public static Section Parse(string raw)
        {
            string? color = null;
            Condition? condition = null;
            var body = raw;

            while (body.StartsWith('['))
            {
                var colorMatch = ColorPattern.Match(body);
                if (colorMatch.Success)
                {
                    color ??= ResolveColor(colorMatch.Groups["name"].Value);
                    body = body[colorMatch.Length..];
                    continue;
                }

                var conditionMatch = ConditionPattern.Match(body);
                if (conditionMatch.Success)
                {
                    condition ??= new(
                        conditionMatch.Groups["op"].Value,
                        double.Parse(conditionMatch.Groups["value"].Value, CultureInfo.InvariantCulture));
                    body = body[conditionMatch.Length..];
                    continue;
                }

                break;
            }

            return new(body, color, condition);
        }

        static string? ResolveColor(string name) =>
            name.ToLowerInvariant() switch
            {
                "red" => "FF0000",
                "black" => "000000",
                "white" => "FFFFFF",
                "blue" => "0000FF",
                "green" => "00B050",
                "magenta" => "FF00FF",
                "yellow" => "FFFF00",
                "cyan" => "00FFFF",
                _ => null
            };
    }
}

/// <summary>
/// A formatted cell value and the colour its format code asked for, which is a presentation choice
/// the code makes rather than anything the cell's own style declares — <c>[Red]</c> on the negative
/// section is how a spreadsheet shows losses in red.
/// </summary>
readonly record struct FormattedValue(string Text, string? ColorHex);
