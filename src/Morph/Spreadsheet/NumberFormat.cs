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

    /// <summary>Formats a text cell, by the code's text section if it has one.</summary>
    public static FormattedValue FormatText(string text, string? formatCode)
    {
        if (string.IsNullOrEmpty(formatCode))
        {
            return new(text, null);
        }

        var sections = Split(formatCode);
        if (TextSection(sections) is { } section)
        {
            return new(ApplyTextSection(section.Body, text), section.ColorHex);
        }

        return new(text, null);
    }

    /// <summary>
    /// The section a text goes through: the fourth, or a code's last where that holds the <c>@</c>
    /// a text stands in for, however few they are — <c>"a"@"b"</c> shows aabcb for abc, and
    /// <c>0;@" x"</c> has the one section for numbers.
    /// </summary>
    static Section? TextSection(List<Section> sections)
    {
        if (sections.Count > 3)
        {
            return sections[3];
        }

        if (HoldsText(sections[^1].Body))
        {
            return sections[^1];
        }

        return null;
    }

    static FormattedValue FormatCore(double value, string formatCode, DateSystem dateSystem)
    {
        if (!double.IsFinite(value))
        {
            return new(General(value), null);
        }

        var sections = Split(formatCode);
        var (chosen, signed) = Select(sections, value);
        if (chosen is not { } section)
        {
            // No section takes the value: General where the code is that one section, [>5]"a"0, and
            // else the cell is filled with #, as for a date Excel cannot show
            return new(sections.Count == 1 ? General(value) : HashFill, null);
        }

        var body = section.Body;
        if (body.Length == 0)
        {
            // An empty section is Excel's way of hiding a value — "0.00;;" shows nothing for zero.
            return new(string.Empty, section.ColorHex);
        }

        // A section for text shows a number as General does, whatever else it holds: 5 is 5 under
        // "a"@"b". Built-in format 49, the Text format, is a bare @
        var shown = signed ? value : Math.Abs(value);
        if (IsGeneral(body) ||
            HoldsText(body))
        {
            return new(General(shown), section.ColorHex);
        }

        if (IsDateTime(body))
        {
            // A negative date or time cannot be shown in the 1900 system whichever section takes it: Excel
            // fills the cell with # under yyyy-mm-dd;yyyy-mm-dd and h:mm;-h:mm alike, where a negative
            // section of text alone (yyyy-mm-dd;"neg") is only text, and shows
            if (value < 0 &&
                dateSystem == DateSystem.From1900)
            {
                return new(HashFill, section.ColorHex);
            }

            return new(FormatDateTime(shown, body, dateSystem), section.ColorHex);
        }

        // The sign goes in front of everything the code emitted, a leading currency symbol and a sign
        // of the code's own included: -1234.5 through "$"#,##0.00 is -$1,234.50, and -5 through -0 is
        // --5. A number that rounds to nothing has none: -0.4 is 0 under 0.
        var text = FormatNumber(Math.Abs(value), body, out var isZero);
        return new(signed && value < 0 && !isZero ? "-" + text : text, section.ColorHex);
    }

    /// <summary>
    /// Picks the section for a value, and whether it shows the value's own minus sign. The first
    /// section is for positive numbers and the second for negative ones, with zero in the third, or in
    /// the first where there are only two; a condition of its own (<c>[&gt;100]</c>) takes the place of a
    /// section's, tried in order, and what neither takes is the third's. No section at all where there
    /// are too few: <c>"a"0;[&gt;5]"b"0</c> has none for zero.
    ///
    /// A section that takes negative numbers alone shows no sign, since the code supplies its own minus
    /// or parentheses; one that takes others too shows it. <c>[&lt;0]0;0</c> shows 5 for -5 and
    /// <c>[&gt;100]0.0;0</c> shows -5.
    /// </summary>
    static (Section? Section, bool Signed) Select(List<Section> sections, double value)
    {
        // The section for text takes no number, unless it is all there is
        var count = Math.Min(sections.Count, 3);
        if (sections.Count is 2 or 3 &&
            TextSection(sections) != null)
        {
            count--;
        }

        var first = sections[0].Condition;
        if (count == 1)
        {
            if (first == null ||
                first.Value.Matches(value))
            {
                return (sections[0], first is not {TakesOnlyNegatives: true});
            }

            return (null, false);
        }

        var second = sections[1].Condition;
        first ??= new(count == 2 && second == null ? ">=" : ">", 0);
        if (first.Value.Matches(value))
        {
            return (sections[0], !first.Value.TakesOnlyNegatives);
        }

        if (count == 2 &&
            second == null)
        {
            return (sections[1], !first.Value.LeavesOnlyNegatives);
        }

        second ??= new("<", 0);
        if (second.Value.Matches(value))
        {
            return (sections[1], !second.Value.TakesOnlyNegatives);
        }

        return (count == 3 ? sections[2] : null, true);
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

    const string generalName = "General";

    static bool IsGeneral(string body) =>
        body.Equals(generalName, StringComparison.OrdinalIgnoreCase);

    static bool IsGeneralAt(string body, int index) =>
        string.Compare(body, index, generalName, 0, generalName.Length, StringComparison.OrdinalIgnoreCase) == 0;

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
        var era = false;
        foreach (var (ch, index) in Bare(body))
        {
            // An elapsed-time bracket is the one bracket group that IS a date token.
            if (ch == '[')
            {
                if (IsElapsed(body.AsSpan((index + 1)..body.IndexOf(']', index))))
                {
                    return true;
                }

                continue;
            }

            if (IsGeneralAt(body, index) ||
                ch is '#' or '0' or '?')
            {
                return false;
            }

            var token = char.ToLowerInvariant(ch);
            if (token is 'y' or 'm' or 'd' or 'h' or 's')
            {
                return true;
            }

            // The year by its era (e), the Buddhist year (b), an era's name (g), and the half of the
            // day alone (A/P): date tokens where the code holds no placeholder, as E+ then is not one
            era |= token is 'e' or 'b' or 'g' ||
                   token == 'a' && index + 2 < body.Length && body[index + 1] == '/';
        }

        return era;
    }

    /// <summary>
    /// Whether a code shows a number by its digits, in any of its sections: <c>0.00</c>, <c># ?/?</c>, <c>0%</c>, but not
    /// General, a date or a time. Excel reads <c>1/2</c> typed in such a cell as a half.
    /// </summary>
    public static bool HasDigits(string formatCode) =>
        Split(formatCode).Any(_ => !IsDateTime(_.Body) && Bare(_.Body).Any(bare => bare.Character is '0' or '#' or '?'));

    /// <summary>
    /// What a code shows, as Excel divides them where it settles whether a cell's format gives way to that of what is
    /// typed in it (<c>WorkbookEditor.StyleBook.GivesWay</c>).
    /// </summary>
    public static NumberFormatKind Kind(string formatCode)
    {
        var body = Split(formatCode)[0].Body;
        if (IsDateTime(body))
        {
            using var tokens = DateTokens(body).GetEnumerator();
            if (!tokens.MoveNext())
            {
                return NumberFormatKind.Other;
            }

            return tokens.Current ? NumberFormatKind.Date : NumberFormatKind.Time;
        }

        var bare = Bare(body).ToList();
        if (!bare.Exists(_ => _.Character is '0' or '#' or '?') ||
            HasCurrency(body) ||
            HasFill(body))
        {
            return NumberFormatKind.Other;
        }

        foreach (var (ch, _) in bare)
        {
            switch (ch)
            {
                case '%':
                    return NumberFormatKind.Percent;
                case 'E' or 'e':
                    return NumberFormatKind.Scientific;
                case '/':
                    return NumberFormatKind.Fraction;
            }
        }

        return NumberFormatKind.Number;
    }

    /// <summary>
    /// Whether a code shows percentages, so that <c>5</c> typed in its cell is 5% and 0.25 there is edited as 25%: one of
    /// its sections multiplies by a hundred, and does nothing else to the number. <c>0.0 %</c> and <c>0;0%</c> do, but not
    /// <c>0\%</c>, whose sign is text, nor <c>$0%</c>, <c># ?/?%</c>, <c>0.0E+0%</c>, <c>0,%</c> or <c>0%%</c>.
    /// </summary>
    public static bool IsPercentage(string formatCode) =>
        formatCode.Contains('%') &&
        Split(formatCode).Any(_ => !IsDateTime(_.Body) && !HasCurrency(_.Body) && NumericCode.Read(_.Body).IsPercentage);

    // Whether a section shows an amount of money, by a dollar sign or a bracket group's symbol. Any other sign is text.
    static bool HasCurrency(string body) =>
        body.Contains("\"$\"", StringComparison.Ordinal) ||
        Bare(body).Any(_ => _.Character == '$' || (_.Character == '[' && HasSymbol(body, _.Index)));

    // Whether a bracket group gives a currency's symbol, as [$€-2] does and [$-409] does not.
    static bool HasSymbol(string body, int index) =>
        LocaleGroup.Read(body.AsSpan((index + 1)..body.IndexOf(']', index))) is {Symbol.Length: > 0};

    // Whether a section fills its cell's width with a character, as an accountant's does between a sign and its number.
    static bool HasFill(string body)
    {
        var quoted = false;
        for (var i = 0; i < body.Length; i++)
        {
            switch (body[i])
            {
                case '"':
                    quoted = !quoted;
                    break;
                case '\\' or '_' when !quoted:
                    i++;
                    break;
                case '*' when !quoted:
                    return true;
            }
        }

        return false;
    }

    /// <summary>Whether a bracket group is a total of hours, minutes or seconds: <c>[h]</c>, <c>[mm]</c>.</summary>
    static bool IsElapsed(CharSpan inner) =>
        inner is [var first, ..] &&
        char.ToLowerInvariant(first) is var unit and ('h' or 'm' or 's') &&
        inner.IndexOfAnyExcept(unit, char.ToUpperInvariant(first)) < 0;

    /// <summary>Whether a section holds the <c>@</c> a cell's text stands in for.</summary>
    static bool HoldsText(string body) =>
        Bare(body).Any(_ => _.Character == '@');

    /// <summary>
    /// A code's characters that mean something there, with where each stands: all but its quoted and
    /// escaped text and what a <c>_</c> or a <c>*</c> takes. A bracket group is its opening bracket.
    /// </summary>
    static IEnumerable<(char Character, int Index)> Bare(string body)
    {
        for (var i = 0; i < body.Length; i++)
        {
            var ch = body[i];
            switch (ch)
            {
                case '"':
                    var quote = body.IndexOf('"', i + 1);
                    i = quote < 0 ? body.Length : quote;
                    break;

                case '\\' or '_' or '*' when i + 1 < body.Length:
                    i++;
                    break;

                case '[':
                    var close = body.IndexOf(']', i);
                    if (close < 0)
                    {
                        yield break;
                    }

                    yield return (ch, i);
                    i = close;
                    break;

                default:
                    yield return (ch, i);
                    break;
            }
        }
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
        /// <summary>Whether no number but a negative one meets it.</summary>
        public bool TakesOnlyNegatives =>
            Operator switch
            {
                "<" => Value <= 0,
                "<=" or "=" => Value < 0,
                _ => false
            };

        /// <summary>Whether every number but negative ones meets it.</summary>
        public bool LeavesOnlyNegatives =>
            Operator switch
            {
                ">=" => Value <= 0,
                ">" or "<>" => Value < 0,
                _ => false
            };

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
        /// symbol that has to be emitted. One may stand before the others: <c>[$-409][Red]d mmm</c>.
        /// </summary>
        public static Section Parse(string raw)
        {
            string? color = null;
            Condition? condition = null;
            var body = raw;
            var locale = string.Empty;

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

                if (body.StartsWith("[$", StringComparison.Ordinal) &&
                    body.IndexOf(']') is var close and > 0)
                {
                    locale += body[..(close + 1)];
                    body = body[(close + 1)..];
                    continue;
                }

                break;
            }

            return new(locale + body, color, condition);
        }

        // As Excel saves them in a web page (2026-12-24): [Green] is 00FF00, and [Color1] to [Color56]
        // are the palette's own, [Color10] 008000 and [Color43] 99CC00
        static string? ResolveColor(string name) =>
            name.ToLowerInvariant() switch
            {
                "red" => "FF0000",
                "black" => "000000",
                "white" => "FFFFFF",
                "blue" => "0000FF",
                "green" => "00FF00",
                "magenta" => "FF00FF",
                "yellow" => "FFFF00",
                "cyan" => "00FFFF",
                var numbered when uint.TryParse(numbered.AsSpan("color".Length), out var number) && number > 0 =>
                    IndexedPalette.Resolve(number + 7),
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
