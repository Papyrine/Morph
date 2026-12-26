/// <summary>
/// The numeric half of <see cref="NumberFormat"/>: turning a magnitude and a section body such as
/// <c>_("$"* #,##0.00_)</c> into text.
///
/// The body is read into tokens first (<see cref="NumericCode"/>), because no digit can be produced
/// until the whole code is known: the rounding, the scaling, and whether it is a plain, a scientific
/// (<c>0.00E+00</c>) or a fraction (<c># ?/?</c>) code all come from the code as a whole.
///
/// The subtle part is that integer placeholders are filled from the RIGHT, one digit each, whatever
/// literals stand between them, and the first takes every digit left over. That is what makes
/// <c>###\-####</c> render 5551234 as <c>555-1234</c> rather than dumping every digit at the first
/// placeholder, and it is the same mechanism behind the corpus's phone-number format.
///
/// Every rule here was read off Excel (<c>Range.Text</c>, 16.0 build 20625, 2026-12-24): some 300 codes
/// under up to 220 values each. <c>NumberFormatTests</c> keeps the ones that tell the rules apart.
/// </summary>
static partial class NumberFormat
{
    static string FormatNumber(double magnitude, string body, out bool isZero)
    {
        var code = NumericCode.Read(body);
        if (code.Exponent is { } exponent)
        {
            // A percent sign beside an exponent is only text: 0.0E+0% shows 1.0E+0% for one
            isZero = magnitude == 0;
            return Scientific(Digits.Of(magnitude), code, exponent);
        }

        if (code.Slash >= 0)
        {
            return Fraction(magnitude * Math.Pow(100, code.PercentCount) / Math.Pow(1000, code.ScaleCommas), code, out isZero);
        }

        if (code.IsGeneral)
        {
            // General% shows 5% for five
            isZero = false;
            return Literals(code, General(magnitude));
        }

        // By moving the point, not by multiplying, which would leave digits the number does not have
        var (integer, decimals) = Digits.Of(magnitude)
            .Shifted(2 * code.PercentCount - 3 * code.ScaleCommas)
            .Rounded(code.DecimalPlaces);

        // A code of text alone keeps the sign of a small number too: "low" shows -low for -0.4
        isZero = code.HasPlaceholder &&
                 integer.Length == 0 &&
                 decimals.All(_ => _ == '0');
        return Placed(code, integer, decimals, false, null);
    }

    /// <summary>
    /// Scientific notation. The exponent goes up in steps of as many digits as the code has before its
    /// point, which is what makes <c>##0.0E+0</c> engineering notation; with none there, the mantissa
    /// stays under one (<c>.00E+00</c> shows .12E+04 for 1234).
    /// </summary>
    static string Scientific(Digits digits, NumericCode code, ExponentToken exponentToken)
    {
        var places = code.IntegerPlaces;
        if (digits.IsZero)
        {
            // Every place before the point then shows its zero, # and ? included: 000.0E+0 under ##0.0E+0
            return Placed(code, string.Empty, new('0', code.DecimalPlaces), true, exponentToken.Show(0));
        }

        var step = Math.Max(places, 1);
        var exponent = places == 0
            ? digits.Point
            : (int) Math.Floor((digits.Point - 1) / (double) step) * step;
        var (integer, decimals) = digits.Shifted(-exponent).Rounded(code.DecimalPlaces);

        // Rounded up past its places, as 999.99 is under 0.0E+0: 1.0E+3, not 10.0E+2
        if (integer.Length > places)
        {
            exponent += step;
            (integer, decimals) = digits.Shifted(-exponent).Rounded(code.DecimalPlaces);
        }

        return Placed(code, integer, decimals, false, exponentToken.Show(exponent));
    }

    /// <summary>
    /// The code with its placeholders filled. A placeholder with no digit for it shows a zero for
    /// <c>0</c>, a space for <c>?</c> and nothing for <c>#</c>; the point shows wherever the code has
    /// one, so <c>0.##</c> shows 5. for five.
    /// </summary>
    static string Placed(NumericCode code, string integer, string decimals, bool zeros, string? exponent)
    {
        var shownDecimals = decimals.AsSpan().TrimEnd('0').Length;
        var result = new StringBuilder();
        var position = code.IntegerPlaces;
        var decimalIndex = 0;
        var afterPoint = false;
        foreach (var token in code.Tokens)
        {
            switch (token.Kind)
            {
                case TokenKind.Placeholder when afterPoint:
                    if (decimalIndex < shownDecimals ||
                        token.Symbol == '0')
                    {
                        result.Append(decimals[decimalIndex]);
                    }
                    else if (token.Symbol == '?')
                    {
                        result.Append(' ');
                    }

                    decimalIndex++;
                    break;

                case TokenKind.Placeholder:
                    AppendInteger(result, integer, ref position, code.IntegerPlaces, token.Symbol, code.Grouped, zeros);
                    break;

                case TokenKind.Point:
                    // A code of no places before its point still shows the digits there: 5.0 under .0
                    if (code.IntegerPlaces == 0)
                    {
                        result.Append(integer);
                    }

                    afterPoint = true;
                    result.Append('.');
                    break;

                case TokenKind.Exponent:
                    result.Append(exponent);
                    break;

                default:
                    result.Append(token.Text);
                    break;
            }
        }

        return result.ToString();
    }

    // One placeholder before the point, position counting them from the point: the first takes every
    // digit left over. A separator follows a digit three, six, ... places out, and is a space after a
    // ? with no digit, as wide as the separator would be.
    static void AppendInteger(StringBuilder result, string integer, ref int position, int places, char symbol, bool grouped, bool zeros)
    {
        var first = position == places;
        position--;
        var from = first ? Math.Max(integer.Length - 1, position) : position;
        for (var place = from; place >= position; place--)
        {
            char shown;
            if (place < integer.Length)
            {
                shown = integer[integer.Length - 1 - place];
            }
            else if (zeros || symbol == '0')
            {
                shown = '0';
            }
            else if (symbol == '?')
            {
                shown = ' ';
            }
            else
            {
                continue;
            }

            result.Append(shown);
            if (grouped &&
                place > 0 &&
                place % 3 == 0)
            {
                result.Append(shown == ' ' ? ' ' : ',');
            }
        }
    }

    // A section of text, with General's text where the code says General
    static string Literals(NumericCode code, string general)
    {
        var result = new StringBuilder();
        foreach (var token in code.Tokens)
        {
            switch (token.Kind)
            {
                case TokenKind.General:
                    result.Append(general);
                    break;
                case TokenKind.Point:
                    result.Append('.');
                    break;
                default:
                    result.Append(token.Text);
                    break;
            }
        }

        return result.ToString();
    }

    enum TokenKind
    {
        Literal,

        // A digit written into the code itself, as a fixed denominator's is: the 16 of # ??/16
        Numeral,
        Placeholder,
        Point,
        Slash,
        Exponent,
        General
    }

    /// <summary>One piece of a numeric code: a placeholder's character, or the text of a literal.</summary>
    readonly record struct Token(TokenKind Kind, char Symbol, string? Text);

    /// <summary>The exponent of a scientific code: whether it signs a positive one, and its least digits.</summary>
    readonly record struct ExponentToken(bool Signed, int Places)
    {
        public string Show(int exponent)
        {
            var sign = exponent < 0 ? "-" : Signed ? "+" : string.Empty;
            return "E" + sign + Math.Abs(exponent).ToString(CultureInfo.InvariantCulture).PadLeft(Places, '0');
        }
    }

    /// <summary>What a numeric code demands, gathered before any digit is produced.</summary>
    sealed record NumericCode(List<Token> Tokens)
    {
        public int IntegerPlaces { get; private set; }
        public int DecimalPlaces { get; private set; }
        public int PercentCount { get; private set; }
        public int ScaleCommas { get; private set; }
        public bool Grouped { get; private set; }
        public bool IsGeneral { get; private set; }
        public ExponentToken? Exponent { get; private set; }

        /// <summary>The index of the slash between a numerator and a denominator, or -1.</summary>
        public int Slash { get; private set; } = -1;

        public bool HasPlaceholder => IntegerPlaces + DecimalPlaces > 0;

        public bool IsPercentage =>
            this is {HasPlaceholder: true, PercentCount: 1, ScaleCommas: 0, Exponent: null, Slash: < 0};

        public static NumericCode Read(string body)
        {
            var code = new NumericCode([]);
            var afterPoint = false;
            for (var i = 0; i < body.Length; i++)
            {
                var ch = body[i];
                switch (ch)
                {
                    case '"':
                        var close = body.IndexOf('"', i + 1);
                        if (close < 0)
                        {
                            i = body.Length;
                            break;
                        }

                        code.Literal(body[(i + 1)..close]);
                        i = close;
                        break;

                    case '[':
                        var end = body.IndexOf(']', i);
                        if (end < 0)
                        {
                            i = body.Length;
                            break;
                        }

                        code.Literal(LocaleGroup.Read(body.AsSpan((i + 1)..end)).Symbol);
                        i = end;
                        break;

                    case '\\' when i + 1 < body.Length:
                        code.Literal(body[++i].ToString());
                        break;

                    // "_x" reserves the width of x. A single space is the standard approximation: a
                    // proportional renderer cannot reserve a glyph's exact advance, and dropping it
                    // misaligns accounting columns entirely.
                    case '_' when i + 1 < body.Length:
                        code.Literal(" ");
                        i++;
                        break;

                    // "*x" repeats x to fill the column width, which is not known at format time: the
                    // mark holds its place for the cell to fill (FormatWithFill).
                    case '*' when i + 1 < body.Length:
                        code.Literal(FillMark.ToString());
                        i++;
                        break;

                    case '#' or '0' or '?':
                        code.Tokens.Add(new(TokenKind.Placeholder, ch, null));
                        if (afterPoint)
                        {
                            code.DecimalPlaces++;
                        }
                        else
                        {
                            code.IntegerPlaces++;
                        }

                        break;

                    case '.' when !afterPoint:
                        afterPoint = true;
                        code.Tokens.Add(new(TokenKind.Point, ch, "."));
                        break;

                    // Commas straight after a placeholder group the digits where another placeholder
                    // follows and scale by a thousand each where none does, after the point as before
                    // it: 0.0,,"M" shows 1.2M for 1234567. Any other comma is text.
                    case ',' when i > 0 &&
                                  code.Tokens is [.., {Kind: TokenKind.Placeholder}] &&
                                  body[i - 1] is '#' or '0' or '?':
                        var commas = 1;
                        while (i + commas < body.Length &&
                               body[i + commas] == ',')
                        {
                            commas++;
                        }

                        if (i + commas >= body.Length ||
                            body[i + commas] is not ('#' or '0' or '?'))
                        {
                            code.ScaleCommas += commas;
                        }
                        else if (!afterPoint)
                        {
                            code.Grouped = true;
                        }

                        i += commas - 1;
                        break;

                    case '%':
                        code.PercentCount++;
                        code.Literal("%");
                        break;

                    case 'E' or 'e' when code is {Exponent: null, HasPlaceholder: true} &&
                                         i + 2 < body.Length &&
                                         body[i + 1] is '+' or '-' &&
                                         body[i + 2] is '#' or '0' or '?':
                        var places = 1;
                        while (i + 2 + places < body.Length &&
                               body[i + 2 + places] is '#' or '0' or '?')
                        {
                            places++;
                        }

                        code.Exponent = new(body[i + 1] == '+', places);
                        code.Tokens.Add(new(TokenKind.Exponent, ch, null));
                        i += 1 + places;
                        break;

                    case 'G' or 'g' when IsGeneralAt(body, i):
                        code.IsGeneral = true;
                        code.Tokens.Add(new(TokenKind.General, ch, null));
                        i += generalName.Length - 1;
                        break;

                    case '/':
                        code.Tokens.Add(new(TokenKind.Slash, ch, "/"));
                        break;

                    case >= '1' and <= '9':
                        code.Tokens.Add(new(TokenKind.Numeral, ch, ch.ToString()));
                        break;

                    default:
                        code.Literal(ch.ToString());
                        break;
                }
            }

            code.Slash = code.FractionSlash();
            return code;
        }

        void Literal(string text)
        {
            if (text.Length > 0)
            {
                Tokens.Add(new(TokenKind.Literal, default, text));
            }
        }

        // The slash a placeholder stands before and a placeholder or a number after, text aside
        int FractionSlash()
        {
            for (var index = 1; index < Tokens.Count - 1; index++)
            {
                if (Tokens[index].Kind == TokenKind.Slash &&
                    Before(index) >= 0 &&
                    After(index) >= 0)
                {
                    return index;
                }
            }

            return -1;
        }

        /// <summary>The last token of the numerator before the slash, or -1.</summary>
        public int Before(int slash)
        {
            var index = slash - 1;
            while (index >= 0 &&
                   Tokens[index].Kind == TokenKind.Literal)
            {
                index--;
            }

            return index >= 0 && Tokens[index].Kind == TokenKind.Placeholder ? index : -1;
        }

        /// <summary>The first token of the denominator after the slash, or -1.</summary>
        public int After(int slash)
        {
            var index = slash + 1;
            while (index < Tokens.Count &&
                   Tokens[index].Kind == TokenKind.Literal)
            {
                index++;
            }

            return index < Tokens.Count && Tokens[index].Kind is TokenKind.Placeholder or TokenKind.Numeral ? index : -1;
        }
    }

    /// <summary>
    /// A magnitude as Excel reads it to show it: its first fifteen significant digits and where the
    /// point stands among them, <c>0.Significant × 10^Point</c>. 750 * 1.0875 is the double
    /// 815.6249999999999, which reads as 815.625 and so shows as $815.63, and 1E+25 is a one and
    /// twenty-five zeros where the double is 10000000000000000905969664.
    /// </summary>
    readonly record struct Digits(string Significant, int Point)
    {
        public bool IsZero => Significant.Length == 0;

        public static Digits Of(double magnitude)
        {
            if (magnitude == 0)
            {
                return new(string.Empty, 0);
            }

            // d.ddddddddddddddE+ddd
            var text = magnitude.ToString("E14", CultureInfo.InvariantCulture);
            var exponent = int.Parse(text.AsSpan(17), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            return new((text[..1] + text[2..16]).TrimEnd('0'), exponent + 1);
        }

        /// <summary>The number times ten to the <paramref name="places"/>.</summary>
        public Digits Shifted(int places) =>
            this with
            {
                Point = Point + places
            };

        /// <summary>
        /// The digits before the point, none for a number under one, and exactly
        /// <paramref name="places"/> after it, rounded half away from zero as Excel rounds.
        /// </summary>
        public (string Integer, string Decimals) Rounded(int places)
        {
            var kept = Point + places;
            var significant = Significant;
            var point = Point;
            if (kept < 0)
            {
                significant = string.Empty;
            }
            else if (kept < significant.Length)
            {
                var up = significant[kept] >= '5';
                significant = significant[..kept];
                if (up)
                {
                    significant = Increment(significant, out var carried);
                    if (carried)
                    {
                        point++;
                    }
                }
            }

            if (significant.Length == 0)
            {
                return (string.Empty, new('0', places));
            }

            if (point <= 0)
            {
                return (string.Empty, (new string('0', -point) + significant).PadRight(places, '0'));
            }

            if (point >= significant.Length)
            {
                return (significant.PadRight(point, '0'), new('0', places));
            }

            return (significant[..point], significant[point..].PadRight(places, '0'));
        }

        // One more in the last place; carried when that makes a place in front, 999 becoming 1000
        static string Increment(string digits, out bool carried)
        {
            var nines = digits.Length - digits.AsSpan().TrimEnd('9').Length;
            carried = nines == digits.Length;
            if (carried)
            {
                return "1" + new string('0', nines);
            }

            var last = digits.Length - nines - 1;
            return digits[..last] + (char) (digits[last] + 1) + new string('0', nines);
        }
    }
}
