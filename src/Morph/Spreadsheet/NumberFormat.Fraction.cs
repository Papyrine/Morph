/// <summary>
/// The fraction half of <see cref="NumberFormat"/>'s numeric codes: <c># ?/?</c>, <c># ??/16</c>,
/// <c>?/?</c>. A code with a whole number before its numerator shows a mixed fraction, one without an
/// improper one: 1.5 is 1 1/2 under <c># ?/?</c> and 3/2 under <c>?/?</c>.
/// </summary>
static partial class NumberFormat
{
    static string Fraction(double magnitude, NumericCode code, out bool isZero)
    {
        var tokens = code.Tokens;

        // The numerator is the run of placeholders up to the slash; what stands before it is the whole
        var numeratorEnd = code.Before(code.Slash);
        var numeratorStart = numeratorEnd;
        while (numeratorStart > 0 &&
               tokens[numeratorStart - 1].Kind == TokenKind.Placeholder)
        {
            numeratorStart--;
        }

        var denominatorStart = code.After(code.Slash);
        var denominatorEnd = denominatorStart;
        while (denominatorEnd + 1 < tokens.Count &&
               tokens[denominatorEnd + 1].Kind is TokenKind.Placeholder or TokenKind.Numeral)
        {
            denominatorEnd++;
        }

        var numeratorPlaces = tokens[numeratorStart..(numeratorEnd + 1)];
        var denominatorPlaces = tokens[denominatorStart..(denominatorEnd + 1)];
        var wholePlaces = tokens[..numeratorStart].Count(_ => _.Kind == TokenKind.Placeholder);

        var mixed = wholePlaces > 0;
        var whole = mixed ? Math.Floor(magnitude) : 0;
        var (numerator, denominator) = Ratio(magnitude - whole, denominatorPlaces);
        if (mixed &&
            numerator >= denominator)
        {
            whole++;
            numerator = 0;
        }

        isZero = !mixed && numerator == 0;

        // A mixed fraction of nothing is left out, unless the code asks for its zero (0 0/0), and the
        // room its ? places take is kept: 5 under # ?/? is "5" and four spaces
        var spaced = numeratorPlaces.Any(_ => _.Symbol == '?');
        var hidden = mixed &&
                     numerator == 0 &&
                     numeratorPlaces.All(_ => _.Symbol != '0');

        // A whole of nothing shows no digit but a 0 place's, and then nothing stands between it and
        // the fraction either: 0.5 is " 1/2" under # ?/? and "1/2" under # #/#
        var wholeDigits = whole == 0
            ? hidden ? "0" : string.Empty
            : Digits.Of(whole).Rounded(0).Integer;
        var wholeBlank = wholeDigits.Length == 0 &&
                         tokens[..numeratorStart].All(_ => _.Kind != TokenKind.Placeholder || _.Symbol != '0');
        var lastWhole = tokens[..numeratorStart].FindLastIndex(_ => _.Kind == TokenKind.Placeholder);

        var result = new StringBuilder();
        var position = wholePlaces;
        for (var index = 0; index < tokens.Count; index++)
        {
            var token = tokens[index];
            if (index == numeratorStart)
            {
                AppendNumerator(result, numerator, numeratorPlaces, hidden);
                index = numeratorEnd;
            }
            else if (index == denominatorStart)
            {
                AppendDenominator(result, denominator, denominatorPlaces, hidden, spaced);
                index = denominatorEnd;
            }
            else if (index < numeratorStart &&
                     token.Kind == TokenKind.Placeholder)
            {
                AppendInteger(result, wholeDigits, ref position, wholePlaces, token.Symbol, code.Grouped, false);
            }
            else if (index > lastWhole && index < numeratorStart && mixed && (wholeBlank || hidden) ||
                     index > numeratorEnd && index < denominatorStart && hidden)
            {
                result.Append(' ', spaced ? token.Text!.Length : 0);
            }
            else
            {
                result.Append(token.Text);
            }
        }

        return result.ToString();
    }

    static void AppendNumerator(StringBuilder result, double numerator, List<Token> places, bool hidden)
    {
        var digits = numerator == 0 && places.Any(_ => _.Symbol == '0') || hidden
            ? string.Empty
            : numerator.ToString("F0", CultureInfo.InvariantCulture);
        var position = places.Count;
        foreach (var place in places)
        {
            AppendInteger(result, digits, ref position, places.Count, place.Symbol, false, false);
        }
    }

    // Written from the left, its spare ? places after it: 1/2 is "1/2 " under ?/??
    static void AppendDenominator(StringBuilder result, double denominator, List<Token> places, bool hidden, bool spaced)
    {
        if (hidden)
        {
            result.Append(' ', spaced ? places.Count : 0);
            return;
        }

        var digits = denominator.ToString("F0", CultureInfo.InvariantCulture);
        if (places.Any(_ => _.Symbol == '0'))
        {
            digits = digits.PadLeft(places.Count, '0');
        }

        result.Append(digits);
        result.Append(' ', places.Skip(digits.Length).Count(_ => _.Symbol == '?'));
    }

    /// <summary>
    /// The fraction a denominator's places give a value: over the number they spell (<c>?/16</c>), or
    /// over at most as many digits as they are. Excel takes the last convergent of the value's continued
    /// fraction that fits, which is not always the nearest fraction that does: 0.072436 is 0 under
    /// <c>?/?</c> where 1/9 is nearer, and 0.638913 is 2/3 where 5/8 is. That is all of 1,145 values under
    /// five codes, and the doubles have to be worked as they are here too: 0.99 is 98/99 under
    /// <c>??/??</c> only because its reciprocal's remainder comes out a hair under 1/99.
    /// </summary>
    static (double Numerator, double Denominator) Ratio(double value, List<Token> places)
    {
        if (places[0].Kind == TokenKind.Numeral)
        {
            var stated = 0d;
            foreach (var place in places)
            {
                stated = stated * 10 + (char.IsAsciiDigit(place.Symbol) ? place.Symbol - '0' : 0);
            }

            return (Math.Round(value * stated, MidpointRounding.AwayFromZero), stated);
        }

        // Past fifteen digits a double tells no two apart
        var limit = Math.Pow(10, Math.Min(places.Count, 15)) - 1;
        double previousNumerator = 0, previousDenominator = 1;
        double numerator = 1, denominator = 0;
        var remaining = value;
        while (true)
        {
            var term = Math.Floor(remaining);
            var nextDenominator = term * denominator + previousDenominator;
            if (nextDenominator > limit)
            {
                return (numerator, denominator);
            }

            var nextNumerator = term * numerator + previousNumerator;
            (previousNumerator, previousDenominator) = (numerator, denominator);
            (numerator, denominator) = (nextNumerator, nextDenominator);
            var rest = remaining - term;
            if (rest < 1e-12)
            {
                return (numerator, denominator);
            }

            remaining = 1 / rest;
        }
    }
}
