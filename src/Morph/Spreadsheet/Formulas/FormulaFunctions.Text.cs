static partial class FormulaFunctions
{
    static void RegisterText(Action<FormulaFunction> add)
    {
        var each = Each(add);
        each(new("CONCATENATE", 1, 255, Concatenate));
        add(new("CONCAT", 1, 255, Concat));
        add(Taking(new("TEXTJOIN", 3, 255, TextJoin), ArgumentKind.Whole, ArgumentKind.Each, ArgumentKind.Whole));
        each(new("LEN", 1, 1, _ => TextMap(_, Length)));
        each(new("UPPER", 1, 1, _ => TextMap(_, Upper)));
        each(new("LOWER", 1, 1, _ => TextMap(_, Lower)));
        each(new("PROPER", 1, 1, _ => TextMap(_, Proper)));
        each(new("TRIM", 1, 1, _ => TextMap(_, Trim)));
        each(new("CLEAN", 1, 1, _ => TextMap(_, Clean)));
        each(new("LEFT", 1, 2, _ => Slice(_, SliceKind.Left)));
        each(new("RIGHT", 1, 2, _ => Slice(_, SliceKind.Right)));
        each(new("MID", 3, 3, _ => Slice(_, SliceKind.Middle)));
        each(new("TEXT", 2, 2, Text));
        each(new("VALUE", 1, 1, Value));
        each(new("FIND", 2, 3, _ => Find(_, false)));
        each(new("SEARCH", 2, 3, _ => Find(_, true)));
        each(new("SUBSTITUTE", 3, 4, Substitute));
        each(new("REPLACE", 4, 4, Replace));
        each(new("REPT", 2, 2, Repeat));
        each(new("EXACT", 2, 2, Exact));
        each(new("CHAR", 1, 1, Char));
        each(new("UNICHAR", 1, 1, UniChar));
        each(new("CODE", 1, 1, Code));
        each(new("UNICODE", 1, 1, Unicode));
        each(new("FIXED", 1, 3, Fixed));
        each(new("DOLLAR", 1, 2, Dollar));
    }

    static FormulaValue Concatenate(FunctionArguments args)
    {
        var joined = string.Empty;
        for (var index = 0; index < args.Count; index++)
        {
            var text = args.Text(index);
            if (text.IsError)
            {
                return text;
            }

            joined = FormulaCoercion.Join(joined, text.Text);
        }

        return FormulaValue.FromText(joined);
    }

    // CONCAT, unlike CONCATENATE, reads a range whole, and is an error where there is more than a text holds.
    static FormulaValue Concat(FunctionArguments args)
    {
        var builder = new StringBuilder();
        foreach (var value in Values(args, 0))
        {
            var text = FormulaCoercion.ToText(value);
            if (text.IsError)
            {
                return text;
            }

            builder.Append(text.Text);
            if (builder.Length > FormulaCoercion.LongestText)
            {
                return Error(FormulaError.Calc);
            }
        }

        return FormulaValue.FromText(builder.ToString());
    }

    // Several delimiters are taken in turn.
    static FormulaValue TextJoin(FunctionArguments args)
    {
        var delimiters = new List<string>();
        foreach (var value in args.Array(0))
        {
            var delimiter = FormulaCoercion.ToText(value);
            if (delimiter.IsError)
            {
                return delimiter;
            }

            delimiters.Add(delimiter.Text);
        }

        var ignoreEmpty = args.Boolean(1, true);
        if (ignoreEmpty.IsError)
        {
            return ignoreEmpty;
        }

        var joined = new StringBuilder();
        var parts = 0;
        foreach (var value in (ignoreEmpty.Boolean ? Filled(args, 2) : null) ?? Values(args, 2))
        {
            var text = FormulaCoercion.ToText(value);
            if (text.IsError)
            {
                return text;
            }

            if (ignoreEmpty.Boolean &&
                text.Text.Length == 0)
            {
                continue;
            }

            if (parts > 0)
            {
                joined.Append(delimiters[(parts - 1) % delimiters.Count]);
            }

            joined.Append(text.Text);
            parts++;
            if (joined.Length > FormulaCoercion.LongestText)
            {
                return Error(FormulaError.Calc);
            }
        }

        return FormulaValue.FromText(joined.ToString());
    }

    // What there is but for empty texts in one argument that picks its rows, TEXTJOIN(",",TRUE,IF(A2:A9=A2,B2:B9,"")),
    // which would have an array made of all the others.
    static IEnumerable<FormulaValue>? Filled(FunctionArguments args, int only)
    {
        if (args.Count != only + 1)
        {
            return null;
        }

        var evaluator = args.Evaluator;
        var unsupported = evaluator.Unsupported;
        var filled = PickedValues.Read(evaluator, args.Node(only))?.Filled();
        if (filled == null)
        {
            // It may be reached only past an error.
            evaluator.Unsupported = unsupported;
        }

        return filled;
    }

    static FormulaValue TextMap(FunctionArguments args, Func<string, FormulaValue> map)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        return map(text.Text);
    }

    static FormulaValue Length(string text) => Number(text.Length);

    static FormulaValue Upper(string text) => FormulaValue.FromText(text.ToUpperInvariant());

    static FormulaValue Lower(string text) => FormulaValue.FromText(text.ToLowerInvariant());

    // A capital after anything that is not a letter, as Excel's PROPER: "o'neil" is "O'Neil".
    static FormulaValue Proper(string text)
    {
        var builder = new StringBuilder(text.Length);
        var previousLetter = false;
        foreach (var ch in text)
        {
            if (char.IsLetter(ch))
            {
                if (previousLetter)
                {
                    builder.Append(char.ToLowerInvariant(ch));
                }
                else
                {
                    builder.Append(char.ToUpperInvariant(ch));
                }

                previousLetter = true;
                continue;
            }

            builder.Append(ch);
            previousLetter = false;
        }

        return FormulaValue.FromText(builder.ToString());
    }

    // Spaces at the ends taken off, and every run of them inside made one.
    static FormulaValue Trim(string text) =>
        FormulaValue.FromText(Regex.Replace(text.Trim(' '), " {2,}", " "));

    static FormulaValue Clean(string text) =>
        FormulaValue.FromText(new([.. text.Where(_ => _ >= 32)]));

    enum SliceKind
    {
        Left,
        Right,
        Middle
    }

    static FormulaValue Slice(FunctionArguments args, SliceKind kind)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var value = text.Text;
        if (kind == SliceKind.Middle)
        {
            var start = args.Number(1);
            if (start.IsError)
            {
                return start;
            }

            var count = args.Number(2);
            if (count.IsError)
            {
                return count;
            }

            var from = (int) Math.Truncate(start.Number);
            var length = (int) Math.Truncate(Math.Min(count.Number, int.MaxValue));
            if (from < 1 ||
                length < 0)
            {
                return Error(FormulaError.Value);
            }

            if (from > value.Length)
            {
                return FormulaValue.EmptyText;
            }

            return FormulaValue.FromText(value.Substring(from - 1, Math.Min(length, value.Length - from + 1)));
        }

        // Nothing after the comma is none: LEFT("abc",) is empty.
        var characters = args.Count < 2 ? Number(1) : args.Number(1);
        if (characters.IsError)
        {
            return characters;
        }

        var taken = Math.Truncate(characters.Number);
        if (taken < 0)
        {
            return Error(FormulaError.Value);
        }

        var length2 = (int) Math.Min(taken, value.Length);
        if (kind == SliceKind.Left)
        {
            return FormulaValue.FromText(value[..length2]);
        }

        return FormulaValue.FromText(value[^length2..]);
    }

    // TEXT formats with the number format codes a cell takes, so TEXT(A1, "mmm d") reads as the cell
    // formatted so would.
    static FormulaValue Text(FunctionArguments args)
    {
        var value = args.Scalar(0);
        if (value.IsError)
        {
            return value;
        }

        var format = args.Text(1);
        if (format.IsError)
        {
            return format;
        }

        // The most a format has.
        if (format.Text.Length > 255)
        {
            return Error(FormulaError.Value);
        }

        // A logical is the word it is, through the format's section for text: TEXT(TRUE, "0") is TRUE.
        var code = format.Text;
        if (value.IsBoolean)
        {
            return FormulaValue.FromText(NumberFormat.FormatText(FormulaCoercion.ToText(value).Text, code).Text);
        }

        if (value.IsText)
        {
            if (FormulaCoercion.ParseNumber(value.Text, args.DateReading) is { } parsed)
            {
                value = Number(parsed);
            }
            else
            {
                return FormulaValue.FromText(NumberFormat.FormatText(value.Text, code).Text);
            }
        }

        var number = FormulaCoercion.ToNumber(value, args.DateReading);
        if (number.IsError)
        {
            return number;
        }

        if (code.Length == 0)
        {
            return FormulaValue.EmptyText;
        }

        // A date Excel cannot show, which a cell fills with #, is #VALUE! here: TEXT(-1,"yyyy-mm-dd")
        var culture = args.Evaluator.Book.Culture;
        var formatted = NumberFormat.FormatWithFill(number.Number, NumberFormat.Localize(code, culture), args.DateSystem).Text;
        if (formatted == NumberFormat.HashFill)
        {
            return Error(FormulaError.Value);
        }

        return FormulaValue.FromText(formatted.Replace(NumberFormat.FillMark.ToString(), string.Empty, StringComparison.Ordinal));
    }

    static FormulaValue Value(FunctionArguments args)
    {
        var value = args.Scalar(0);
        if (value.IsError ||
            value.IsNumber)
        {
            return value;
        }

        if (value.IsBlank)
        {
            return Number(0);
        }

        if (value.IsText &&
            FormulaCoercion.ParseNumber(value.Text, args.DateReading) is { } number)
        {
            return Number(number);
        }

        return Error(FormulaError.Value);
    }

    // FIND is exact and has no wildcards; SEARCH ignores case and has them.
    static FormulaValue Find(FunctionArguments args, bool search)
    {
        var wanted = args.Text(0);
        if (wanted.IsError)
        {
            return wanted;
        }

        var within = args.Text(1);
        if (within.IsError)
        {
            return within;
        }

        var start = args.Count < 3 ? Number(1) : args.Number(2);
        if (start.IsError)
        {
            return start;
        }

        var from = (int) Math.Truncate(start.Number);
        if (from < 1 ||
            from > within.Text.Length + 1)
        {
            return Error(FormulaError.Value);
        }

        if (!search)
        {
            var found = within.Text.IndexOf(wanted.Text, from - 1, StringComparison.Ordinal);
            if (found < 0)
            {
                return Error(FormulaError.Value);
            }

            return Number(found + 1);
        }

        var match = args.Evaluator.Anywhere(wanted.Text).Match(within.Text, from - 1);
        if (!match.Success)
        {
            return Error(FormulaError.Value);
        }

        return Number(match.Index + 1);
    }

    static FormulaValue Substitute(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var old = args.Text(1);
        if (old.IsError)
        {
            return old;
        }

        var replacement = args.Text(2);
        if (replacement.IsError)
        {
            return replacement;
        }

        if (args.Count < 4)
        {
            if (old.Text.Length == 0)
            {
                return text;
            }

            // Every one replaced can be by a text as long as there is.
            var most = text.Text.Length + (long) text.Text.AsSpan().Count(old.Text) * (replacement.Text.Length - old.Text.Length);
            return most > FormulaCoercion.LongestText
                ? Error(FormulaError.Value)
                : FormulaValue.FromText(text.Text.Replace(old.Text, replacement.Text, StringComparison.Ordinal));
        }

        var instance = args.Number(3);
        if (instance.IsError)
        {
            return instance;
        }

        var which = (int) Math.Truncate(instance.Number);
        if (which < 1)
        {
            return Error(FormulaError.Value);
        }

        if (old.Text.Length == 0)
        {
            return text;
        }

        var index = -1;
        for (var seen = 0; seen < which; seen++)
        {
            index = text.Text.IndexOf(old.Text, index + 1, StringComparison.Ordinal);
            if (index < 0)
            {
                return text;
            }
        }

        return Fitting(string.Concat(text.Text.AsSpan(0, index), replacement.Text, text.Text.AsSpan(index + old.Text.Length)));
    }

    static FormulaValue Replace(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var start = args.Number(1);
        if (start.IsError)
        {
            return start;
        }

        var count = args.Number(2);
        if (count.IsError)
        {
            return count;
        }

        var replacement = args.Text(3);
        if (replacement.IsError)
        {
            return replacement;
        }

        var from = (int) Math.Truncate(start.Number);
        var length = (int) Math.Truncate(count.Number);
        if (from < 1 ||
            length < 0)
        {
            return Error(FormulaError.Value);
        }

        var value = text.Text;
        var left = value[..Math.Min(from - 1, value.Length)];
        var rightStart = Math.Min(from - 1 + length, value.Length);
        return Fitting(left + replacement.Text + value[rightStart..]);
    }

    // A text a function changed, which is an error where it has come to more than a text holds.
    static FormulaValue Fitting(string text) =>
        text.Length > FormulaCoercion.LongestText ? Error(FormulaError.Value) : FormulaValue.FromText(text);

    static FormulaValue Repeat(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var times = args.Number(1);
        if (times.IsError)
        {
            return times;
        }

        var count = (int) Math.Truncate(times.Number);
        if (count < 0 ||
            (long) count * text.Text.Length > FormulaCoercion.LongestText)
        {
            return Error(FormulaError.Value);
        }

        return FormulaValue.FromText(string.Concat(Enumerable.Repeat(text.Text, count)));
    }

    static FormulaValue Exact(FunctionArguments args)
    {
        var left = args.Text(0);
        if (left.IsError)
        {
            return left;
        }

        var right = args.Text(1);
        if (right.IsError)
        {
            return right;
        }

        return FormulaValue.FromBoolean(string.Equals(left.Text, right.Text, StringComparison.Ordinal));
    }

    // Codes 128 to 159 of Windows-1252, the code page CHAR and CODE count in; the rest of it is Unicode's.
    // The five it leaves out (129, 141, 143, 144 and 157) Windows, and so Excel, maps to themselves.
    const string windows1252 =
        "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F" +
        "\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

    static FormulaValue Char(FunctionArguments args)
    {
        var code = args.Number(0);
        if (code.IsError)
        {
            return code;
        }

        var value = Math.Truncate(code.Number);
        if (value is < 1 or > 255)
        {
            return Error(FormulaError.Value);
        }

        var ch = (char) value;
        if (ch is >= '\u0080' and <= '\u009F')
        {
            ch = windows1252[ch - 0x80];
        }

        return FormulaValue.FromText(ch.ToString());
    }

    static FormulaValue Code(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        if (text.Text.Length == 0)
        {
            return Error(FormulaError.Value);
        }

        var ch = text.Text[0];
        if (ch <= '\u00FF')
        {
            return Number(ch);
        }

        var index = windows1252.IndexOf(ch);
        if (index >= 0)
        {
            return Number(0x80 + index);
        }

        return Number('?');
    }

    static FormulaValue UniChar(FunctionArguments args)
    {
        var code = args.Number(0);
        if (code.IsError)
        {
            return code;
        }

        var value = Math.Truncate(code.Number);
        if (value is < 1 or > 0x10FFFF)
        {
            return Error(FormulaError.Value);
        }

        // A surrogate on its own, U+FFFE and U+FFFF are no characters, which Excel tells apart.
        if (value is >= 0xD800 and <= 0xDFFF or 0xFFFE or 0xFFFF)
        {
            return Error(FormulaError.NotAvailable);
        }

        return FormulaValue.FromText(char.ConvertFromUtf32((int) value));
    }

    static FormulaValue Unicode(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        if (text.Text.Length == 0)
        {
            return Error(FormulaError.Value);
        }

        if (!Rune.TryGetRuneAt(text.Text, 0, out var rune))
        {
            return Error(FormulaError.Value);
        }

        return Number(rune.Value);
    }

    static FormulaValue Fixed(FunctionArguments args)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        var decimals = args.Number(1, 2);
        if (decimals.IsError)
        {
            return decimals;
        }

        var noCommas = args.Boolean(2, false);
        if (noCommas.IsError)
        {
            return noCommas;
        }

        if (decimals.Number >= 128)
        {
            return Error(FormulaError.Value);
        }

        var digits = (int) Math.Truncate(decimals.Number);
        var rounded = Round(number.Number, digits, RoundingKind.Nearest);

        // Rounded to nothing it is 0 without its sign, where .NET would write -0.
        if (rounded == 0)
        {
            rounded = 0;
        }

        var numericFormat = noCommas.Boolean ? "0" : "#,##0";
        if (digits > 0)
        {
            numericFormat += "." + new string('0', digits);
        }

        return Shortened(rounded.ToString(numericFormat, CultureInfo.InvariantCulture));
    }

    static FormulaValue Dollar(FunctionArguments args)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        var decimals = args.Count < 2 ? Number(2) : args.Number(1);
        if (decimals.IsError)
        {
            return decimals;
        }

        // The most places there are; below 0 they are those before the point: DOLLAR(1234,-2) is $1,200.
        if (decimals.Number >= 128)
        {
            return Error(FormulaError.Value);
        }

        var digits = (int) Math.Max(-400, Math.Truncate(decimals.Number));
        var places = digits > 0 ? "." + new string('0', digits) : string.Empty;
        var code = $"\"$\"#,##0{places};(\"$\"#,##0{places})";

        // One below nothing is so written though it comes to 0.00, but not one that comes to none of its hundreds.
        var amount = digits < 0 ? Round(number.Number, digits, RoundingKind.Nearest) : number.Number;
        return Shortened(NumberFormat.Format(amount, code, args.DateSystem).Text);
    }

    // What FIXED and DOLLAR write, which is no longer than this.
    static FormulaValue Shortened(string text) =>
        text.Length > 255 ? Error(FormulaError.Value) : FormulaValue.FromText(text);
}
