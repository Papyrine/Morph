// The rest of what makes texts of values and values of texts: NUMBERVALUE, VALUETOTEXT, ARRAYTOTEXT, FORMULATEXT,
// ENCODEURL, HYPERLINK, BAHTTEXT and USDOLLAR. LEFTB and the others that count bytes count characters, as they do in
// every Excel but one whose language has characters of two, and ASC and DBCS then change nothing.
static partial class FormulaFunctions
{
    static void RegisterWording(Action<FormulaFunction> add)
    {
        add(Placed(new("LEFTB", 1, 2, _ => Slice(_, SliceKind.Left))));
        add(Placed(new("RIGHTB", 1, 2, _ => Slice(_, SliceKind.Right))));
        add(Placed(new("MIDB", 3, 3, _ => Slice(_, SliceKind.Middle))));
        add(Placed(new("LENB", 1, 1, _ => TextMap(_, Length))));
        add(Placed(new("FINDB", 2, 3, _ => Find(_, false))));
        add(Placed(new("SEARCHB", 2, 3, _ => Find(_, true))));
        add(Placed(new("REPLACEB", 4, 4, Replace)));
        add(Placed(new("ASC", 1, 1, _ => _.Text(0))));
        add(Placed(new("DBCS", 1, 1, _ => _.Text(0))));
        add(Placed(new("NUMBERVALUE", 1, 3, NumberValue)));
        add(Placed(new("VALUETOTEXT", 1, 2, ValueToText)));
        add(Placed(new("ARRAYTOTEXT", 1, 2, ArrayToText)));
        add(Placed(new("FORMULATEXT", 1, 1, FormulaTextOf)));
        add(Placed(new("ENCODEURL", 1, 1, _ => TextMap(_, Encoded))));
        add(Placed(new("HYPERLINK", 1, 2, Hyperlink)));
        add(Placed(new("BAHTTEXT", 1, 1, BahtText)));
        add(Placed(new("USDOLLAR", 1, 2, Dollar)));
    }

    // NUMBERVALUE("1.234,5",",",".") reads a number by the characters given for its point and its groups, whatever
    // the workbook's own are, with spaces anywhere and % at either end, each a hundredth.
    static FormulaValue NumberValue(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var error = Error(FormulaError.Value);
        char? point = args.Count < 2 ? '.' : null;
        char? group = null;
        for (var index = 1; index < args.Count; index++)
        {
            var given = args.Text(index);
            if (given.IsError)
            {
                return given;
            }

            if (given.Text.Length == 0)
            {
                return error;
            }

            if (index == 1)
            {
                point = given.Text[0];
            }
            else
            {
                group = given.Text[0];
            }
        }

        group ??= point == ',' ? '.' : ',';
        if (point == group)
        {
            return error;
        }

        var written = new StringBuilder();
        var hundredths = 0;
        var hasPoint = false;
        foreach (var ch in text.Text)
        {
            if (ch is ' ' or '\t' or '\n' or '\r')
            {
                continue;
            }

            if (ch == group)
            {
                if (hasPoint)
                {
                    return error;
                }

                continue;
            }

            if (ch == point)
            {
                if (hasPoint)
                {
                    return error;
                }

                hasPoint = true;
                written.Append('.');
                continue;
            }

            written.Append(ch);
        }

        var number = written.ToString();
        while (number.StartsWith('%'))
        {
            hundredths++;
            number = number[1..];
        }

        while (number.EndsWith('%'))
        {
            hundredths++;
            number = number[..^1];
        }

        if (number.Length == 0)
        {
            return Number(0);
        }

        if (FormulaCoercion.ParseNumber(number, args.DateReading) is not { } value)
        {
            return error;
        }

        for (; hundredths > 0; hundredths--)
        {
            value /= 100;
        }

        return Number(value);
    }

    // A value as it reads, or with 1 as it is written in a formula: a text in quotes. An error is its name.
    static string Reading(FormulaValue value, bool isStrict)
    {
        if (value.IsError)
        {
            return FormulaErrors.Text(value.Error);
        }

        var text = FormulaCoercion.ToText(value).Text;
        return isStrict && value.IsText ? $"\"{text.Replace("\"", "\"\"", StringComparison.Ordinal)}\"" : text;
    }

    static FormulaValue Reading(string text) =>
        text.Length > FormulaCoercion.LongestText ? Error(FormulaError.Calc) : FormulaValue.FromText(text);

    static FormulaValue ValueToText(FunctionArguments args)
    {
        var value = args.Scalar(0);
        if (Switch(args, 1, out var isStrict) is { } wrong)
        {
            return Error(wrong);
        }

        if (value.Kind == FormulaValueKind.Lambda)
        {
            args.Evaluator.Unsupported = true;
            return Error(FormulaError.Calc);
        }

        return Reading(Reading(value, isStrict));
    }

    // {"a",1;"b",2}, or its values one after another.
    static FormulaValue ArrayToText(FunctionArguments args)
    {
        var values = args.Raw(0);
        if (Switch(args, 1, out var isStrict) is { } wrong)
        {
            return Error(wrong);
        }

        if (values.IsError)
        {
            return values;
        }

        var all = args.Array(0);
        if (all.Length == 1 &&
            all[0, 0].IsBlank)
        {
            return Error(FormulaError.Value);
        }

        var written = new StringBuilder(isStrict ? "{" : "");
        for (var r = 0; r < all.GetLength(0); r++)
        {
            for (var c = 0; c < all.GetLength(1); c++)
            {
                if (r + c > 0)
                {
                    written.Append(!isStrict ? ", " : c == 0 ? ";" : ",");
                }

                written.Append(Reading(all[r, c], isStrict));
                if (written.Length > FormulaCoercion.LongestText)
                {
                    return Error(FormulaError.Calc);
                }
            }
        }

        return Reading(written.Append(isStrict ? "}" : "").ToString());
    }

    // A cell's formula as the formula bar has it, in braces where it was entered with Ctrl+Shift+Enter.
    static FormulaValue FormulaTextOf(FunctionArguments args)
    {
        var given = args.Raw(0);
        if (!given.IsReference)
        {
            return given.IsError ? given : Error(FormulaError.NotAvailable);
        }

        var book = args.Evaluator.Book;
        var area = given.Area;
        return Positions(args, area, area.Rows, area.Columns, (row, column) => Of(book.Cell(area.Sheet, row, column)));

        FormulaValue Of(FormulaCell? cell)
        {
            if (cell is not {Formula: { } stored})
            {
                return Error(FormulaError.NotAvailable);
            }

            var text = cell.ArrayRange == null
                ? FormulaText.ForDisplay(stored, book.Names, area.Sheet)
                : FormulaText.ForDisplay(stored);
            if (cell is {ArrayRange: not null, Dynamic: false})
            {
                text = $"{{{text}}}";
            }

            return text.Length > 8_192 ? Error(FormulaError.NotAvailable) : FormulaValue.FromText(text);
        }
    }

    static FormulaValue Encoded(string text)
    {
        var written = new StringBuilder();
        foreach (var part in Encoding.UTF8.GetBytes(text))
        {
            if (char.IsAsciiLetterOrDigit((char) part) ||
                part is (byte) '-' or (byte) '_' or (byte) '.')
            {
                written.Append((char) part);
                continue;
            }

            written.Append('%').Append(part.ToString("X2", CultureInfo.InvariantCulture));
        }

        return Fitting(written.ToString());
    }

    // What it is called, or where it leads; what the cell does when it is clicked is no matter of its value.
    static FormulaValue Hyperlink(FunctionArguments args)
    {
        var link = args.Text(0);
        if (link.IsError)
        {
            return link;
        }

        if (link.Text.Length > 255)
        {
            return Error(FormulaError.Value);
        }

        if (args.Count == 1)
        {
            return link;
        }

        if (args.IsMissing(1))
        {
            return Number(0);
        }

        var name = args.Operand(1);
        return name.IsBlank ? Number(0) : name;
    }

    static readonly string[] thaiDigits = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];

    static readonly string[] thaiPlaces = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

    // An amount of money in Thai words, in baht and satang.
    static FormulaValue BahtText(FunctionArguments args)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        // Fifteen digits, and then as many noughts as there are places.
        var amount = Math.Abs(Round(number.Number, 2, RoundingKind.Nearest));
        var written = amount.ToString("E14", CultureInfo.InvariantCulture);
        var exponent = int.Parse(written[17..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        var digits = written[..1] + written[2..16];
        var all = exponent < 0 ? new string('0', -exponent) + digits : digits.PadRight(exponent + 3, '0');
        var whole = Math.Max(exponent, 0) + 1;
        var baht = all[..whole].TrimStart('0');
        var satang = all[whole..(whole + 2)].TrimStart('0');
        var text = new StringBuilder(number.Number < 0 ? "ลบ" : "");
        if (baht.Length > 0 ||
            satang.Length == 0)
        {
            text.Append(baht.Length == 0 ? thaiDigits[0] : Thai(baht)).Append("บาท");
        }

        return FormulaValue.FromText(text.Append(satang.Length == 0 ? "ถ้วน" : Thai(satang) + "สตางค์").ToString());
    }

    // By millions, each of them said after what there is of them: a million million.
    static string Thai(string digits)
    {
        var text = new StringBuilder();
        for (var index = 0; index < digits.Length; index++)
        {
            var left = digits.Length - index - 1;
            var place = left % 6;
            var digit = digits[index] - '0';
            text.Append((digit, place) switch
            {
                (0, _) => "",
                (1, 1) => thaiPlaces[1],
                (2, 1) => "ยี่" + thaiPlaces[1],

                // One after anything else.
                (1, 0) when index > 0 => "เอ็ด",
                _ => thaiDigits[digit] + thaiPlaces[place]
            });
            if (place == 0 &&
                left > 0)
            {
                text.Append("ล้าน");
            }
        }

        return text.ToString();
    }
}
