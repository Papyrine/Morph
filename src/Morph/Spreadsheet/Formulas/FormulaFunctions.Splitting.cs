// TEXTBEFORE, TEXTAFTER and TEXTSPLIT. The rules are what Excel answered when asked over COM (FunctionAnswersTests).
static partial class FormulaFunctions
{
    static void RegisterSplitting(Action<FormulaFunction> add)
    {
        add(Placed(new("TEXTBEFORE", 2, 6, _ => Around(_, true))));
        add(Placed(new("TEXTAFTER", 2, 6, _ => Around(_, false))));
        add(Placed(new("TEXTSPLIT", 2, 6, TextSplit)));
    }

    // Texts of an argument that can be several, or the error there is among them.
    static List<string>? Texts(FunctionArguments args, int index, out FormulaValue error)
    {
        var texts = new List<string>();
        foreach (var value in args.Array(index))
        {
            var text = FormulaCoercion.ToText(value);
            if (text.IsError)
            {
                error = text;
                return null;
            }

            texts.Add(text.Text);
        }

        error = Error(FormulaError.Value);
        return texts;
    }

    // Which of some texts is at a place, the longest of those that are, and that end by another.
    static int LengthAt(string text, int place, int end, List<string> wanted, StringComparison comparison)
    {
        var longest = 0;
        foreach (var one in wanted)
        {
            if (one.Length > longest &&
                place + one.Length <= end &&
                string.Compare(text, place, one, 0, one.Length, comparison) == 0)
            {
                longest = one.Length;
            }
        }

        return longest;
    }

    // 0 or 1, and nothing said is 0; the rest is an error.
    static FormulaError? Switch(FunctionArguments args, int index, out bool isOn)
    {
        var number = Integer(args, index, 0);
        isOn = number.Number == 1;
        return number.IsError ? number.Error : number.Number is 0 or 1 ? null : FormulaError.Value;
    }

    // What there is before the third of what parts a text, or after it; -1 is the last. With match_end the end of the
    // text is one more of them, and its start where they are counted from the end.
    static FormulaValue Around(FunctionArguments args, bool isBefore)
    {
        var within = args.Text(0);
        if (within.IsError)
        {
            return within;
        }

        if (Texts(args, 1, out var error) is not { } wanted)
        {
            return error;
        }

        var instance = args.Number(2, 1);
        if (instance.IsError)
        {
            return instance;
        }

        if (Switch(args, 3, out var ignoresCase) is { } wrongCase)
        {
            return Error(wrongCase);
        }

        if (Switch(args, 4, out var hasEnd) is { } wrongEnd)
        {
            return Error(wrongEnd);
        }

        // Down, so -0.5 is -1.
        var which = Math.Floor(instance.Number);
        if (which == 0)
        {
            return error;
        }

        var text = within.Text;
        if (wanted.Contains(string.Empty))
        {
            return isBefore == which < 0 ? within : FormulaValue.EmptyText;
        }

        if (!args.IsMissing(2) &&
            Math.Abs(which) > text.Length)
        {
            return error;
        }

        var comparison = ignoresCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var left = Math.Abs(which);
        var isBackwards = which < 0;
        var end = text.Length;
        for (var place = isBackwards ? text.Length - 1 : 0; place >= 0 && place < text.Length; place += isBackwards ? -1 : 1)
        {
            var length = LengthAt(text, place, end, wanted, comparison);
            if (length == 0)
            {
                continue;
            }

            left--;
            if (left == 0)
            {
                return FormulaValue.FromText(isBefore ? text[..place] : text[(place + length)..]);
            }

            if (isBackwards)
            {
                end = place;
            }
            else
            {
                place += length - 1;
            }
        }

        if (hasEnd &&
            left == 1)
        {
            return isBefore == isBackwards ? FormulaValue.EmptyText : within;
        }

        if (args.IsMissing(5))
        {
            return Error(FormulaError.NotAvailable);
        }

        return args.Text(5);
    }

    // In one go from the start, and what could part the text both ways parts it across: TEXTSPLIT("a--b","-","--") is a,
    // nothing and b side by side.
    static List<List<string>> Split(string text, List<string> across, List<string> down, bool ignoresEmpty, StringComparison comparison)
    {
        var rows = new List<List<string>> {new()};
        var from = 0;
        for (var place = 0; place < text.Length; place++)
        {
            var length = LengthAt(text, place, text.Length, across, comparison);
            var isDown = length == 0;
            if (isDown)
            {
                length = LengthAt(text, place, text.Length, down, comparison);
            }

            if (length == 0)
            {
                continue;
            }

            Add(place);
            from = place + length;
            place = from - 1;
            if (isDown)
            {
                rows.Add([]);
            }
        }

        Add(text.Length);
        rows.RemoveAll(_ => _.Count == 0);
        return rows;

        void Add(int end)
        {
            if (end > from ||
                !ignoresEmpty)
            {
                rows[^1].Add(text[from..end]);
            }
        }
    }

    // Down by one set of texts and across by another; what is missing of a row is #N/A, or what is given for it.
    static FormulaValue TextSplit(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var error = Error(FormulaError.Value);
        List<string> across = [];
        List<string> down = [];
        if (!args.IsMissing(1))
        {
            if (Texts(args, 1, out error) is not { } texts)
            {
                return error;
            }

            across = texts;
        }

        if (!args.IsMissing(2))
        {
            if (Texts(args, 2, out error) is not { } texts)
            {
                return error;
            }

            down = texts;
        }

        var ignoresEmpty = args.Boolean(3, false);
        if (ignoresEmpty.IsError)
        {
            return ignoresEmpty;
        }

        if (Switch(args, 4, out var ignoresCase) is { } wrong)
        {
            return Error(wrong);
        }

        if (across.Count + down.Count == 0 ||
            text.Text.Length == 0 ||
            across.Contains(string.Empty) ||
            down.Contains(string.Empty))
        {
            return error;
        }

        var filling = Error(FormulaError.NotAvailable);
        if (args.Count > 5)
        {
            var given = args.Raw(5);
            if (given.IsArray)
            {
                return error;
            }

            filling = args.Scalar(5);
        }

        var comparison = ignoresCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var rows = Split(text.Text, across, down, ignoresEmpty.Boolean, comparison);
        if (rows.Count == 0)
        {
            return Error(FormulaError.Calc);
        }

        var values = new FormulaValue[rows.Count, rows.Max(_ => _.Count)];
        for (var r = 0; r < values.GetLength(0); r++)
        {
            for (var c = 0; c < values.GetLength(1); c++)
            {
                values[r, c] = c < rows[r].Count ? FormulaValue.FromText(rows[r][c]) : filling;
            }
        }

        return FormulaValue.FromArray(values);
    }
}
