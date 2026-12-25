// REGEXTEST, REGEXEXTRACT and REGEXREPLACE, whose patterns are PCRE2's (PerlPattern, PerlReplacement).
static partial class FormulaFunctions
{
    static void RegisterPatterns(Action<FormulaFunction> add)
    {
        add(Placed(new("REGEXTEST", 2, 3, PatternTest)));
        add(Placed(new("REGEXEXTRACT", 2, 4, PatternExtract)));
        add(Placed(new("REGEXREPLACE", 3, 5, PatternReplace)));
    }

    // A text, the pattern looked for in it, and whether that goes by case. What stops them being read is the error, and
    // so is what the engine cannot say.
    static PerlPattern? Pattern(FunctionArguments args, int caseAt, out string text, out FormulaValue error)
    {
        text = string.Empty;
        var within = args.Text(0);
        var pattern = args.Text(1);
        var ignoresCase = Integer(args, caseAt, 0);
        foreach (var value in (ReadOnlySpan<FormulaValue>) [within, pattern, ignoresCase])
        {
            if (value.IsError)
            {
                error = value;
                return null;
            }
        }

        error = Error(FormulaError.Value);
        if (ignoresCase.Number is not (0 or 1))
        {
            return null;
        }

        text = within.Text;
        var read = args.Evaluator.Book.Pattern(pattern.Text, ignoresCase.Number == 1, text.Any(char.IsSurrogate));
        if (read.IsUnknown)
        {
            args.Evaluator.Unsupported = true;
            return null;
        }

        return read.IsWrong ? null : read;
    }

    // Where it is found, or null where that took too long to say.
    static List<PerlMatch>? Found(FunctionArguments args, PerlPattern pattern, string text, bool all)
    {
        var found = pattern.In(text, all);
        args.Evaluator.Unsupported |= found == null;
        return found;
    }

    static FormulaValue PatternTest(FunctionArguments args)
    {
        if (Pattern(args, 2, out var text, out var error) is not { } pattern ||
            Found(args, pattern, text, false) is not { } found)
        {
            return error;
        }

        return FormulaValue.FromBoolean(found.Count > 0);
    }

    // The first there is, all of them, or the groups of the first, side by side.
    static FormulaValue PatternExtract(FunctionArguments args)
    {
        var mode = Integer(args, 2, 0);
        if (mode.IsError)
        {
            return mode;
        }

        if (Pattern(args, 3, out var text, out var error) is not { } pattern)
        {
            return error;
        }

        if (mode.Number is not (0 or 1 or 2) ||
            (mode.Number == 2 && pattern.Groups == 0) ||
            Found(args, pattern, text, mode.Number == 1) is not { } found)
        {
            return error;
        }

        if (found.Count == 0)
        {
            return Error(FormulaError.NotAvailable);
        }

        var count = mode.Number == 2 ? pattern.Groups : found.Count;
        var values = new FormulaValue[1, count];
        for (var index = 0; index < count; index++)
        {
            if (mode.Number == 2)
            {
                var group = found[0].Match.Groups[index + 1];
                values[0, index] = group.Success ? FormulaValue.FromText(group.Value) : Error(FormulaError.NotAvailable);
                continue;
            }

            values[0, index] = FormulaValue.FromText(text[found[index].From..found[index].To]);
        }

        return FormulaValue.FromArray(values);
    }

    // All that there are, or one of them, counted from the end where the number is below 0.
    static FormulaValue PatternReplace(FunctionArguments args)
    {
        var replacement = args.Text(2);
        var instance = Integer(args, 3, 0);
        if (replacement.IsError ||
            instance.IsError)
        {
            return replacement.IsError ? replacement : instance;
        }

        if (Pattern(args, 4, out var text, out var error) is not { } pattern ||
            Found(args, pattern, text, true) is not { } found)
        {
            return error;
        }

        if (instance.Number != 0)
        {
            var place = instance.Number > 0 ? instance.Number - 1 : found.Count + instance.Number;
            if (place < 0 ||
                place >= found.Count)
            {
                return FormulaValue.FromText(text);
            }

            found = [found[(int) place]];
        }

        var output = new StringBuilder();
        var writer = new PerlReplacement(replacement.Text, pattern, text, output);
        var from = 0;
        foreach (var match in found)
        {
            output.Append(text, from, match.From - from);
            if (!writer.Write(match))
            {
                return error;
            }

            from = match.To;
        }

        output.Append(text, from, text.Length - from);
        return Fitting(output.ToString());
    }
}
