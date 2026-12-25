/// <summary>
/// A formula as the file stores it and as the reader types and reads it. Excel stores the functions
/// added since 2007 with a prefix — <c>_xlfn.IFS</c>, <c>_xlfn.XLOOKUP</c> — and an Excel that finds
/// one without it shows <c>#NAME?</c>; it shows them without. It writes a function's name and a cell's
/// reference in capitals, however they were typed.
///
/// A table's row is typed and shown with <c>@</c> — <c>[@Price]</c>, <c>Table1[@[Unit Price]]</c> — and
/// stored as <c>[[#This Row],[Price]]</c>: Excel reads no <c>@</c> in a file, opening <c>[@Price]</c> as
/// <c>#REF!</c> and refusing to open a file with <c>[@[Price]]</c> at all (probed over COM, Excel 16,
/// 2026-12-06). The two escape differently: typed, <c>@</c> in a column's name takes a <c>'</c> like
/// <c>[ ] # '</c>; stored, it does not.
/// </summary>
static class FormulaText
{
    // The functions Excel writes with _xlfn., among those the engine has.
    static readonly HashSet<string> prefixed =
    [
        "IFS", "IFNA", "SWITCH", "XOR", "CONCAT", "TEXTJOIN", "MAXIFS", "MINIFS", "XLOOKUP", "XMATCH",
        "RANK.EQ", "RANK.AVG", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "MODE.SNGL", "CEILING.MATH",
        "FLOOR.MATH", "ISOWEEKNUM", "DAYS", "UNICHAR", "UNICODE", "ISFORMULA", "AGGREGATE", "NUMBERVALUE",
        "UNIQUE"
    ];

    /// <summary>The formula as the file is to hold it, from what was typed (without its <c>=</c>).</summary>
    public static string ForFile(string typed)
    {
        // Read first, so a formula that cannot be read is refused rather than saved — and one whose
        // function has too few or too many arguments, which Excel refuses as it is typed (=SUM()).
        Arguments(FormulaParser.Parse(typed));
        return Rewrite(
            typed,
            _ =>
            {
                if (prefixed.Contains(_))
                {
                    return "_xlfn." + _;
                }

                return _;
            },
            Stored);
    }

    // [@Price] as the file has it, [[#This Row],[Price]]; null for a reference already spelt so.
    static string? Stored(FormulaToken token)
    {
        var table = (token.Sheet ?? string.Empty).Length;
        var brackets = token.Text[table..];
        if (!brackets.AsSpan(1).TrimStart().StartsWith('@'))
        {
            return null;
        }

        var specifier = StructuredSpecifier.Parse(brackets);
        return token.Text[..table] + ThisRow(specifier.FirstColumn, specifier.LastColumn);
    }

    /// <summary>
    /// The brackets of a reference to one row of a table, its columns <paramref name="first"/> to
    /// <paramref name="last"/> (every column where null), as the file stores them.
    /// </summary>
    public static string ThisRow(string? first, string? last)
    {
        if (first == null)
        {
            return "[#This Row]";
        }

        var columns = "[" + StoredName(first) + "]";
        if (last != null &&
            !string.Equals(first, last, StringComparison.OrdinalIgnoreCase))
        {
            columns += ":[" + StoredName(last) + "]";
        }

        return "[[#This Row]," + columns + "]";
    }

    /// <summary>A column's name as the file spells it in a structured reference: ' before [ ] # and '.</summary>
    public static string StoredName(string name) =>
        Escaped(name, "[]#'");

    // [[#This Row],[Price]] as Excel shows it, [@Price]: a name of letters and digits alone, and any other
    // in brackets of its own, [@[Unit Price]]; null for any other reference.
    static string? Shown(FormulaToken token)
    {
        var table = (token.Sheet ?? string.Empty).Length;
        var brackets = token.Text[table..];
        if (brackets.AsSpan(1).TrimStart().StartsWith('@'))
        {
            return null;
        }

        var specifier = StructuredSpecifier.Parse(brackets);
        if (specifier.Items != StructuredItems.ThisRow)
        {
            return null;
        }

        var shown = token.Text[..table] + "[@";
        if (specifier.FirstColumn is not { } first)
        {
            return shown + "]";
        }

        if (specifier.LastColumn is { } last &&
            !string.Equals(first, last, StringComparison.OrdinalIgnoreCase))
        {
            return shown + "[" + ShownName(first) + "]:[" + ShownName(last) + "]]";
        }

        if (first.All(char.IsLetterOrDigit))
        {
            return shown + first + "]";
        }

        return shown + "[" + ShownName(first) + "]]";
    }

    static string ShownName(string name) =>
        Escaped(name, "[]#'@");

    static string Escaped(string name, string special)
    {
        var builder = new StringBuilder(name.Length);
        foreach (var ch in name)
        {
            if (special.Contains(ch))
            {
                builder.Append('\'');
            }

            builder.Append(ch);
        }

        return builder.ToString();
    }

    // Every call in the tree, walked with a stack rather than by recursion, as the engine walks it.
    static void Arguments(FormulaNode root)
    {
        var pending = new Stack<FormulaNode>();
        pending.Push(root);
        while (pending.Count > 0)
        {
            switch (pending.Pop())
            {
                case CallNode call:
                    if (FormulaFunctions.TryGet(call.Name, out var function))
                    {
                        if (call.Arguments.Count < function.Least)
                        {
                            throw new FormulaSyntaxException($"{call.Name} needs more arguments than that.", 0);
                        }

                        if (call.Arguments.Count > function.Most)
                        {
                            throw new FormulaSyntaxException($"{call.Name} takes fewer arguments than that.", 0);
                        }
                    }

                    foreach (var argument in call.Arguments)
                    {
                        pending.Push(argument);
                    }

                    break;
                case UnaryNode unary:
                    pending.Push(unary.Operand);
                    break;
                case PercentNode percent:
                    pending.Push(percent.Operand);
                    break;
                case BinaryNode binary:
                    pending.Push(binary.Left);
                    pending.Push(binary.Right);
                    break;
            }
        }
    }

    /// <summary>The formula as the reader sees it in the formula bar, with its <c>=</c>.</summary>
    public static string ForDisplay(string stored)
    {
        try
        {
            return "=" + Rewrite(stored, _ => _, Shown);
        }
        catch (FormulaSyntaxException)
        {
            return "=" + stored;
        }
    }

    static string Rewrite(string formula, Func<string, string> function, Func<FormulaToken, string?> structured)
    {
        var builder = new StringBuilder(formula.Length + 8);
        var copied = 0;
        foreach (var token in FormulaLexer.Tokenize(formula))
        {
            string? replacement = null;
            var from = token.Start;
            if (token.Kind == FormulaTokenKind.Function)
            {
                replacement = function(FormulaParser.FunctionName(token.Text));
            }
            else if (token is {Kind: FormulaTokenKind.Reference, Reference: { } reference})
            {
                from = token.ReferenceStart;
                replacement = reference.Write();
            }
            else if (token.Kind == FormulaTokenKind.Boolean)
            {
                replacement = token.Text.ToUpperInvariant();
            }
            else if (token.Kind == FormulaTokenKind.Structured)
            {
                replacement = structured(token);
            }

            if (replacement == null)
            {
                continue;
            }

            builder.Append(formula, copied, from - copied);
            builder.Append(replacement);
            copied = token.Start + token.Length;
        }

        builder.Append(formula, copied, formula.Length - copied);
        return builder.ToString();
    }
}
