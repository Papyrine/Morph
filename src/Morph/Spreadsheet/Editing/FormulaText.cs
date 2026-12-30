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
///
/// The <c>@</c> of any other place is for one value of several (<see cref="FormulaNarrowing"/>). A file has none:
/// a formula typed that could have come to more is kept as an array formula, in which <c>@A1:A5</c> is
/// <c>_xlfn.SINGLE(A1:A5)</c>, and any other is kept as an older Excel had it, where <c>LEN(A1:A5)</c> is what is
/// typed <c>LEN(@A1:A5)</c>. The cells that a formula fills, <c>A1#</c>, are <c>_xlfn.ANCHORARRAY(A1)</c>.
/// </summary>
static class FormulaText
{
    const string parameter = "_xlpm.";

    // The same where a LAMBDA can be asked without it: LAMBDA(x,[y],x).
    const string optional = "_xlop.";

    // A function that is given to another by its name: BYROW(A1:B5,SUM).
    const string given = "_xleta.";

    /// <summary>
    /// The formula as the file is to hold it, from what was typed (without its <c>=</c>), and whether Excel 365 keeps
    /// it as an array formula.
    /// </summary>
    public static (string Text, bool IsArray) ForFile(string typed, FormulaNames names, int sheet)
    {
        // Read first, so a formula that cannot be read is refused rather than saved — and one whose
        // function has too few or too many arguments, which Excel refuses as it is typed (=SUM()).
        var places = Places();
        var formula = FormulaParser.Parse(typed, places);
        Arguments(formula);
        var parameters = Parameters(places.Keys, out var optionals);
        if (Between(typed, places, parameters) is { } between)
        {
            // Read afresh, as what was typed is no longer what the places above are of
            // ReSharper disable once TailRecursiveCall
            return ForFile(between, names, sheet);
        }

        var isArray = FormulaNarrowing.IsArray(formula, names, sheet);
        var implied = new HashSet<FormulaNode>(ReferenceEqualityComparer.Instance);
        if (!isArray)
        {
            implied.UnionWith(FormulaNarrowing.Of(formula, names, sheet).Implied);
        }

        var changes = Changes(typed, _ => _.Prefix + _.Name, Stored);
        foreach (var (node, (start, end)) in places)
        {
            switch (node)
            {
                case UnaryNode {Operator: "@"} when typed[start] == '@' && implied.Contains(node) && typed[(start + 1)..].TrimStart()[0] != '(':
                    changes.Add((start, 1, string.Empty));
                    break;
                case UnaryNode {Operator: "@"} when typed[start] == '@':
                    changes.Add((start, 1, "_xlfn.SINGLE("));
                    changes.Add((end, 0, ")"));
                    break;
                case CallNode {Name: "ANCHORARRAY"} when typed[end - 1] == '#':
                    changes.Add((start, 0, "_xlfn.ANCHORARRAY("));
                    changes.Add((end - 1, 1, ")"));
                    break;
                case NameNode {Sheet: null, Name: var name} when parameters.Contains(name):
                    changes.Add((start, 0, parameter));
                    break;

                // LET(f,LAMBDA(x,x+1),f(4)), where Excel has no function of that name.
                case CallNode call when parameters.Contains(call.Name) && ExcelFunction.Find(call.Name) == null:
                    changes.Add((start, 0, parameter));
                    break;
                case StructuredNode when Parameter(node) is var (name, _) && optionals.Contains(node):
                    changes.Add((start, end - start, optional + name));
                    break;
                case NameNode name when IsFunction(name, names, sheet):
                    changes.Add((start, name.Name.Length, given + name.Name.ToUpperInvariant()));
                    break;
                case NameNode {Sheet: null, Name: var name} when names.Name(sheet, name) == null && names.Table(name) != null:
                    changes.Add((end, 0, "[]"));
                    break;
            }
        }

        return (Rewritten(typed, changes), isArray);
    }

    // The formula with the names a file has where x:y, which reads as columns, is of two that a LET gives; null where
    // there is none.
    static string? Between(string typed, Dictionary<FormulaNode, (int Start, int End)> places, HashSet<string> parameters)
    {
        var changes = new List<(int Start, int Length, string Text)>();
        foreach (var (node, (start, end)) in places)
        {
            if (node is ReferenceNode &&
                typed[start..end].Split(':') is [var first, var last] &&
                parameters.Contains(first) &&
                parameters.Contains(last))
            {
                changes.Add((start, end - start, parameter + first + ":" + parameter + last));
            }
        }

        return changes.Count == 0 ? null : Rewritten(typed, changes);
    }

    static Dictionary<FormulaNode, (int Start, int End)> Places() =>
        new(ReferenceEqualityComparer.Instance);

    // The names that a formula's LETs and LAMBDAs give, which a file has with a prefix.
    static HashSet<string> Parameters(IEnumerable<FormulaNode> nodes, out HashSet<FormulaNode> optionals)
    {
        optionals = new(ReferenceEqualityComparer.Instance);
        var parameters = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var call in nodes.OfType<CallNode>())
        {
            var step = call.Name switch
            {
                "LET" => 2,
                "LAMBDA" => 1,
                _ => 0
            };
            for (var index = 0; step > 0 && index < call.Arguments.Count - 1; index += step)
            {
                if (Parameter(call.Arguments[index]) is not var (name, isOptional))
                {
                    continue;
                }

                parameters.Add(name);
                if (isOptional)
                {
                    optionals.Add(call.Arguments[index]);
                }
            }
        }

        return parameters;
    }

    /// <summary>
    /// The name that a LET or a LAMBDA gives in one of its places, without a prefix, and whether a LAMBDA can be asked
    /// without it: <c>[y]</c> as it is typed, <c>_xlop.y</c> in a file. Null where there is something else.
    /// </summary>
    public static (string Name, bool IsOptional)? Parameter(FormulaNode node) =>
        node switch
        {
            NameNode {Sheet: null, Name: var name} => (WithoutPrefix(name), name.StartsWith(optional, StringComparison.OrdinalIgnoreCase)),
            StructuredNode {Table: "", Specifier: {Items: StructuredItems.Data, FirstColumn: { } name, LastColumn: var last}} when last == name => (name, true),
            _ => null
        };

    /// <summary>A name that a LET or a LAMBDA gives, or a function's that is given by its name, as it is typed.</summary>
    public static string WithoutPrefix(string name)
    {
        foreach (var prefix in (ReadOnlySpan<string>) [parameter, optional, given])
        {
            if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                return name[prefix.Length..];
            }
        }

        return name;
    }

    /// <summary>Whether a name is a function's, given to another as it is: the SUM of <c>BYROW(A1:B5,SUM)</c>.</summary>
    public static bool IsFunction(NameNode node, FormulaNames names, int sheet) =>
        node.Sheet == null &&
        (node.Name.StartsWith(given, StringComparison.OrdinalIgnoreCase) ||
         (ExcelFunction.Find(node.Name.ToUpperInvariant()) != null &&
          names.Name(sheet, node.Name) == null &&
          names.Table(node.Name) == null));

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

        // Stock[], which is all there is in a table and is typed without the brackets.
        if (table > 0 &&
            brackets == "[]")
        {
            return token.Text[..table];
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
                    Named(call);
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
                case InvokeNode invoke:
                    pending.Push(invoke.Function);
                    foreach (var argument in invoke.Arguments)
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

    // The names that a LET or a LAMBDA gives have to be names, each another, and a LET has something after the last.
    static void Named(CallNode call)
    {
        var step = call.Name switch
        {
            "LET" => 2,
            "LAMBDA" => 1,
            _ => 0
        };
        if (step == 0)
        {
            return;
        }

        if (step == 2 &&
            call.Arguments.Count % 2 == 0)
        {
            throw new FormulaSyntaxException("LET needs a value for each name, and something to work out after them.", 0);
        }

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var index = 0; index < call.Arguments.Count - 1; index += step)
        {
            if (Parameter(call.Arguments[index]) is not var (name, isOptional) ||
                (isOptional && step == 2) ||
                name.Contains('.') ||
                !seen.Add(name))
            {
                throw new FormulaSyntaxException($"{call.Name} needs a name of its own for each value.", 0);
            }
        }
    }

    /// <summary>An array formula as the reader sees it in the formula bar, with its <c>=</c>.</summary>
    public static string ForDisplay(string stored) =>
        ForDisplay(stored, _ => []);

    /// <summary>The same of an ordinary formula, with an <c>@</c> where it takes one value of several.</summary>
    public static string ForDisplay(string stored, FormulaNames names, int sheet) =>
        ForDisplay(stored, _ => FormulaNarrowing.Of(_, names, sheet).Narrowed);

    static string ForDisplay(string stored, Func<FormulaNode, List<FormulaNode>> narrowed)
    {
        List<(int Start, int Length, string Text)> changes;
        try
        {
            changes = Changes(stored, _ => _.Name, Shown);
        }
        catch (FormulaSyntaxException)
        {
            return "=" + stored;
        }

        var places = Places();
        try
        {
            foreach (var node in narrowed(FormulaParser.Parse(stored, places)))
            {
                changes.Add((places[node].Start, 0, "@"));
            }
        }
        catch (FormulaSyntaxException)
        {
            // One that has a union or an intersection in it.
            return "=" + Rewritten(stored, changes);
        }

        foreach (var (node, (start, end)) in places)
        {
            switch (node)
            {
                case UnaryNode {Operator: "@", Operand: var operand} when stored[start] != '@':
                    changes.RemoveAll(_ => _.Start == start && _.Length > 0);
                    var open = stored.IndexOf('(', start);

                    // SINGLE(A1+A2), which is not @A1+A2.
                    if (operand is BinaryNode {Operator: not ":", Bracketed: false})
                    {
                        changes.Add((start, open - start, "@"));
                        break;
                    }

                    changes.Add((start, open + 1 - start, "@"));
                    changes.Add((end - 1, 1, string.Empty));
                    break;
                case CallNode {Name: "ANCHORARRAY"} when stored[end - 1] == ')':
                    changes.RemoveAll(_ => _.Start == start && _.Length > 0);
                    changes.Add((start, stored.IndexOf('(', start) + 1 - start, string.Empty));
                    changes.Add((end - 1, 1, "#"));
                    break;
                case NameNode {Sheet: null, Name: var name} when WithoutPrefix(name) is var bare && bare.Length < name.Length:
                    changes.Add((start, name.Length, Parameter(node) is {IsOptional: true} ? $"[{bare}]" : bare));
                    break;
                case CallNode when stored.AsSpan(start).StartsWith(parameter, StringComparison.OrdinalIgnoreCase):
                    changes.Add((start, parameter.Length, string.Empty));
                    break;
            }
        }

        return "=" + Rewritten(stored, changes);
    }

    // What of a formula's text is to be replaced, from where, how many characters and by what.
    static List<(int Start, int Length, string Text)> Changes(string formula, Func<ExcelFunction, string> function, Func<FormulaToken, string?> structured)
    {
        var changes = new List<(int Start, int Length, string Text)>();
        foreach (var token in FormulaLexer.Tokenize(formula))
        {
            string? replacement = null;
            var from = token.Start;
            if (token.Kind == FormulaTokenKind.Function)
            {
                // One that Excel has not got is an add-in's or the workbook's own, and stays as it is written.
                replacement = ExcelFunction.Find(FormulaParser.FunctionName(token.Text)) is { } known ? function(known) : null;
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

            if (replacement != null)
            {
                changes.Add((from, token.Start + token.Length - from, replacement));
            }
        }

        return changes;
    }

    // Those made, what is put in at a place before what is replaced there.
    static string Rewritten(string formula, List<(int Start, int Length, string Text)> changes)
    {
        var builder = new StringBuilder(formula.Length + 8);
        var copied = 0;
        foreach (var (start, length, text) in changes.OrderBy(_ => _.Start).ThenBy(_ => Math.Min(_.Length, 1)))
        {
            builder.Append(formula, copied, start - copied);
            builder.Append(text);
            copied = start + length;
        }

        builder.Append(formula, copied, formula.Length - copied);
        return builder.ToString();
    }
}
