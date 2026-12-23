/// <summary>
/// A sheet's name as Excel has it (Excel 16 over COM, 2026-11-17): what it may be, how a formula spells
/// it before its <c>!</c>, and what a formula becomes when the sheet is renamed or deleted.
/// </summary>
static class SheetNames
{
    public const int MaxLength = 31;

    static readonly Regex plain = new(@"^[\p{L}_\\][\p{L}\p{N}_.]*$", RegexOptions.CultureInvariant);
    static readonly Regex cell = new(@"^[A-Za-z]{1,3}\d+$", RegexOptions.CultureInvariant);
    static readonly Regex r1c1 = new(@"^(?=.)([Rr]\d*)?([Cc]\d*)?$", RegexOptions.CultureInvariant);

    /// <summary>
    /// The name as a formula spells it before its <c>!</c>: in quotes, with any quote in it doubled, where
    /// it could be read as something else — a space or a sign in it, a digit first, a cell's reference
    /// (<c>'A1'</c>), an R1C1 one (<c>'C'</c>, <c>'R1C1'</c>) or a logical (<c>'TRUE'</c>).
    /// </summary>
    public static string Spelled(string name)
    {
        if (!plain.IsMatch(name) ||
            cell.IsMatch(name) ||
            r1c1.IsMatch(name) ||
            name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
        {
            return $"'{Doubled(name)}'";
        }

        return name;
    }

    /// <summary>
    /// Why a name can't be a sheet's, as Excel refuses it, or null when it can: blank, longer than 31
    /// characters, holding <c>\ / ? * [ ] :</c>, starting or ending with an apostrophe, History (which
    /// Excel keeps for itself), or another sheet's, whatever its capitals.
    /// </summary>
    public static string? Problem(string name, IEnumerable<string> others)
    {
        if (name.Length == 0)
        {
            return "A sheet's name can't be blank.";
        }

        if (name.Length > MaxLength)
        {
            return $"A sheet's name can be no longer than {MaxLength} characters.";
        }

        if (name.IndexOfAny(['\\', '/', '?', '*', '[', ']', ':']) >= 0)
        {
            return "A sheet's name can't hold \\ / ? * [ ] or :.";
        }

        if (name.StartsWith('\'') ||
            name.EndsWith('\''))
        {
            return "A sheet's name can't start or end with an apostrophe.";
        }

        if (name.Equals("History", StringComparison.OrdinalIgnoreCase))
        {
            return "History is a name Excel keeps for itself.";
        }

        if (others.Contains(name, StringComparer.OrdinalIgnoreCase))
        {
            return "That name is already taken. Try a different one.";
        }

        return null;
    }

    /// <summary>The name a new sheet takes: Sheet1, Sheet2 and on, the first no sheet has, whatever its capitals.</summary>
    public static string Next(IEnumerable<string> names)
    {
        var taken = names.ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var number = 1;; number++)
        {
            var name = "Sheet" + number.ToString(CultureInfo.InvariantCulture);
            if (!taken.Contains(name))
            {
                return name;
            }
        }
    }

    /// <summary>
    /// The first and last sheets of a reference to the same cells of each sheet from one to another,
    /// <c>Jan:Mar!A1</c>, or null where it is to one sheet's.
    /// </summary>
    public static (string First, string Last)? Ends(FormulaToken token)
    {
        if (token is {Kind: FormulaTokenKind.Reference or FormulaTokenKind.Name, Sheet: { } sheets} &&
            sheets.IndexOf(':') is > 0 and var colon)
        {
            return (sheets[..colon], sheets[(colon + 1)..]);
        }

        return null;
    }

    /// <summary>Whether a formula makes such a reference.</summary>
    public static bool Ranged(string formula)
    {
        var found = false;
        if (formula.Contains('!') &&
            formula.Contains(':'))
        {
            FormulaRewriter.Rewrite(formula, _ =>
            {
                found |= Ends(_) != null;
                return null;
            });
        }

        return found;
    }

    // Both in one pair of quotes where either needs them, 'Jan:Mar 24'!A1, and one sheet alone by its name.
    static string Spelled(string first, string last)
    {
        if (Same(first, last))
        {
            return Spelled(first);
        }

        if (Spelled(first) == first &&
            Spelled(last) == last)
        {
            return $"{first}:{last}";
        }

        return $"'{Doubled(first)}:{Doubled(last)}'";
    }

    static string Doubled(string name) =>
        name.Replace("'", "''", StringComparison.Ordinal);

    static bool Same(string? name, string other) =>
        string.Equals(name, other, StringComparison.OrdinalIgnoreCase);

    // How much of a token is the sheet's name before its !, which a name's own text does not hold.
    static int Qualifier(FormulaToken token)
    {
        if (token.Kind == FormulaTokenKind.Reference)
        {
            return token.ReferenceStart - token.Start - 1;
        }

        return token.Length - token.Text.Length - 1;
    }

    /// <summary>
    /// A formula with every reference to the sheet, and every name qualified by it, spelling its new name.
    /// Text in quotes is text, and stays as it was.
    /// </summary>
    public static string Renamed(string formula, string old, string name) =>
        FormulaRewriter.Rewrite(formula, token =>
        {
            if (Ends(token) is var (first, last))
            {
                if (!Same(first, old) &&
                    !Same(last, old))
                {
                    return null;
                }

                return (token.Start, Qualifier(token), Spelled(Now(first), Now(last)));
            }

            if (token.Kind is not (FormulaTokenKind.Reference or FormulaTokenKind.Name) ||
                !Same(token.Sheet, old))
            {
                return null;
            }

            return (token.Start, Qualifier(token), Spelled(name));

            string Now(string end)
            {
                if (Same(end, old))
                {
                    return name;
                }

                return end;
            }
        });

    /// <summary>
    /// A formula with every reference to a deleted sheet, a name qualified by it, and a structured
    /// reference to one of its tables, made <c>#REF!</c> whole — the sheet's name with it, as Excel
    /// writes <c>Data!A1*2</c> as <c>#REF!*2</c> once Data is gone. A range of sheets that it was an end of
    /// ends at the sheet next to it.
    /// </summary>
    /// <param name="formula">The formula.</param>
    /// <param name="sheet">The sheet deleted.</param>
    /// <param name="tables">The tables that were on it.</param>
    /// <param name="sheets">The workbook's sheets in order, the one deleted among them.</param>
    public static string Deleted(string formula, string sheet, ISet<string> tables, IReadOnlyList<string> sheets) =>
        FormulaRewriter.Rewrite(formula, token =>
        {
            if (Ends(token) is var (first, last) &&
                !Same(first, last) &&
                (Same(first, sheet) || Same(last, sheet)))
            {
                return (token.Start, Qualifier(token), Inwards(first, last, sheet, sheets));
            }

            var gone = token.Kind switch
            {
                FormulaTokenKind.Reference or FormulaTokenKind.Name => Same(token.Sheet, sheet),
                FormulaTokenKind.Structured => token.Sheet != null && tables.Contains(token.Sheet),
                _ => false
            };
            if (!gone)
            {
                return null;
            }

            return (token.Start, token.Length, "#REF!");
        });

    /// <summary>
    /// A formula once a sheet has been moved. It names sheets by name, and only a range of them that the sheet
    /// was an end of, and was moved past the other end of, is written anew: it ends at the sheet that was next
    /// to it.
    /// </summary>
    /// <param name="formula">The formula.</param>
    /// <param name="sheet">The sheet moved.</param>
    /// <param name="before">The workbook's sheets in the order they were in.</param>
    /// <param name="after">The order they are in.</param>
    public static string Moved(string formula, string sheet, IReadOnlyList<string> before, IReadOnlyList<string> after) =>
        FormulaRewriter.Rewrite(formula, token =>
        {
            if (Ends(token) is not var (first, last) ||
                (!Same(first, sheet) && !Same(last, sheet)) ||
                Place(before, first) < Place(before, last) == Place(after, first) < Place(after, last))
            {
                return null;
            }

            return (token.Start, Qualifier(token), Inwards(first, last, sheet, before));
        });

    // A range of sheets without the sheet that was one end of it, as a formula spells it.
    static string Inwards(string first, string last, string sheet, IReadOnlyList<string> sheets)
    {
        if (Same(first, sheet))
        {
            return Spelled(Beside(first, last), last);
        }

        return Spelled(first, Beside(last, first));

        string Beside(string end, string other)
        {
            var to = Place(sheets, other);
            if (to < 0)
            {
                return other;
            }

            var from = Place(sheets, end);
            return sheets[from + Math.Sign(to - from)];
        }
    }

    static int Place(IReadOnlyList<string> sheets, string name)
    {
        for (var index = 0; index < sheets.Count; index++)
        {
            if (Same(name, sheets[index]))
            {
                return index;
            }
        }

        return -1;
    }
}
