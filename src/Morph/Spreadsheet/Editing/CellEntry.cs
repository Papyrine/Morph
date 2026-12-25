/// <summary>What is typed into a cell is read as.</summary>
enum CellEntryKind
{
    /// <summary>Nothing: the cell's content is cleared, its formatting kept.</summary>
    Clear,
    Number,
    Text,
    Boolean,
    Error,
    Formula
}

/// <summary>
/// What a cell is to hold, read from what was typed into it the way Excel reads typing: <c>=</c> starts a
/// formula, <c>'</c> keeps what follows as text, <c>TRUE</c> is a logical, <c>#N/A</c> an error, and
/// anything that reads as a number is one — with the format the typing implies, where the cell has
/// none of its own: <c>50%</c> is 0.5 shown as a percentage, <c>$1,200</c> is 1200 shown as
/// currency, <c>3/14/2026</c> is a date. A cell formatted as text (<c>@</c>) keeps what is typed as text. What
/// Excel makes of each way to write an amount is in <c>TypedAmountTests</c>.
/// </summary>
sealed record CellEntry(CellEntryKind Kind, double Number = 0, string Text = "", FormulaError Error = FormulaError.Value)
{
    /// <summary>The format typing a number implies (<c>0%</c>, <c>m/d/yyyy</c>), for a General cell to take.</summary>
    public string? ImpliedFormat { get; init; }

    public static CellEntry Read(string? typed, DateSystem dateSystem, string? formatCode = null)
    {
        if (string.IsNullOrEmpty(typed))
        {
            return new(CellEntryKind.Clear);
        }

        if (typed.StartsWith('\''))
        {
            return new(CellEntryKind.Text, Text: typed[1..]);
        }

        if (formatCode == "@")
        {
            return new(CellEntryKind.Text, Text: typed);
        }

        // "=" alone, or "=" with only spaces, is text, as Excel takes it.
        if (typed.Length > 1 &&
            typed[0] is '=' or '+' &&
            !typed.AsSpan(1).IsWhiteSpace())
        {
            var formula = typed.AsSpan(1).Trim();
            // +5 typed is the number 5, as Excel reads it; +A1 is a formula.
            if (typed[0] == '+' &&
                ReadNumber(formula.ToString(), dateSystem) is { } signed)
            {
                return signed;
            }

            return new(CellEntryKind.Formula, Text: formula.ToString());
        }

        var trimmed = typed.Trim();
        if (trimmed.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
        {
            return new(CellEntryKind.Boolean, 1);
        }

        if (trimmed.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
        {
            return new(CellEntryKind.Boolean);
        }

        // #SPILL! typed is text, as Excel has it, and so is #CALC!: a formula alone comes to one.
        if (FormulaErrors.TryParse(trimmed, out var error) &&
            error is not (FormulaError.Spill or FormulaError.Calc))
        {
            return new(CellEntryKind.Error, Error: error);
        }

        return ReadNumber(trimmed, dateSystem) ??
               new CellEntry(CellEntryKind.Text, Text: typed);
    }

    // A number, a date or a time, with the format its shape asks for.
    static CellEntry? ReadNumber(string typed, DateSystem dateSystem)
    {
        if (FormulaCoercion.ParseAmount(typed) is { } amount)
        {
            return new(CellEntryKind.Number, amount)
            {
                ImpliedFormat = AmountFormat(typed)
            };
        }

        if (FormulaCoercion.ParseDate(typed, dateSystem) is { } serial)
        {
            return new(CellEntryKind.Number, serial)
            {
                ImpliedFormat = DateFormat(typed)
            };
        }

        return null;
    }

    // The first of these that a number is written with, wherever it has it, and null for a plain one, which General shows.
    // A decimal point asks for two places whatever follows it.
    static string? AmountFormat(string typed)
    {
        if (typed.Contains('E', StringComparison.OrdinalIgnoreCase))
        {
            return "0.00E+00";
        }

        var hasPoint = typed.Contains('.');
        if (typed.Contains('%'))
        {
            return hasPoint ? "0.00%" : "0%";
        }

        // Excel's own for money, which shows an amount owed in red and in brackets.
        if (typed.Contains('$'))
        {
            return BuiltinNumberFormats.Code(hasPoint ? 8 : 6);
        }

        if (typed.Contains(','))
        {
            return hasPoint ? "#,##0.00" : "#,##0";
        }

        return null;
    }

    static string DateFormat(string typed)
    {
        // AM and PM can be written A and P.
        var hasHalf = char.IsAsciiLetter(typed[^1]);
        if (FormulaCoercion.ParseTime(typed) is { } time)
        {
            if (hasHalf)
            {
                return "h:mm AM/PM";
            }

            // Hours past a day are a length of time: 25:00 shows as 25:00:00.
            if (time >= 1)
            {
                return "[h]:mm:ss";
            }

            if (typed.Contains('.'))
            {
                return "mm:ss.0";
            }

            return "h:mm";
        }

        if (hasHalf ||
            typed.Contains(':'))
        {
            return "m/d/yyyy h:mm";
        }

        return "m/d/yyyy";
    }
}
