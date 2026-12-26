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
/// currency, <c>1 1/2</c> is 1.5 shown as a fraction, <c>3/14/2026</c> is a date, and so is <c>3/14</c>, of this
/// year, but for a cell that shows numbers, where that is a fraction as well. A cell formatted as text (<c>@</c>) keeps
/// what is typed as text. What Excel makes of each way to write an amount is in <c>TypedAmountTests</c>, and a date, a
/// time or a fraction in <c>TypedDateTests</c>.
/// </summary>
sealed record CellEntry(CellEntryKind Kind, double Number = 0, string Text = "", FormulaError Error = FormulaError.Value)
{
    /// <summary>
    /// The format typing a number implies (<c>0%</c>, <c>m/d/yyyy</c>), for a General cell to take; General itself for a
    /// date and time that no format of Excel's shows, which one that shows dates then gives way to.
    /// </summary>
    public string? ImpliedFormat { get; init; }

    public static CellEntry Read(string? typed, DateReading reading, string? formatCode = null)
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

        var amongNumbers = formatCode != null &&
                           NumberFormat.HasDigits(formatCode);

        // "=" alone, or "=" with only spaces, is text, as Excel takes it.
        if (typed.Length > 1 &&
            typed[0] is '=' or '+' &&
            !typed.AsSpan(1).IsWhiteSpace())
        {
            var formula = typed.AsSpan(1).Trim();
            if (typed[0] == '+')
            {
                // +5 typed is the number 5, as Excel reads it; +A1 is a formula.
                if (ReadAmount(typed.Trim(), amongNumbers) is { } signed)
                {
                    return signed;
                }

                // So is +1/2, a half and no day, but +1:00 and +Jan 2 can only be a time and a day, which have no sign.
                if ((formula.Contains(':') || formula.ContainsAnyInRange('A', 'z')) &&
                    DateText.Read(formula, reading) != null)
                {
                    return new(CellEntryKind.Text, Text: typed);
                }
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

        if (ReadAmount(trimmed, amongNumbers) is { } amount)
        {
            return amount;
        }

        if (DateText.Read(trimmed, reading) is { } date)
        {
            return new(CellEntryKind.Number, date.Serial)
            {
                ImpliedFormat = BuiltinNumberFormats.Code(date.Format)
            };
        }

        return new(CellEntryKind.Text, Text: typed);
    }

    // A number that is no date or time, with the format its shape asks for.
    static CellEntry? ReadAmount(string typed, bool amongNumbers)
    {
        if (FormulaCoercion.ParseAmount(typed, amongNumbers) is { } amount)
        {
            return new(CellEntryKind.Number, amount)
            {
                ImpliedFormat = AmountFormat(typed)
            };
        }

        return null;
    }

    // The first of these that a number is written with, wherever it has it, and null for a plain one, which General shows.
    // A decimal point asks for two places whatever follows it.
    static string? AmountFormat(string typed)
    {
        if (typed.IndexOf('/') is >= 0 and var slash)
        {
            if (typed.Contains('%'))
            {
                return "0.00%";
            }

            // Two digits below the line are shown as two.
            var bottom = typed.AsSpan(slash + 1).TrimStart('0');
            return bottom.Length > 1 && char.IsAsciiDigit(bottom[1]) ? "# ??/??" : "# ?/?";
        }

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
}
