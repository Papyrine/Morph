/// <summary>
/// How much of a formula's text is one number, name or reference: each gives the length of what starts at a
/// place, or 0 where nothing of the kind does. Only the spelling is looked at, so <c>ZZZ1</c> is a cell here,
/// and <see cref="FormulaReference.Parse"/> says that no sheet has it.
/// </summary>
/// <remarks>
/// Loops and not regular expressions, which allocate a match and its groups for every token. A Regex also has
/// working memory for one thread at a time, so that workbooks worked out side by side allocated half as much again.
/// </remarks>
static class FormulaScanner
{
    /// <summary><c>12</c>, <c>1.5</c>, <c>1.</c> or <c>.5</c>, each perhaps with an exponent: <c>1E+5</c>.</summary>
    public static int Number(string text, int start)
    {
        var whole = Digits(text, start);
        var end = start + whole;
        if (Is(text, end, '.'))
        {
            var decimals = Digits(text, end + 1);
            if (whole + decimals == 0)
            {
                return 0;
            }

            end += 1 + decimals;
        }

        if (end == start)
        {
            return 0;
        }

        // An E without digits after it is not the number's.
        if (Is(text, end, 'e') ||
            Is(text, end, 'E'))
        {
            var exponent = end + 1;
            if (Is(text, exponent, '+') ||
                Is(text, exponent, '-'))
            {
                exponent++;
            }

            var digits = Digits(text, exponent);
            if (digits > 0)
            {
                end = exponent + digits;
            }
        }

        return end - start;
    }

    /// <summary>A name: of a function, a table, a sheet that needs no quotes or what the workbook defines.</summary>
    public static int Name(string text, int start)
    {
        if (start >= text.Length ||
            (!char.IsLetter(text[start]) && text[start] is not ('_' or '\\')))
        {
            return 0;
        }

        var end = start + 1;
        while (end < text.Length &&
               IsInName(text[end]))
        {
            end++;
        }

        return end - start;
    }

    /// <summary>One cell, or two with a colon between them: <c>$B$2</c>, <c>A1:C9</c>.</summary>
    public static int Cells(string text, int start, bool afterSheet = false)
    {
        var pair = Pair(text, start, Cell, afterSheet);
        if (pair > 0)
        {
            return pair;
        }

        // The cell alone, also where a colon and something else come after it: A1:LOG10(5).
        var cell = Cell(text, start);
        if (cell > 0 &&
            Ends(text, start + cell, afterSheet))
        {
            return cell;
        }

        return 0;
    }

    /// <summary>Whole columns: <c>A:$C</c>.</summary>
    public static int Columns(string text, int start, bool afterSheet = false) =>
        Pair(text, start, Column, afterSheet);

    /// <summary>Whole rows: <c>3:$5</c>.</summary>
    public static int Rows(string text, int start, bool afterSheet = false) =>
        Pair(text, start, Row, afterSheet);

    /// <summary>What can come after <c>Sheet!</c> other than a name: a reference of any kind, or <c>#REF!</c>.</summary>
    public static int AfterSheet(string text, int start)
    {
        var cells = Cells(text, start, true);
        if (cells > 0)
        {
            return cells;
        }

        var columns = Columns(text, start, true);
        if (columns > 0)
        {
            return columns;
        }

        var rows = Rows(text, start, true);
        if (rows > 0)
        {
            return rows;
        }

        const string gone = "#REF!";
        if (text.AsSpan(start).StartsWith(gone, StringComparison.OrdinalIgnoreCase) &&
            Ends(text, start + gone.Length, true))
        {
            return gone.Length;
        }

        return 0;
    }

    // Two of the same with a colon between them.
    static int Pair(string text, int start, Func<string, int, int> one, bool afterSheet)
    {
        var first = one(text, start);
        var colon = start + first;
        if (first == 0 ||
            !Is(text, colon, ':'))
        {
            return 0;
        }

        var last = one(text, colon + 1);
        if (last == 0 ||
            !Ends(text, colon + 1 + last, afterSheet))
        {
            return 0;
        }

        return first + 1 + last;
    }

    static int Cell(string text, int start)
    {
        var column = Column(text, start);
        if (column == 0)
        {
            return 0;
        }

        var row = Row(text, start + column);
        if (row == 0)
        {
            return 0;
        }

        return column + row;
    }

    // One to three letters, perhaps after a $.
    static int Column(string text, int start)
    {
        var letters = AfterDollar(text, start);
        var end = letters;
        while (end < text.Length &&
               char.IsAsciiLetter(text[end]))
        {
            end++;
        }

        if (end - letters is 0 or > 3)
        {
            return 0;
        }

        return end - start;
    }

    // One to seven digits, perhaps after a $.
    static int Row(string text, int start)
    {
        var digits = AfterDollar(text, start);
        var count = Digits(text, digits);
        if (count is 0 or > 7)
        {
            return 0;
        }

        return digits + count - start;
    }

    // Whether a reference can end here. One that goes on is a name (A1B), a function (LOG10) or a sheet (A1!B2).
    static bool Ends(string text, int index, bool afterSheet) =>
        index == text.Length ||
        (!IsInName(text[index]) &&
         text[index] is not ('(' or '[') &&
         (afterSheet || text[index] != '!'));

    static bool IsInName(char ch) =>
        char.IsLetter(ch) ||
        char.IsNumber(ch) ||
        ch is '_' or '.' or '\\' or '?';

    static int AfterDollar(string text, int index)
    {
        if (Is(text, index, '$'))
        {
            return index + 1;
        }

        return index;
    }

    static int Digits(string text, int start)
    {
        var end = start;
        while (end < text.Length &&
               char.IsAsciiDigit(text[end]))
        {
            end++;
        }

        return end - start;
    }

    static bool Is(string text, int index, char ch) =>
        index < text.Length &&
        text[index] == ch;
}
