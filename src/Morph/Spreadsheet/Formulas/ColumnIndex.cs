/// <summary>
/// Where each value of a column stands, so that a lookup need not go down it. It knows the cells that have
/// been worked out, and is told of the others as they are (<see cref="Add(FormulaCell)"/>): whether a
/// range has any left is <see cref="FormulaWorkbook.Settle"/>'s to say.
///
/// Excel has two ways of taking two values for the same. A lookup takes numbers to the last bit and text
/// letter by letter; a criterion, as <c>=</c> does, takes numbers to fifteen digits, text as the language
/// has it, and for a number the text that reads as it too. Each is indexed when it is first asked for.
/// </summary>
sealed class ColumnIndex(FormulaColumn column, DateSystem dateSystem)
{
    RowsByKey<double>? numbers;
    RowsByKey<string>? texts;
    RowsByKey<double>? rounded;
    RowsByKey<double>? readings;
    RowsByKey<string>? words;
    RowsByKey<string>? written;
    TextPieces? pieces;
    TextPieces? writtenPieces;
    (string Pattern, int FirstRow, int LastRow, int[] Rows) alike = ("", 0, 0, []);

    /// <summary>How many texts have been held against a pattern so far.</summary>
    public long Work { get; private set; }

    /// <summary>The rows a number stands in, to its last bit.</summary>
    public ReadOnlySpan<int> Numbers(double number, int firstRow, int lastRow) =>
        (numbers ??= Fill(new RowsByKey<double>(), AddNumber)).Rows(number, firstRow, lastRow);

    /// <summary>The rows a text stands in, letter by letter but for their case.</summary>
    public ReadOnlySpan<int> Texts(string text, int firstRow, int lastRow) =>
        (texts ??= Fill(new RowsByKey<string>(StringComparer.OrdinalIgnoreCase), AddText)).Rows(text, firstRow, lastRow);

    /// <summary>The rows a number that is the same to fifteen digits stands in.</summary>
    public ReadOnlySpan<int> Rounded(double number, int firstRow, int lastRow) =>
        (rounded ??= Fill(new RowsByKey<double>(), AddRounded)).Rows(FormulaCoercion.ToFifteenDigits(number), firstRow, lastRow);

    /// <summary>The rows a text that reads as a number stands in, to fifteen digits.</summary>
    public ReadOnlySpan<int> Readings(double number, int firstRow, int lastRow) =>
        (readings ??= Fill(new RowsByKey<double>(), AddReading)).Rows(FormulaCoercion.ToFifteenDigits(number), firstRow, lastRow);

    /// <summary>The rows a text stands in as <c>=</c> has it, an é however it is written.</summary>
    public ReadOnlySpan<int> Words(string text, int firstRow, int lastRow) =>
        (words ??= Fill(new RowsByKey<string>(StringComparer.InvariantCultureIgnoreCase), AddText)).Rows(text, firstRow, lastRow);

    /// <summary>The rows with a value that is written so, character for character, a number or a logical too.</summary>
    public ReadOnlySpan<int> Exactly(string text, int firstRow, int lastRow) =>
        (written ??= Fill(new RowsByKey<string>(StringComparer.Ordinal), AddWritten)).Rows(text, firstRow, lastRow);

    /// <summary>
    /// The rows with a value in which a text might stand somewhere as it is written, whatever its case, and with
    /// <paramref name="isPattern"/> its wildcards standing for others; false where all of them have to be looked at.
    /// </summary>
    public bool TryHold(string text, bool isPattern, int firstRow, int lastRow, out ReadOnlySpan<int> rows)
    {
        rows = [];
        if (isPattern)
        {
            // It would take the star after it for one that is looked for.
            if (text.EndsWith('~'))
            {
                return false;
            }
        }
        else
        {
            text = text.Replace("~", "~~").Replace("*", "~*").Replace("?", "~?");
        }

        writtenPieces ??= Fill(new TextPieces(), AddWritten);
        if (!writtenPieces.TryFind($"*{text}*", firstRow, lastRow, out var might))
        {
            return false;
        }

        rows = might.ToSpan();
        return true;
    }

    /// <summary>The rows with a text that matches a pattern with wildcards, or null where all of them have to be looked at.</summary>
    public int[]? Alike(string pattern, Regex regex, int firstRow, int lastRow)
    {
        if (alike.Pattern == pattern &&
            alike.FirstRow == firstRow &&
            alike.LastRow == lastRow)
        {
            return alike.Rows;
        }

        if (!Pieces.TryFind(pattern, firstRow, lastRow, out var might))
        {
            return null;
        }

        var rows = new List<int>();
        foreach (var row in might)
        {
            if (IsAlike(regex, row))
            {
                rows.Add(row);
            }
        }

        alike = (pattern, firstRow, lastRow, [.. rows]);
        return alike.Rows;
    }

    /// <summary>The first of those rows, or the last; -1 when there is none, and null on the same terms.</summary>
    public int? OneAlike(string pattern, Regex regex, int firstRow, int lastRow, bool last)
    {
        if (!Pieces.TryFind(pattern, firstRow, lastRow, out var might))
        {
            return null;
        }

        while (!might.IsEmpty)
        {
            var row = last ? might.TakeLast() : might.TakeFirst();
            if (IsAlike(regex, row))
            {
                return row;
            }
        }

        return -1;
    }

    TextPieces Pieces => pieces ??= Fill(new TextPieces(), AddText);

    bool IsAlike(Regex regex, int row)
    {
        Work++;
        return regex.IsMatch(column.Find(row)!.Value.Text);
    }

    TRows Fill<TRows>(TRows rows, Action<TRows, FormulaCell> add)
    {
        foreach (var cell in column.Cells)
        {
            if (cell.State == CellState.Computed)
            {
                add(rows, cell);
            }
        }

        return rows;
    }

    /// <summary>Takes in a cell that has just been worked out.</summary>
    public void Add(FormulaCell cell)
    {
        if (numbers != null)
        {
            AddNumber(numbers, cell);
        }

        if (texts != null)
        {
            AddText(texts, cell);
        }

        if (rounded != null)
        {
            AddRounded(rounded, cell);
        }

        if (readings != null)
        {
            AddReading(readings, cell);
        }

        if (words != null)
        {
            AddText(words, cell);
        }

        if (written != null)
        {
            AddWritten(written, cell);
        }

        if (writtenPieces != null)
        {
            AddWritten(writtenPieces, cell);
        }

        if (cell.Value.IsText)
        {
            pieces?.Add(cell.Value.Text, cell.Row);
            alike = ("", 0, 0, []);
        }
    }

    static void AddNumber(RowsByKey<double> rows, FormulaCell cell)
    {
        if (cell.Value.IsNumber)
        {
            rows.Add(cell.Value.Number, cell.Row);
        }
    }

    static void AddRounded(RowsByKey<double> rows, FormulaCell cell)
    {
        if (cell.Value.IsNumber)
        {
            rows.Add(FormulaCoercion.ToFifteenDigits(cell.Value.Number), cell.Row);
        }
    }

    void AddReading(RowsByKey<double> rows, FormulaCell cell)
    {
        if (cell.Value.IsText &&
            FormulaCoercion.ParseNumber(cell.Value.Text, dateSystem) is { } number)
        {
            rows.Add(FormulaCoercion.ToFifteenDigits(number), cell.Row);
        }
    }

    static void AddText(RowsByKey<string> rows, FormulaCell cell)
    {
        if (cell.Value.IsText)
        {
            rows.Add(cell.Value.Text, cell.Row);
        }
    }

    static void AddText(TextPieces pieces, FormulaCell cell)
    {
        if (cell.Value.IsText)
        {
            pieces.Add(cell.Value.Text, cell.Row);
        }
    }

    static void AddWritten(RowsByKey<string> rows, FormulaCell cell)
    {
        if (FormulaCoercion.ToText(cell.Value) is {IsText: true} text)
        {
            rows.Add(text.Text, cell.Row);
        }
    }

    static void AddWritten(TextPieces pieces, FormulaCell cell)
    {
        if (FormulaCoercion.ToText(cell.Value) is {IsText: true} text)
        {
            pieces.Add(text.Text, cell.Row);
        }
    }
}
