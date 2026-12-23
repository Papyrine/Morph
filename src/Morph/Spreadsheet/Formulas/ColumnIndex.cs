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

    RowsByKey<TKey> Fill<TKey>(RowsByKey<TKey> rows, Action<RowsByKey<TKey>, FormulaCell> add)
        where TKey : notnull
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
}
