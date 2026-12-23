using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A sheet's shared formulas — one written in one cell and read in many — found once for an edit, when the
/// first is asked for: a sheet can hold thousands, and each was found by walking every cell.
/// </summary>
sealed class SharedFormulas(S.Worksheet worksheet)
{
    sealed class Group
    {
        public List<S.Cell> Members { get; } = [];

        /// <summary>The formula as written, and the cell it is written in; null when none is.</summary>
        public (string Text, int Row, int Column)? Master { get; set; }
    }

    Dictionary<uint, Group>? groups;

    /// <summary>
    /// A cell's formula as text in its own cell — a shared formula's moved there from the cell it is
    /// written in — or null when it has none.
    /// </summary>
    public string? TextOf(S.Cell cell)
    {
        if (cell.CellFormula is not { } formula)
        {
            return null;
        }

        if (!string.IsNullOrEmpty(formula.Text))
        {
            return formula.Text;
        }

        if (GroupOf(cell)?.Master is not var (text, row, column))
        {
            return null;
        }

        return FormulaShifter.Shift(
            text,
            CellReference.RowOf(cell.CellReference?.Value) - row,
            CellReference.ColumnOf(cell.CellReference?.Value) - column);
    }

    /// <summary>
    /// The shared formula a cell takes part in written out in each of its cells, before the cell is changed:
    /// the others take their formula from the one it is written in, and would lose it.
    /// </summary>
    public void WriteOut(S.Cell cell)
    {
        if (GroupOf(cell) is not { } group)
        {
            return;
        }

        // Read before any is written out, which leaves the group no longer one.
        var texts = group.Members.Select(TextOf).ToList();
        groups!.Remove(cell.CellFormula!.SharedIndex!.Value);
        foreach (var (member, text) in group.Members.Zip(texts))
        {
            var formula = member.CellFormula!;
            formula.FormulaType = null;
            formula.SharedIndex = null;
            formula.Reference = null;
            formula.Text = text ?? string.Empty;
        }
    }

    Group? GroupOf(S.Cell cell)
    {
        if (IndexOf(cell) is not { } index)
        {
            return null;
        }

        return (groups ??= Read()).GetValueOrDefault(index);
    }

    static uint? IndexOf(S.Cell cell)
    {
        if (cell.CellFormula is {FormulaType.Value: var type, SharedIndex.Value: var index} &&
            type == S.CellFormulaValues.Shared)
        {
            return index;
        }

        return null;
    }

    Dictionary<uint, Group> Read()
    {
        var found = new Dictionary<uint, Group>();
        foreach (var cell in worksheet.Descendants<S.Cell>())
        {
            if (IndexOf(cell) is not { } index)
            {
                continue;
            }

            if (!found.TryGetValue(index, out var group))
            {
                found[index] = group = new();
            }

            group.Members.Add(cell);
            if (cell.CellFormula!.Text is {Length: > 0} text)
            {
                group.Master ??= (text, CellReference.RowOf(cell.CellReference?.Value), CellReference.ColumnOf(cell.CellReference?.Value));
            }
        }

        return found;
    }
}
