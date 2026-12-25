using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>What a workbook's formulas can name: its sheets, its tables and its defined names.</summary>
sealed class FormulaNames
{
    readonly Dictionary<string, int> sheets = [with(StringComparer.OrdinalIgnoreCase)];
    readonly Dictionary<string, FormulaTable> tables = [with(StringComparer.OrdinalIgnoreCase)];
    readonly Dictionary<(int Scope, string Name), string> names = [];

    public IEnumerable<FormulaTable> Tables => tables.Values;

    public void AddSheet(string name, int index) =>
        sheets.TryAdd(name, index);

    public void AddTable(FormulaTable table) =>
        tables.TryAdd(table.Name, table);

    /// <summary>A defined name: scope -1 for the workbook's, or the index of the sheet it is local to.</summary>
    public void AddName(int scope, string name, string formula) =>
        names.TryAdd((scope, name.ToUpperInvariant()), formula);

    public int SheetIndex(string name) =>
        sheets.GetValueOrDefault(name, -1);

    public FormulaTable? Table(string name) =>
        tables.GetValueOrDefault(name);

    /// <summary>The table a cell stands in, for a structured reference that names none.</summary>
    public FormulaTable? TableAt(int sheet, int row, int column) =>
        tables.Values.FirstOrDefault(_ => _.Sheet == sheet &&
                                          _.Range.ContainsRow(row) &&
                                          column >= _.Range.FirstColumn &&
                                          column <= _.Range.LastColumn);

    /// <summary>A defined name's formula, the sheet's own before the workbook's.</summary>
    public string? Name(int sheet, string name)
    {
        var key = name.ToUpperInvariant();
        if (names.TryGetValue((sheet, key), out var local))
        {
            return local;
        }

        return names.GetValueOrDefault((-1, key));
    }

    /// <summary>Those of a file.</summary>
    public static FormulaNames Read(WorkbookPart workbookPart)
    {
        var names = new FormulaNames();
        var index = 0;
        foreach (var element in workbookPart.Workbook?.Sheets?.Elements<S.Sheet>() ?? [])
        {
            names.AddSheet(NameOf(element, index), index);
            if (element.Id?.Value is { } id &&
                workbookPart.TryGetPartById(id, out var found) &&
                found is WorksheetPart part)
            {
                names.ReadTables(part, index);
            }

            index++;
        }

        foreach (var name in workbookPart.Workbook?.DefinedNames?.Elements<S.DefinedName>() ?? [])
        {
            if (name.Name?.Value is not { } key ||
                string.IsNullOrWhiteSpace(name.Text))
            {
                continue;
            }

            var scope = -1;
            if (name.LocalSheetId?.Value is { } local)
            {
                scope = (int) local;
            }

            names.AddName(scope, key, ExcelEscapes.Decode(name.Text));
        }

        return names;
    }

    /// <summary>A sheet's name, one it has by its place where the file gives none.</summary>
    public static string NameOf(S.Sheet element, int index) =>
        element.Name?.Value ?? $"Sheet{index + 1}";

    void ReadTables(WorksheetPart part, int sheet)
    {
        foreach (var tablePart in part.TableDefinitionParts)
        {
            if (tablePart.Table is not { } table ||
                CellReference.ParseRange(table.Reference?.Value) is not { } range ||
                (table.DisplayName?.Value ?? table.Name?.Value) is not { } name)
            {
                continue;
            }

            var columns = table.TableColumns?.Elements<S.TableColumn>()
                .Select(_ => ExcelEscapes.Decode(_.Name?.Value ?? string.Empty))
                .ToList() ?? [];
            AddTable(new(
                name,
                sheet,
                range,
                (int) (table.HeaderRowCount?.Value ?? 1),
                (int) (table.TotalsRowCount?.Value ?? 0),
                columns));
        }
    }
}
