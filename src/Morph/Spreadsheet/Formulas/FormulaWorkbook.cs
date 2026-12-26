using S = OfficeOpenXml.Spreadsheet;

/// <summary>
/// A workbook's cells, tables and defined names, worked out as Excel works them out: every formula from
/// the values it reads, the cells it reads first. What the file cached is kept beside each value
/// (<see cref="FormulaCell.Cached"/>), so a formula the engine cannot work out — a function it lacks,
/// a data table — keeps the value Excel last gave it, and says so (<see cref="NeedsExcel"/>).
///
/// The order is found before anything is worked out, by walking the references each formula makes,
/// without recursion: a running balance down a check register is a chain thousands of cells long, and
/// the browser's WebAssembly stack is small. A reference the walk cannot see ahead of time — what
/// OFFSET or INDIRECT makes — is worked out when it is read, to a bounded depth. A circular reference
/// keeps the value its cell had, as Excel's does with iteration off (and Excel then warns).
/// </summary>
sealed partial class FormulaWorkbook(DateTime now, CultureInfo? culture = null)
{
    Dictionary<string, FormulaNode?> parsed = [with(StringComparer.Ordinal)];
    List<FormulaSheet> sheets = [];

    public IReadOnlyList<FormulaSheet> Sheets => sheets;

    /// <summary>What its formulas can name.</summary>
    public FormulaNames Names { get; private init; } = new();

    public IEnumerable<FormulaTable> Tables => Names.Tables;

    /// <summary>What TODAY and NOW say.</summary>
    public DateTime Now { get; } = now;

    /// <summary>The day the workbook counts its date serials from, which every date function reads them by.</summary>
    public DateSystem DateSystem { get; init; }

    /// <summary>What a date written as text is read by.</summary>
    public DateReading DateReading => new(DateSystem, Now.Year);

    /// <summary>Whether the workbook is worked out only when Excel is asked to.</summary>
    public bool IsManual { get; init; }

    /// <summary>The culture TEXT's format codes are read in, as the grid shows them.</summary>
    public CultureInfo Culture { get; } = culture ?? CultureInfo.InvariantCulture;

    /// <summary>
    /// Whether some formula was left at the value the file had, because the engine cannot work it out:
    /// the file then asks Excel to work everything out again when it opens (<c>fullCalcOnLoad</c>).
    /// </summary>
    public bool NeedsExcel { get; private set; }

    /// <summary>The last row that any sheet has a cell in.</summary>
    public int MaxRow => sheets.Max(_ => _ == beside ? 0 : _.MaxRow);

    /// <summary>The last column that any sheet has a cell in.</summary>
    public int MaxColumn => sheets.Max(_ => _ == beside ? 0 : _.MaxColumn);

    // A sheet that is not the workbook's, after those that are.
    FormulaSheet? beside;

    /// <summary>
    /// The sheet that what formulas make of whole columns is kept in (<see cref="RangeMemory.Derived"/>), so that it is
    /// read as cells are. No formula can name it, and nothing is written of it.
    /// </summary>
    public FormulaSheet Beside
    {
        get
        {
            if (beside == null)
            {
                beside = new(string.Empty, sheets.Count);
                sheets.Add(beside);
            }

            return beside;
        }
    }

    /// <summary>Empties that sheet.</summary>
    public void ForgetBeside()
    {
        if (beside != null)
        {
            beside = sheets[beside.Index] = new(string.Empty, beside.Index);
        }
    }

    /// <summary>How many sheets the workbook has.</summary>
    public int SheetCount => beside == null ? sheets.Count : sheets.Count - 1;

    public FormulaSheet AddSheet(string name)
    {
        var sheet = new FormulaSheet(name, sheets.Count);
        sheets.Add(sheet);
        Names.AddSheet(name, sheet.Index);
        return sheet;
    }

    public void AddTable(FormulaTable table) =>
        Names.AddTable(table);

    /// <summary>A defined name: scope -1 for the workbook's, or the index of the sheet it is local to.</summary>
    public void AddName(int scope, string name, string formula) =>
        Names.AddName(scope, name, formula);

    public int SheetIndex(string name) =>
        Names.SheetIndex(name);

    public FormulaTable? Table(string name) =>
        Names.Table(name);

    /// <summary>The table a cell stands in, for a structured reference that names none.</summary>
    public FormulaTable? TableAt(int sheet, int row, int column) =>
        Names.TableAt(sheet, row, column);

    /// <summary>A defined name's formula, the sheet's own before the workbook's.</summary>
    public string? Name(int sheet, string name) =>
        Names.Name(sheet, name);

    /// <summary>A formula's tree, read once however many cells hold the same text; null when it cannot be read.</summary>
    public FormulaNode? Parse(string formula)
    {
        if (parsed.TryGetValue(formula, out var known))
        {
            return known;
        }

        FormulaNode? node;
        try
        {
            node = FormulaParser.Parse(formula);
        }
        catch (FormulaSyntaxException)
        {
            node = null;
        }

        parsed[formula] = node;
        return node;
    }

    // What REGEXTEST and the like have looked for, by whether that goes by case and by what texts it was looked for in.
    readonly Dictionary<(string Text, bool IgnoreCase, bool HasPairs), PerlPattern> patterns = [];

    /// <summary>A regular expression, read once for as long as formulas look for few others in between.</summary>
    public PerlPattern Pattern(string text, bool ignoreCase, bool hasPairs)
    {
        var key = (text, ignoreCase, hasPairs);
        if (patterns.TryGetValue(key, out var known))
        {
            return known;
        }

        if (patterns.Count == 64)
        {
            patterns.Clear();
        }

        return patterns[key] = PerlPattern.Read(text, ignoreCase, hasPairs);
    }

    public FormulaCell? Cell(int sheet, int row, int column)
    {
        if (sheet < 0 ||
            sheet >= sheets.Count)
        {
            return null;
        }

        return sheets[sheet].Find(row, column);
    }

    public bool RowHidden(int sheet, int row) =>
        sheet >= 0 &&
        sheet < sheets.Count &&
        sheets[sheet].HiddenRows.Contains(row);

    /// <summary>
    /// Reads a workbook's cells, tables and defined names. Values come from the file as Excel cached
    /// them; <see cref="Recalculate"/> works the formulas out again.
    /// </summary>
    public static FormulaWorkbook Read(WorkbookPart workbookPart, DateTime now, CultureInfo? culture = null)
    {
        var book = new FormulaWorkbook(now, culture)
        {
            DateSystem = ExcelSerials.Read(workbookPart),
            Names = FormulaNames.Read(workbookPart),
            IsManual = workbookPart.Workbook?.CalculationProperties?.CalculationMode?.Value == S.CalculateModeValues.Manual
        };
        var strings = new SharedStrings(workbookPart);
        var metadata = new WorkbookMetadata(workbookPart);
        var sheetElements = workbookPart.Workbook?.Sheets?.Elements<S.Sheet>().ToList() ?? [];
        foreach (var element in sheetElements)
        {
            var sheet = book.AddSheet(FormulaNames.NameOf(element, book.sheets.Count));
            if (element.Id?.Value is not { } id ||
                !workbookPart.TryGetPartById(id, out var found) ||
                found is not WorksheetPart
                {
                    Worksheet: { } worksheet
                })
            {
                continue;
            }

            ReadCells(sheet, worksheet, strings, metadata, book.DateSystem);
        }

        return book;
    }

    static void ReadCells(FormulaSheet sheet, S.Worksheet worksheet, SharedStrings strings, WorkbookMetadata metadata, DateSystem dateSystem)
    {
        foreach (var merge in worksheet.GetFirstChild<S.MergeCells>()?.Elements<S.MergeCell>() ?? [])
        {
            if (CellReference.ParseRange(merge.Reference?.Value) is { } merged)
            {
                sheet.Merges.Add(merged);
            }
        }

        if (worksheet.GetFirstChild<S.SheetData>() is not { } data)
        {
            return;
        }

        var shared = new Dictionary<uint, (string Formula, int Row, int Column)>();
        var members = new List<(FormulaCell Cell, uint Index)>();
        var spilling = new List<FormulaCell>();
        var rowNumber = 0;
        foreach (var row in data.Elements<S.Row>())
        {
            rowNumber = row.RowIndex?.Value is { } stated ? (int) stated : rowNumber + 1;
            if (row.Hidden?.Value == true)
            {
                sheet.HiddenRows.Add(rowNumber);
            }

            var columnNumber = 0;
            foreach (var element in row.Elements<S.Cell>())
            {
                var statedColumn = CellReference.ColumnOf(element.CellReference?.Value);
                columnNumber = statedColumn == 0 ? columnNumber + 1 : statedColumn;
                var value = CachedValue(element, strings, dateSystem, metadata);
                var formula = element.CellFormula;
                if (value.IsBlank &&
                    formula == null)
                {
                    continue;
                }

                var cell = sheet.Add(rowNumber, columnNumber);
                cell.Element = element;
                cell.Value = value;
                cell.Cached = value;
                if (formula == null)
                {
                    continue;
                }

                var type = formula.FormulaType?.Value;
                var text = ExcelEscapes.Decode(formula.Text);
                if (type == S.CellFormulaValues.DataTable)
                {
                    cell.Formula = text;
                    cell.Fixed = true;
                    continue;
                }

                if (type == S.CellFormulaValues.Shared &&
                    formula.SharedIndex?.Value is { } index)
                {
                    if (string.IsNullOrEmpty(text))
                    {
                        members.Add((cell, index));
                    }
                    else
                    {
                        shared[index] = (text, rowNumber, columnNumber);
                        cell.Formula = text;
                    }

                    continue;
                }

                if (string.IsNullOrEmpty(text))
                {
                    continue;
                }

                cell.Formula = text;
                if (type == S.CellFormulaValues.Array &&
                    CellReference.ParseRange(formula.Reference?.Value) is { } block)
                {
                    cell.ArrayRange = block;
                    cell.Dynamic = element.CellMetaIndex != null;
                    if (cell.Dynamic &&
                        !IsOwn(cell, block))
                    {
                        spilling.Add(cell);
                    }
                }
            }
        }

        foreach (var master in spilling)
        {
            var block = master.ArrayRange!.Value;
            foreach (var cell in sheet.In(block.FirstRow, block.FirstColumn, block.LastRow, block.LastColumn))
            {
                if (!cell.HasFormula)
                {
                    cell.SpilledFrom = master;
                }
            }
        }

        foreach (var (cell, index) in members)
        {
            if (shared.TryGetValue(index, out var master))
            {
                try
                {
                    cell.Formula = FormulaShifter.Shift(master.Formula, cell.Row - master.Row, cell.Column - master.Column);
                }
                catch (FormulaSyntaxException)
                {
                    cell.Formula = master.Formula;
                    cell.Fixed = true;
                }
            }
        }
    }

    /// <summary>The value a cell element holds, as Excel cached it.</summary>
    public static FormulaValue CachedValue(S.Cell element, SharedStrings strings, DateSystem dateSystem, WorkbookMetadata? metadata = null)
    {
        var raw = element.CellValue?.Text;
        var type = element.DataType?.Value;
        if (type == S.CellValues.InlineString)
        {
            if (element.InlineString is { } inline)
            {
                return FormulaValue.FromText(SharedStrings.Flatten(inline));
            }

            return FormulaValue.Blank;
        }

        if (raw == null)
        {
            return FormulaValue.Blank;
        }

        if (type == S.CellValues.SharedString)
        {
            if (int.TryParse(raw, CultureInfo.InvariantCulture, out var index))
            {
                return FormulaValue.FromText(strings.Get(index));
            }

            return FormulaValue.Blank;
        }

        if (type == S.CellValues.String)
        {
            return FormulaValue.FromText(ExcelEscapes.Decode(raw));
        }

        if (type == S.CellValues.Boolean)
        {
            return FormulaValue.FromBoolean(raw.AsSpan().Trim() is "1" or "true");
        }

        if (type == S.CellValues.Error)
        {
            if (element.ValueMetaIndex?.Value is { } index &&
                metadata?.ErrorOf(index) is { } newer)
            {
                return FormulaValue.FromError(newer);
            }

            if (FormulaErrors.TryParse(raw.AsSpan().Trim(), out var error))
            {
                return FormulaValue.FromError(error);
            }

            return FormulaValue.FromError(FormulaError.Value);
        }

        if (type == S.CellValues.Date)
        {
            if (ExcelSerials.TryParseIso(raw, dateSystem, out var serial))
            {
                return FormulaValue.FromNumber(serial);
            }

            return FormulaValue.FromText(raw);
        }

        if (raw.Length == 0)
        {
            return FormulaValue.Blank;
        }

        if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
        {
            return FormulaValue.FromNumber(number);
        }

        return FormulaValue.FromText(raw);
    }
}
