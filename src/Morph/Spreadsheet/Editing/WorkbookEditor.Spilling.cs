using S = DocumentFormat.OpenXml.Spreadsheet;

static partial class WorkbookEditor
{
    /// <summary>
    /// The cells that formulas fill beside their own (spilling), emptied while a workbook is edited and put back for
    /// it to be worked out. They hold nothing, and all that Excel does with them comes of that (probed over COM,
    /// Excel 16, 2026-12-25): what is typed into one, pasted over it or cut to it is in the formula's way, which is
    /// then <c>#SPILL!</c>; clearing one, or cutting it, does nothing; a copy of one is blank; rows and columns go in
    /// and out between them; and the formula's own cell stands for them all, cleared, copied or cut.
    /// </summary>
    sealed class SpilledCells
    {
        sealed record Block(S.CellFormula Formula, int Rows, int Columns, List<(int Down, int Across, S.Cell Held)> Cells);

        readonly List<Block> blocks = [];
        readonly List<S.Cell> emptied = [];

        /// <summary>Empties them, each formula left filling its own cell alone.</summary>
        public static SpilledCells Take(SpreadsheetDocument document)
        {
            var spilled = new SpilledCells();
            if (document.WorkbookPart?.CellMetadataPart == null)
            {
                return spilled;
            }

            foreach (var (worksheet, _) in Sheets(document))
            {
                spilled.Take(worksheet);
            }

            return spilled;
        }

        void Take(S.Worksheet worksheet)
        {
            var filling = worksheet
                .Descendants<S.Cell>()
                .Select(_ => (Cell: _, Block: Filled(_)))
                .Where(_ => _.Block is not (null or {RowCount: 1, ColumnCount: 1}))
                .ToList();
            if (filling.Count == 0)
            {
                return;
            }

            var cells = new CellIndex(worksheet);
            foreach (var (cell, filled) in filling)
            {
                var block = filled!.Value;
                var held = new List<(int Down, int Across, S.Cell Held)>();
                foreach (var each in cells.In(block))
                {
                    if (HasOwnFormula(each))
                    {
                        continue;
                    }

                    held.Add((RowOf(each) - block.FirstRow, ColumnOf(each) - block.FirstColumn, (S.Cell) each.CloneNode(true)));
                    Empty(each);
                    emptied.Add(each);
                }

                blocks.Add(new(cell.CellFormula!, block.RowCount, block.ColumnCount, held));
                cell.CellFormula!.Reference = cell.CellReference?.Value;
            }
        }

        // The cells that a formula fills as Excel 365 has one typed; null for any other formula.
        static SheetRange? Filled(S.Cell cell)
        {
            if (cell is {CellMetaIndex: not null, CellFormula: { } formula} &&
                formula.FormulaType?.Value == S.CellFormulaValues.Array)
            {
                return CellReference.ParseRange(formula.Reference?.Value);
            }

            return null;
        }

        /// <summary>
        /// Puts back what each formula filled, from where it now is on, unless it is gone or something is now in its
        /// way. It is the engine's guess at what the formula comes to, and all there is of one it cannot work out.
        /// </summary>
        public void PutBack()
        {
            var sheets = new Dictionary<S.Worksheet, CellIndex>();
            foreach (var (formula, rows, columns, held) in blocks)
            {
                if (formula.Parent is not S.Cell cell ||
                    cell.Ancestors<S.Worksheet>().FirstOrDefault() is not { } worksheet)
                {
                    continue;
                }

                var row = RowOf(cell);
                var column = ColumnOf(cell);
                var block = new SheetRange(row, column, row + rows - 1, column + columns - 1);
                if (block.LastRow > CellReference.MaxRow ||
                    block.LastColumn > CellReference.MaxColumn)
                {
                    continue;
                }

                if (!sheets.TryGetValue(worksheet, out var cells))
                {
                    sheets[worksheet] = cells = new(worksheet);
                }

                if (cells.In(block).Any(_ => _ != cell && HoldsSomething(_)))
                {
                    continue;
                }

                formula.Reference = Spelled(block);
                foreach (var (down, across, each) in held)
                {
                    var target = cells.Cell(row + down, column + across);
                    target.DataType = each.DataType;
                    target.ValueMetaIndex = each.ValueMetaIndex;
                    target.CellValue = (S.CellValue?) each.CellValue?.CloneNode(true);
                    target.InlineString = (S.InlineString?) each.InlineString?.CloneNode(true);
                }
            }
        }

        /// <summary>Takes out those left with nothing in them that look like no more than a cell that is not there.</summary>
        public void Tidy() =>
            RemoveBare(emptied);
    }

    // Excel leaves a formula with nothing in it in each cell that one worked out every time (INDIRECT, TODAY) fills.
    static bool HasOwnFormula(S.Cell cell) =>
        cell.CellFormula is { } formula &&
        (formula.FormulaType != null || !string.IsNullOrEmpty(formula.Text));

    static bool HoldsSomething(S.Cell cell) =>
        cell.CellFormula != null ||
        cell.CellValue != null ||
        cell.InlineString != null;

    static void Empty(S.Cell cell)
    {
        cell.CellFormula = null;
        cell.CellValue = null;
        cell.InlineString = null;
        cell.DataType = null;
        cell.CellMetaIndex = null;
        cell.ValueMetaIndex = null;
    }

    static void RemoveBare(IEnumerable<S.Cell> cells)
    {
        foreach (var cell in cells)
        {
            if (cell is {StyleIndex: null, Parent: not null} &&
                !HoldsSomething(cell))
            {
                cell.Remove();
            }
        }
    }

    // What the formulas of a sheet that fill more cells than their own have come to, written into them, and those
    // emptied that one of them no longer fills.
    static void WriteBlocks(SpreadsheetDocument document, FormulaSheet sheet, WorkbookMetadata metadata)
    {
        var changed = sheet.Cells
            .Where(_ => _ is {Dynamic: true, Element.CellFormula: not null} &&
                        CellReference.ParseRange(_.Element.CellFormula.Reference?.Value) != _.ArrayRange)
            .ToList();
        var filled = sheet.Cells
            .Where(_ => _ is {ArrayRange: { } block, Unsupported: false} && block.RowCount * (long) block.ColumnCount > 1)
            .ToList();
        if (changed.Count == 0 &&
            filled.Count == 0)
        {
            return;
        }

        var cells = new CellIndex(Worksheet(document, sheet.Index));
        var emptied = new List<S.Cell>();
        foreach (var master in changed)
        {
            var formula = master.Element!.CellFormula!;
            if (CellReference.ParseRange(formula.Reference?.Value) is { } before)
            {
                foreach (var cell in cells.In(before))
                {
                    if (!HasOwnFormula(cell))
                    {
                        Empty(cell);
                        emptied.Add(cell);
                    }
                }
            }

            formula.Reference = Spelled(master.ArrayRange!.Value);
        }

        foreach (var master in filled)
        {
            var block = master.ArrayRange!.Value;
            foreach (var cell in sheet.In(block.FirstRow, block.FirstColumn, block.LastRow, block.LastColumn))
            {
                if (!cell.HasFormula)
                {
                    WriteValue(cells.Cell(cell.Row, cell.Column), cell.Value, metadata);
                }
            }
        }

        RemoveBare(emptied);
    }

    /// <summary>
    /// What a formula typed is kept as: an array formula that fills as many cells as it comes to, where Excel 365
    /// would have it so (<see cref="FormulaNarrowing"/>), and otherwise an ordinary one.
    /// </summary>
    sealed class TypedFormulas(WorkbookPart workbookPart, int sheet)
    {
        readonly WorkbookMetadata metadata = new(workbookPart);
        FormulaNames? names;

        FormulaNames Names => names ??= FormulaNames.Read(workbookPart);

        public void Put(S.Cell cell, string typed)
        {
            var (text, isArray) = FormulaText.ForFile(typed, Names, sheet);
            cell.CellFormula = new(ExcelEscapes.Encode(text));
            if (!isArray)
            {
                return;
            }

            cell.CellFormula.FormulaType = S.CellFormulaValues.Array;
            cell.CellFormula.Reference = cell.CellReference?.Value;
            cell.CellMetaIndex = metadata.Dynamic();
        }

        /// <summary>
        /// The number format that one gives a cell of none, as a change to it; null where it gives none
        /// (<see cref="FormulaFormat"/>).
        /// </summary>
        public CellFormatChange? Format(string typed, CellIndex cells, StyleBook styles)
        {
            var format = FormulaFormat.Of(
                FormulaParser.Parse(typed),
                Names,
                sheet,
                (row, column) =>
                {
                    var style = cells.Style(row, column);
                    return new(styles.FormatCode(style), style);
                });
            return format switch
            {
                null => null,
                {Style: { } style} => new()
                {
                    NumberFormatOf = style
                },
                _ => new()
                {
                    NumberFormat = format.Code
                }
            };
        }
    }
}
