using S = OfficeOpenXml.Spreadsheet;

/// <summary>
/// The edits made to a workbook: cells set to what was typed, cleared, copied, formatted, and columns
/// and rows sized. Each takes a workbook's bytes and returns the edited workbook's; the input is never
/// touched, which is what makes undo a matter of keeping the old array, as it is for Word documents.
///
/// Every edit that changes what a cell holds works the workbook's formulas out again
/// (<see cref="FormulaWorkbook"/>) and writes their values into the file, so a formula's cell shows its
/// new value wherever the file is read — in the grid, on Morph's pages, in a reader that does not
/// calculate. The calculation chain (<c>calcChain.xml</c>), which names the cells that hold formulas,
/// is dropped, as a stale one makes Excel repair the file; Excel builds it again. Where a formula used a
/// function the engine has not got, the file asks Excel to work everything out when it opens.
///
/// Sheets are named by their place in the workbook's list of sheets, hidden ones included.
/// </summary>
static partial class WorkbookEditor
{
    /// <summary>Sets cells to what was typed into them.</summary>
    public static byte[] SetCells(byte[] xlsx, int sheet, IReadOnlyList<CellEdit> edits, DateTime now) =>
        Edit(xlsx, now, _ =>
        {
            var worksheet = Worksheet(_, sheet);
            var styles = new StyleBook(_.WorkbookPart!);
            var strings = new StringTable(_.WorkbookPart!);
            var arrays = ArrayBlocks(worksheet)
                .Where(block => block is not
                {
                    RowCount: 1,
                    ColumnCount: 1
                })
                .ToList();
            foreach (var edit in edits)
            {
                if (arrays.Any(block => Inside(block, edit.Row, edit.Column)))
                {
                    throw new InvalidOperationException("You can't change part of an array.");
                }
            }

            var cells = new CellIndex(worksheet);
            var shared = new SharedFormulas(worksheet);
            var formulas = new TypedFormulas(_.WorkbookPart!, sheet);
            var reading = new DateReading(ExcelSerials.Read(_.WorkbookPart), now.Year);
            foreach (var edit in edits)
            {
                var cell = cells.Cell(edit.Row, edit.Column);
                var style = cell.StyleIndex?.Value ?? 0;
                var entry = CellEntry.Read(edit.Input, reading, styles.FormatCode(style));
                if (Tables.HeaderAt(worksheet, edit.Row, edit.Column) is { } header)
                {
                    // A column's name is no formula, whatever it starts with.
                    Tables.Rename(_, header, entry.Kind == CellEntryKind.Formula ? TextOf(edit) : entry, strings, cell);
                    continue;
                }

                shared.WriteOut(cell);
                try
                {
                    if (entry.Kind == CellEntryKind.Formula &&
                        edit.TypedFor is var (row, column))
                    {
                        entry = entry with
                        {
                            Text = FormulaShifter.Shift(entry.Text, edit.Row - row, edit.Column - column)
                        };
                    }

                    Write(cell, entry, strings, formulas);
                }
                catch (FormulaSyntaxException) when (edit.IsPasted)
                {
                    entry = TextOf(edit);
                    Write(cell, entry, strings, formulas);
                }
                catch (FormulaSyntaxException exception) when (edit.Input![0] != '=')
                {
                    // What starts with a sign may not have been meant as a formula at all.
                    throw new InvalidOperationException($"{exception.Message} To keep it as text, type ' before it.", exception);
                }

                if (Implied(entry) is { } implied &&
                    styles.GivesWay(style, implied))
                {
                    cell.StyleIndex = styles.Changed(style, implied);
                }

                // Text typed over lines (Alt+Enter) wraps, as Excel turns wrapping on for it.
                if (entry.Kind == CellEntryKind.Text &&
                    entry.Text.Contains('\n'))
                {
                    cell.StyleIndex = styles.Changed(cell.StyleIndex?.Value ?? 0, new()
                    {
                        Wrap = true
                    });
                }

                Tidy(cell);
            }

            strings.Save();
            styles.Save();

            static CellEntry TextOf(CellEdit edit) =>
                new(CellEntryKind.Text, Text: edit.Input!);

            // The number format of what is typed.
            CellFormatChange? Implied(CellEntry entry) =>
                entry switch
                {
                    {Kind: CellEntryKind.Formula} => formulas.Format(entry.Text, cells, styles),
                    {ImpliedFormat: { } implied} => new()
                    {
                        NumberFormat = implied
                    },
                    _ => null
                };
        });

    /// <summary>
    /// Clears a range: what its cells hold (as Delete does), how they look, or both — the cells themselves
    /// then gone.
    /// </summary>
    public static byte[] Clear(byte[] xlsx, int sheet, SheetRange range, bool contents, bool formats, DateTime now) =>
        Edit(xlsx, now, _ =>
        {
            var worksheet = Worksheet(_, sheet);
            var arrays = ArrayBlocks(worksheet);
            if (contents &&
                arrays.Any(block => Overlaps(block, range) && !Covers(range, block)))
            {
                throw new InvalidOperationException("You can't change part of an array.");
            }

            var strings = new StringTable(_.WorkbookPart!);
            var shared = new SharedFormulas(worksheet);
            var formulas = new TypedFormulas(_.WorkbookPart!, sheet);
            foreach (var cell in CellsIn(worksheet, range).ToList())
            {
                var row = CellReference.RowOf(cell.CellReference?.Value);
                var column = CellReference.ColumnOf(cell.CellReference?.Value);
                if (contents &&
                    Tables.HeaderAt(worksheet, row, column) is { } header)
                {
                    Tables.Rename(_, header, new(CellEntryKind.Clear), strings, cell);
                    if (formats)
                    {
                        cell.StyleIndex = null;
                    }

                    continue;
                }

                if (contents)
                {
                    shared.WriteOut(cell);
                    Write(cell, new(CellEntryKind.Clear), strings, formulas);
                }

                if (formats)
                {
                    cell.StyleIndex = null;
                }

                if (contents &&
                    formats)
                {
                    cell.Remove();
                }
            }

            strings.Save();
        });

    /// <summary>
    /// Copies a range's cells — what they hold and how they look — to another place, a formula moved as a
    /// copied formula moves: its relative references by as far as the cell went. A cut moves them instead,
    /// formulas reading what they read before, and what names them following them (<see cref="Cut"/>).
    /// </summary>
    public static byte[] Copy(byte[] xlsx, int fromSheet, SheetRange from, int toSheet, int toRow, int toColumn, bool cut, DateTime now) =>
        Edit(xlsx, now, _ =>
        {
            var source = Worksheet(_, fromSheet);
            var target = Worksheet(_, toSheet);
            var rows = toRow - from.FirstRow;
            var columns = toColumn - from.FirstColumn;
            if (toRow + from.RowCount - 1 > CellReference.MaxRow ||
                toColumn + from.ColumnCount - 1 > CellReference.MaxColumn)
            {
                throw new InvalidOperationException("The cells would go off the edge of the sheet.");
            }

            if (cut)
            {
                Cut(_, fromSheet, from, toSheet, toRow, toColumn);
                return;
            }

            var landing = new SheetRange(toRow, toColumn, toRow + from.RowCount - 1, toColumn + from.ColumnCount - 1);
            if (ArrayBlocks(target).Any(block => block.Overlaps(landing) && !Covers(landing, block)))
            {
                throw new InvalidOperationException("You can't change part of an array.");
            }

            // Read whole before anything is written, as the two places may overlap.
            var shared = new SharedFormulas(source);
            var arrays = ArrayFormulas(source).Where(array => array.Block.Overlaps(from)).ToList();
            var copied = new List<(int Row, int Column, S.Cell Cell, S.CellFormula? Formula)>();
            foreach (var cell in CellsIn(source, from))
            {
                var row = CellReference.RowOf(cell.CellReference?.Value);
                var column = CellReference.ColumnOf(cell.CellReference?.Value);
                S.CellFormula? formula = null;
                if (arrays.FirstOrDefault(array => Inside(array.Block, row, column)) is {Formula: { } array, Block: var filled})
                {
                    formula = ArrayCopy(array, filled, from, row, column, rows, columns);
                }
                else if (shared.TextOf(cell) is { } text)
                {
                    formula = new(FormulaShifter.Shift(text, rows, columns));
                }

                copied.Add((row, column, (S.Cell) cell.CloneNode(true), formula));
            }

            if (!ReferenceEquals(source, target))
            {
                shared = new(target);
            }

            foreach (var cell in CellsIn(target, landing).ToList())
            {
                shared.WriteOut(cell);
                cell.Remove();
            }

            var cells = new CellIndex(target);
            foreach (var (row, column, clone, formula) in copied)
            {
                var cell = cells.Cell(row + rows, column + columns);
                cell.StyleIndex = clone.StyleIndex;
                cell.DataType = clone.DataType;
                cell.CellMetaIndex = clone.CellMetaIndex;
                cell.ValueMetaIndex = clone.ValueMetaIndex;
                cell.RemoveAllChildren();
                if (formula != null)
                {
                    cell.CellFormula = formula;
                }

                if (clone.CellValue is { } value)
                {
                    cell.CellValue = (S.CellValue) value.CloneNode(true);
                }

                if (clone.InlineString is { } inline)
                {
                    cell.InlineString = (S.InlineString) inline.CloneNode(true);
                }

                Tidy(cell);
            }
        });

    // An array formula copied with all the cells it fills fills as many again; of some of them alone, each is copied
    // as a formula that fills its own (null for a cell that the first of them, copied too, fills).
    static S.CellFormula? ArrayCopy(S.CellFormula formula, SheetRange filled, SheetRange from, int row, int column, int rows, int columns)
    {
        var place = new SheetRange(row + rows, column + columns, row + rows, column + columns);
        if (Covers(from, filled))
        {
            if (row != filled.FirstRow ||
                column != filled.FirstColumn)
            {
                return null;
            }

            place = new(place.FirstRow, place.FirstColumn, filled.LastRow + rows, filled.LastColumn + columns);
        }

        return new(FormulaShifter.Shift(formula.Text, row + rows - filled.FirstRow, column + columns - filled.FirstColumn))
        {
            FormulaType = S.CellFormulaValues.Array,
            Reference = Spelled(place)
        };
    }

    /// <summary>Works a workbook's formulas out again and writes their values in.</summary>
    public static byte[] Recalculate(byte[] xlsx, DateTime now) =>
        Edit(xlsx, now, _ =>
        {
        });

    // Opens a copy of the workbook for writing, makes the edit, works the formulas out (unless now is
    // null, for an edit that changes no value) and returns the edited file.
    static byte[] Edit(byte[] xlsx, DateTime? now, Action<SpreadsheetDocument> edit)
    {
        using var input = new MemoryStream(xlsx, false);
        var normalized = StrictToTransitional.Normalize(input);
        var stream = new MemoryStream();
        try
        {
            normalized.CopyTo(stream);
        }
        finally
        {
            if (!ReferenceEquals(normalized, input))
            {
                normalized.Dispose();
            }
        }

        stream.Position = 0;
        FastDeflate.Mark(stream.GetBuffer().AsSpan(0, (int) stream.Length));
        using (stream)
        {
            using (var document = SpreadsheetDocument.Open(stream, true))
            {
                if (now is { } time)
                {
                    var spilled = SpilledCells.Take(document);
                    edit(document);
                    spilled.PutBack();
                    WriteValues(document, time);
                    spilled.Tidy();
                }
                else
                {
                    edit(document);
                }
            }

            return stream.ToArray();
        }
    }

    static void WriteValues(SpreadsheetDocument document, DateTime now)
    {
        var workbookPart = document.WorkbookPart!;
        var metadata = new WorkbookMetadata(workbookPart);
        var book = FormulaWorkbook.Read(workbookPart, now);
        book.Recalculate();
        foreach (var sheet in book.Sheets)
        {
            foreach (var cell in sheet.Cells)
            {
                if (cell is not {HasFormula: true, Fixed: false, Element: { } element} ||
                    cell is {Unsupported: true, IsBlocked: false})
                {
                    continue;
                }

                WriteValue(element, cell.Value, metadata);
            }

            // An array formula's other cells hold its results, as Excel caches them.
            WriteBlocks(document, sheet, metadata);
        }

        if (workbookPart.CalculationChainPart is { } chain)
        {
            workbookPart.DeletePart(chain);
        }

        if (book.NeedsExcel &&
            workbookPart.Workbook is { } workbook)
        {
            workbook.CalculationProperties ??= new();
            workbook.CalculationProperties.FullCalculationOnLoad = true;
        }
    }

    // A formula's value as Excel caches it: text as t="str", a logical as t="b", an error as t="e".
    static void WriteValue(S.Cell element, FormulaValue value, WorkbookMetadata metadata)
    {
        element.ValueMetaIndex = null;
        switch (value.Kind)
        {
            case FormulaValueKind.Text:
                element.DataType = S.CellValues.String;
                element.CellValue = new(ExcelEscapes.Encode(value.Text));
                break;
            case FormulaValueKind.Boolean:
                element.DataType = S.CellValues.Boolean;
                element.CellValue = new(value.Boolean ? "1" : "0");
                break;
            case FormulaValueKind.Error when metadata.Of(value.Error) is { } index:
                element.DataType = S.CellValues.Error;
                element.ValueMetaIndex = index;
                element.CellValue = new(FormulaErrors.Text(FormulaError.Value));
                break;
            case FormulaValueKind.Error:
                element.DataType = S.CellValues.Error;
                element.CellValue = new(FormulaErrors.Text(value.Error));
                break;
            case FormulaValueKind.Number:
                element.DataType = null;
                element.CellValue = new(Number(value.Number));
                break;
            default:
                element.DataType = null;
                element.CellValue = new("0");
                break;
        }
    }

    // The shortest text that reads back as the same double.
    static string Number(double value) =>
        value.ToString("R", CultureInfo.InvariantCulture);

    // What a cell is to hold, written in. A formula's value is worked out once every edit is in.
    static void Write(S.Cell cell, CellEntry entry, StringTable strings, TypedFormulas formulas)
    {
        Empty(cell);
        switch (entry.Kind)
        {
            case CellEntryKind.Number:
                cell.CellValue = new(Number(entry.Number));
                break;
            case CellEntryKind.Text:
                cell.DataType = S.CellValues.SharedString;
                cell.CellValue = new(strings.Index(entry.Text).ToString(CultureInfo.InvariantCulture));
                break;
            case CellEntryKind.Boolean:
                cell.DataType = S.CellValues.Boolean;
                cell.CellValue = new(entry.Number != 0 ? "1" : "0");
                break;
            case CellEntryKind.Error:
                cell.DataType = S.CellValues.Error;
                cell.CellValue = new(FormulaErrors.Text(entry.Error));
                break;
            case CellEntryKind.Formula:
                formulas.Put(cell, entry.Text);
                break;
        }
    }

    // The children of a cell in the order the schema has them: f, v, is.
    static void Tidy(S.Cell cell)
    {
        var formula = cell.CellFormula;
        var value = cell.CellValue;
        var inline = cell.InlineString;
        formula?.Remove();
        value?.Remove();
        inline?.Remove();
        if (formula != null)
        {
            cell.PrependChild(formula);
        }

        if (value != null)
        {
            if (formula != null)
            {
                cell.InsertAfter(value, formula);
            }
            else
            {
                cell.PrependChild(value);
            }
        }

        if (inline != null)
        {
            cell.InsertAfter(inline, (OpenXmlElement?) value ?? formula);
        }
    }

    internal static S.Worksheet Worksheet(SpreadsheetDocument document, int sheet)
    {
        var workbookPart = document.WorkbookPart ??
                           throw new InvalidOperationException("The workbook has no sheets.");
        var sheets = workbookPart.Workbook?.Sheets?.Elements<S.Sheet>().ToList() ?? [];
        if (sheet < 0 ||
            sheet >= sheets.Count)
        {
            throw new InvalidOperationException("The workbook has no such sheet.");
        }

        if (sheets[sheet].Id?.Value is not { } id ||
            !workbookPart.TryGetPartById(id, out var found) ||
            found is not WorksheetPart part)
        {
            throw new InvalidOperationException("That sheet holds a chart, not cells.");
        }

        var worksheet = part.Worksheet ??= new(new S.SheetData());
        if (worksheet.GetFirstChild<S.SheetData>() == null)
        {
            worksheet.AppendChild(new S.SheetData());
        }

        StateReferences(worksheet);
        return worksheet;
    }

    // Every row and cell given its r, which a producer may leave out (ECMA-376 §18.3.1.73, §18.3.1.4):
    // what an edit finds cells by.
    static void StateReferences(S.Worksheet worksheet)
    {
        var data = worksheet.GetFirstChild<S.SheetData>()!;
        var row = 0;
        foreach (var element in data.Elements<S.Row>())
        {
            row = element.RowIndex?.Value is { } stated ? (int) stated : row + 1;
            element.RowIndex ??= (uint) row;
            var column = 0;
            foreach (var cell in element.Elements<S.Cell>())
            {
                var statedColumn = CellReference.ColumnOf(cell.CellReference?.Value);
                column = statedColumn == 0 ? column + 1 : statedColumn;
                if (statedColumn == 0)
                {
                    cell.CellReference = CellReference.Format(column, row);
                }
            }
        }
    }

    internal static IEnumerable<S.Cell> CellsIn(S.Worksheet worksheet, SheetRange range)
    {
        var data = worksheet.GetFirstChild<S.SheetData>()!;
        foreach (var line in data.Elements<S.Row>())
        {
            var row = (int) (line.RowIndex?.Value ?? 0);
            if (row < range.FirstRow)
            {
                continue;
            }

            if (row > range.LastRow)
            {
                yield break;
            }

            foreach (var cell in line.Elements<S.Cell>())
            {
                var column = CellReference.ColumnOf(cell.CellReference?.Value);
                if (column >= range.FirstColumn &&
                    column <= range.LastColumn)
                {
                    yield return cell;
                }
            }
        }
    }

    // The blocks the sheet's array formulas fill.
    static List<SheetRange> ArrayBlocks(S.Worksheet worksheet) =>
        ArrayFormulas(worksheet).ConvertAll(_ => _.Block);

    static List<(S.CellFormula Formula, SheetRange Block)> ArrayFormulas(S.Worksheet worksheet)
    {
        var formulas = new List<(S.CellFormula Formula, SheetRange Block)>();
        foreach (var cell in worksheet.Descendants<S.Cell>())
        {
            if (cell.CellFormula is
                {
                    FormulaType.Value: var type
                } formula &&
                type == S.CellFormulaValues.Array &&
                CellReference.ParseRange(formula.Reference?.Value) is { } block)
            {
                formulas.Add((formula, block));
            }
        }

        return formulas;
    }

    static bool Inside(SheetRange range, int row, int column) =>
        range.ContainsRow(row) &&
        column >= range.FirstColumn &&
        column <= range.LastColumn;

    static bool Overlaps(SheetRange a, SheetRange b) =>
        a.Overlaps(b);

    static bool Covers(SheetRange outer, SheetRange inner) =>
        outer.FirstRow <= inner.FirstRow &&
        outer.LastRow >= inner.LastRow &&
        outer.FirstColumn <= inner.FirstColumn &&
        outer.LastColumn >= inner.LastColumn;
}
