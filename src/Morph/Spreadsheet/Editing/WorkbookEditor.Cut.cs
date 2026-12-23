using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

static partial class WorkbookEditor
{
    /// <summary>
    /// Cells cut and pasted elsewhere, as Excel moves them: their formulas read what they read before, and
    /// everything that names the cells follows them (<see cref="CellMove"/> has the rules) — formulas on every
    /// sheet, defined names, charts' series, conditional formats and validations, which go with their cells. A
    /// table cut whole is moved, with its filter, and so is the sheet's own filter; merges, links, comments and
    /// sparklines stay.
    /// </summary>
    static void Cut(SpreadsheetDocument document, int fromSheet, SheetRange from, int toSheet, int toRow, int toColumn)
    {
        var source = Worksheet(document, fromSheet);
        var target = Worksheet(document, toSheet);
        var move = new CellMove(
            SheetName(document, fromSheet),
            from,
            SheetName(document, toSheet),
            toRow - from.FirstRow,
            toColumn - from.FirstColumn);
        if (move.SameSheet &&
            move.Landing == from)
        {
            return;
        }

        RefuseCut(source, target, move);
        WriteOutShared(
            document,
            move,
            (worksheet, row, column) => (ReferenceEquals(worksheet, source) && Inside(from, row, column)) ||
                                        (ReferenceEquals(worksheet, target) && Inside(move.Landing, row, column)));
        MoveFormulas(document, move, []);
        move.Validated.AddRange(source.Descendants()
            .Where(_ => _ is S.DataValidation or X14.DataValidation)
            .SelectMany(_ => (RangesOf(_) ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries))
            .Select(CellReference.ParseArea)
            .OfType<SheetRange>()
            .Select(_ => _.Intersect(from))
            .Where(_ => !_.IsEmpty)
            .Select(move.Moved));
        MoveRules(document, move);
        foreach (var table in DataTable.On(source))
        {
            table.Move(move, true, move.SameSheet);
        }

        if (!move.SameSheet)
        {
            foreach (var table in DataTable.On(target))
            {
                table.Move(move, false, true);
            }
        }

        MoveCells(source, target, move);
        MoveTables(source, target, move);
        MoveFilter(source, move);
    }

    static void RefuseCut(S.Worksheet source, S.Worksheet target, CellMove move)
    {
        var part = "You can't change part of an array.";
        if (ArrayBlocks(source).Any(_ => Overlaps(_, move.From) && !Covers(move.From, _)))
        {
            throw new InvalidOperationException(part);
        }

        if (DataTable.On(source).Any(_ => _.IsDividedBy(move)) ||
            DataTable.On(target).Any(_ => _.IsPastedInto(move) && !(move.SameSheet && Covers(move.From, _.Filled))))
        {
            throw new InvalidOperationException(DataTable.Part);
        }

        foreach (var block in ArrayBlocks(target))
        {
            var goes = move.SameSheet &&
                       Covers(move.From, block);
            if (!goes &&
                Overlaps(block, move.Landing) &&
                !Covers(move.Landing, block))
            {
                throw new InvalidOperationException(part);
            }
        }
    }

    // The cells themselves, taken out of their rows and put into those they go to.
    static void MoveCells(S.Worksheet source, S.Worksheet target, CellMove move)
    {
        var moved = CellsIn(source, move.From).ToList();
        foreach (var cell in moved)
        {
            cell.Remove();
        }

        foreach (var cell in CellsIn(target, move.Landing).ToList())
        {
            cell.Remove();
        }

        var cells = new CellIndex(target);
        foreach (var cell in moved)
        {
            var place = move.Moved(new(RowOf(cell), ColumnOf(cell), RowOf(cell), ColumnOf(cell)));
            cells.Put(cell, place.FirstRow, place.FirstColumn);
            if (cell.CellFormula is {Reference.Value: { } reference} formula &&
                CellReference.ParseRange(reference) is { } block)
            {
                formula.Reference = Spelled(move.Moved(block));
            }
        }
    }

    static string Spelled(SheetRange range)
    {
        if (range is {RowCount: 1, ColumnCount: 1})
        {
            return CellReference.Format(range.FirstColumn, range.FirstRow);
        }

        return RangeText(range);
    }

    static void MoveTables(S.Worksheet source, S.Worksheet target, CellMove move)
    {
        foreach (var tablePart in source.WorksheetPart?.TableDefinitionParts.ToList() ?? [])
        {
            if (tablePart.Table is not { } table ||
                CellReference.ParseRange(table.Reference?.Value) is not { } range ||
                !Covers(move.From, range))
            {
                continue;
            }

            table.Reference = RangeText(move.Moved(range));
            MoveFilterRanges(table.AutoFilter, table.SortState, move);
            if (move.SameSheet)
            {
                continue;
            }

            var id = target.WorksheetPart!.CreateRelationshipToPart(tablePart);
            if (target.GetFirstChild<S.TableParts>() is not { } list)
            {
                list = new();
                target.AddChild(list);
            }

            list.AppendChild(new S.TablePart
            {
                Id = id
            });
            list.Count = (uint) list.Elements<S.TablePart>().Count();
            DeleteTable(source, tablePart);
        }
    }

    // The sheet's own filter goes with its cells when they are cut whole; moved to another sheet, it is off.
    static void MoveFilter(S.Worksheet source, CellMove move)
    {
        if (source.GetFirstChild<S.AutoFilter>() is not { } filter ||
            CellReference.ParseRange(filter.Reference?.Value) is not { } range ||
            !Covers(move.From, range))
        {
            return;
        }

        if (!move.SameSheet)
        {
            filter.Remove();
            return;
        }

        MoveFilterRanges(filter, source.GetFirstChild<S.SortState>(), move);
    }

    static void MoveFilterRanges(S.AutoFilter? filter, S.SortState? sort, CellMove move)
    {
        if (filter is {Reference.Value: { } filtered})
        {
            filter.Reference = Moved(filtered);
        }

        foreach (var state in new[] {sort, filter?.GetFirstChild<S.SortState>()})
        {
            if (state?.Reference?.Value is not { } sorted)
            {
                continue;
            }

            state.Reference = Moved(sorted);
            foreach (var condition in state.Elements<S.SortCondition>())
            {
                if (condition.Reference?.Value is { } by)
                {
                    condition.Reference = Moved(by);
                }
            }
        }

        string Moved(string reference)
        {
            if (CellReference.ParseRange(reference) is not { } range)
            {
                return reference;
            }

            return Spelled(move.Moved(range));
        }
    }
}
