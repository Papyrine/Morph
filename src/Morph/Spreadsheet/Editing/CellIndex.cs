using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A sheet's rows by number, read once for an edit of many cells, with those it lacks made as they are
/// asked for. Walking the sheet's list from its top for each cell made an edit of a column cost the square of
/// its length: 40,000 cells took 15 seconds.
///
/// It holds while the rows are neither removed nor renumbered; a row's cells may be.
/// </summary>
sealed class CellIndex(S.Worksheet worksheet)
{
    readonly S.SheetData data = worksheet.GetFirstChild<S.SheetData>()!;
    readonly List<(int Number, S.Row Row)> rows = worksheet
        .GetFirstChild<S.SheetData>()!
        .Elements<S.Row>()
        .Select(_ => ((int) (_.RowIndex?.Value ?? 0), _))
        .ToList();

    // The cell last found, from which one further along its row is looked for.
    S.Cell? last;

    /// <summary>The row of a number, made in its place among the sheet's when it has none.</summary>
    public S.Row Row(int row)
    {
        var place = Place(row);
        if (place < rows.Count &&
            rows[place].Number == row)
        {
            return rows[place].Row;
        }

        var made = new S.Row
        {
            RowIndex = (uint) row
        };
        if (place == 0)
        {
            data.PrependChild(made);
        }
        else
        {
            data.InsertAfter(made, rows[place - 1].Row);
        }

        rows.Insert(place, (row, made));
        return made;
    }

    // The first of the rows that is at or past a number.
    int Place(int row)
    {
        if (rows.Count == 0 ||
            rows[^1].Number < row)
        {
            return rows.Count;
        }

        var low = 0;
        var high = rows.Count - 1;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (rows[middle].Number < row)
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        return low;
    }

    /// <summary>The cells there are in a range, row by row.</summary>
    public IEnumerable<S.Cell> In(SheetRange range)
    {
        for (var place = Place(range.FirstRow); place < rows.Count && rows[place].Number <= range.LastRow; place++)
        {
            foreach (var cell in rows[place].Row.Elements<S.Cell>())
            {
                var column = ColumnOf(cell);
                if (column > range.LastColumn)
                {
                    break;
                }

                if (column >= range.FirstColumn)
                {
                    yield return cell;
                }
            }
        }
    }

    /// <summary>
    /// The cell at a place, made if the sheet has none there — in its place among its row's cells, its
    /// row among the sheet's — looking as its row or its column says a new cell there looks.
    /// </summary>
    public S.Cell Cell(int row, int column)
    {
        var line = Row(row);
        var before = Before(line, column + 1);
        if (before != null &&
            ColumnOf(before) == column)
        {
            last = before;
            return before;
        }

        var made = new S.Cell();
        if (NewStyle(line, column) is { } style)
        {
            made.StyleIndex = style;
        }

        Stand(made, line, before, row, column);
        return made;
    }

    /// <summary>The style of the cell at a place, or the one a new cell there would have. None is made.</summary>
    public uint Style(int row, int column)
    {
        var place = Place(row);
        if (place == rows.Count ||
            rows[place].Number != row)
        {
            return ColumnStyle(column) ?? 0;
        }

        var line = rows[place].Row;
        if (Before(line, column + 1) is { } cell &&
            ColumnOf(cell) == column)
        {
            return cell.StyleIndex?.Value ?? 0;
        }

        return NewStyle(line, column) ?? 0;
    }

    /// <summary>Stands a cell at a place, which has none.</summary>
    public void Put(S.Cell cell, int row, int column)
    {
        var line = Row(row);
        Stand(cell, line, Before(line, column), row, column);
    }

    void Stand(S.Cell cell, S.Row line, S.Cell? before, int row, int column)
    {
        cell.CellReference = CellReference.Format(column, row);
        if (before == null)
        {
            line.PrependChild(cell);
        }
        else
        {
            line.InsertAfter(cell, before);
        }

        last = cell;
    }

    // The last of a row's cells before a column.
    S.Cell? Before(S.Row line, int column)
    {
        S.Cell? before = null;
        var next = line.GetFirstChild<S.Cell>();
        if (last != null &&
            ReferenceEquals(last.Parent, line) &&
            ColumnOf(last) < column)
        {
            next = last;
        }

        while (next != null &&
               ColumnOf(next) < column)
        {
            before = next;
            next = next.NextSibling<S.Cell>();
        }

        return before;
    }

    static int ColumnOf(S.Cell cell) =>
        CellReference.ColumnOf(cell.CellReference?.Value);

    // How a cell that a row has none of yet looks.
    uint? NewStyle(S.Row line, int column)
    {
        if (line.StyleIndex?.Value is { } style &&
            line.CustomFormat?.Value == true)
        {
            return style;
        }

        return ColumnStyle(column);
    }

    uint? ColumnStyle(int column) =>
        worksheet.GetFirstChild<S.Columns>()?
            .Elements<S.Column>()
            .FirstOrDefault(_ => _.Min?.Value <= column &&
                                 _.Max?.Value >= column)?
            .Style?.Value;
}
