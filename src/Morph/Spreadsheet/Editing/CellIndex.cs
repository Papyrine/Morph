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

    /// <summary>
    /// The cell at a place, made if the sheet has none there — in its place among its row's cells, its
    /// row among the sheet's — looking as its row or its column says a new cell there looks.
    /// </summary>
    public S.Cell Cell(int row, int column)
    {
        var line = Row(row);
        S.Cell? after = null;
        var next = line.GetFirstChild<S.Cell>();
        if (last != null &&
            ReferenceEquals(last.Parent, line) &&
            CellReference.ColumnOf(last.CellReference?.Value) <= column)
        {
            next = last;
        }

        while (next != null)
        {
            var at = CellReference.ColumnOf(next.CellReference?.Value);
            if (at == column)
            {
                last = next;
                return next;
            }

            if (at > column)
            {
                break;
            }

            after = next;
            next = next.NextSibling<S.Cell>();
        }

        var made = new S.Cell
        {
            CellReference = CellReference.Format(column, row)
        };
        if (line.StyleIndex?.Value is { } rowStyle &&
            line.CustomFormat?.Value == true)
        {
            made.StyleIndex = rowStyle;
        }
        else if (ColumnStyle(column) is { } columnStyle)
        {
            made.StyleIndex = columnStyle;
        }

        if (after == null)
        {
            line.PrependChild(made);
        }
        else
        {
            line.InsertAfter(made, after);
        }

        last = made;
        return made;
    }

    uint? ColumnStyle(int column) =>
        worksheet.GetFirstChild<S.Columns>()?
            .Elements<S.Column>()
            .FirstOrDefault(_ => _.Min?.Value <= column &&
                                 _.Max?.Value >= column)?
            .Style?.Value;
}
