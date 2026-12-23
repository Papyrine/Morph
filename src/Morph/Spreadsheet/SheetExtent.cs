using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// The bound on a range about to be drawn.
///
/// <see cref="SheetGridBuilder"/> makes a cell for every position of a range, at about 1KB and 2us
/// each, and nothing ties a range to the size of the file. <c>dimension</c> and the print area are
/// strings that may name all 16,384 x 1,048,576 of Excel's grid, and so may two cells: A1 and
/// XFD1048576 make a 2KB workbook that asked for terabytes (#174 was the same denial of service by
/// an index past the grid).
/// </summary>
static class SheetExtent
{
    /// <summary>
    /// The largest grid a range may produce, in cells, whatever the sheet holds. The largest sheet in
    /// the corpus is 43,736.
    /// </summary>
    public const long MaxDeclaredCells = 100_000;

    /// <summary>
    /// The positions a range may have for each cell the sheet holds in it, once past
    /// <see cref="MaxDeclaredCells"/>. Large sheets are mostly full, a twentieth full at the least, so
    /// they are drawn whole however large, their cost bounded by their file's size.
    /// </summary>
    const int positionsPerCell = 20;

    /// <summary>
    /// The range as far as it may be drawn. One too large for the cells the sheet holds in it loses its
    /// outlying cells, the edge row or column holding the fewest first, until the rest is close enough
    /// together: a list with one stray value at the foot of the grid keeps the list. One holding no cell
    /// at all loses its last rows.
    /// </summary>
    public static SheetRange Bounded(S.Worksheet worksheet, SheetRange range)
    {
        if (Positions(range) <= MaxDeclaredCells)
        {
            return range;
        }

        SortedDictionary<int, List<int>> rows = [];
        SortedDictionary<int, List<int>> columns = [];
        var cells = 0L;
        foreach (var cell in worksheet.GetFirstChild<S.SheetData>()?.Elements<S.Row>().SelectMany(_ => _.Elements<S.Cell>()) ?? [])
        {
            var reference = cell.CellReference?.Value;
            var row = CellReference.RowOf(reference);
            var column = CellReference.ColumnOf(reference);
            if (!range.ContainsRow(row) ||
                column < range.FirstColumn ||
                column > range.LastColumn)
            {
                continue;
            }

            Held(rows, row).Add(column);
            Held(columns, column).Add(row);
            cells++;
        }

        if (cells == 0)
        {
            // A range is at most 16,384 columns wide, so taking rows off alone always brings it under
            return range with
            {
                LastRow = range.FirstRow + Math.Max(1, (int) (MaxDeclaredCells / range.ColumnCount)) - 1
            };
        }

        var limit = Math.Max(MaxDeclaredCells, cells * positionsPerCell);
        if (Positions(range) <= limit)
        {
            return range;
        }

        var rowEdges = new Edges(rows);
        var columnEdges = new Edges(columns);
        while (true)
        {
            var bounds = new SheetRange(rowEdges.First, columnEdges.First, rowEdges.Last, columnEdges.Last);
            if (Positions(bounds) <= limit)
            {
                return bounds;
            }

            // The last row on a tie, so a sheet is read from its start
            if (rowEdges.Fewest <= columnEdges.Fewest)
            {
                rowEdges.Drop(columnEdges);
            }
            else
            {
                columnEdges.Drop(rowEdges);
            }
        }
    }

    static long Positions(SheetRange range) =>
        (long) range.RowCount * range.ColumnCount;

    static List<int> Held(SortedDictionary<int, List<int>> lines, int index)
    {
        if (!lines.TryGetValue(index, out var held))
        {
            held = [];
            lines[index] = held;
        }

        return held;
    }

    /// <summary>
    /// The rows holding a cell, or the columns, between a first and a last that move inwards. Each
    /// knows how many cells it still holds, which falls as lines across it are dropped.
    /// </summary>
    sealed class Edges
    {
        readonly int[] indexes;
        readonly List<int>[] crossings;
        readonly Dictionary<int, int> counts;
        int first;
        int last;

        public Edges(SortedDictionary<int, List<int>> lines)
        {
            indexes = [.. lines.Keys];
            crossings = [.. lines.Values];
            counts = lines.ToDictionary(_ => _.Key, _ => _.Value.Count);
            last = indexes.Length - 1;
        }

        public int First => indexes[first];

        public int Last => indexes[last];

        /// <summary>The cells the emptier of the two edges holds.</summary>
        public int Fewest => Math.Min(counts[First], counts[Last]);

        /// <summary>Drops the emptier edge, the last on a tie, and its cells from the lines across it.</summary>
        public void Drop(Edges across)
        {
            var position = counts[Last] <= counts[First] ? last-- : first++;
            foreach (var index in crossings[position])
            {
                across.counts[index]--;
            }

            Settle();
            across.Settle();
        }

        // An edge that has lost its last cell is no edge
        void Settle()
        {
            while (first < last &&
                   counts[First] == 0)
            {
                first++;
            }

            while (first < last &&
                   counts[Last] == 0)
            {
                last--;
            }
        }
    }
}
