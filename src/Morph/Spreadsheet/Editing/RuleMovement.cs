/// <summary>
/// What an edit that moves cells makes of a rule — a conditional format or a validation — whose formula is
/// written once for every cell it covers.
///
/// The formula is written for one cell, the top left of the box around all the rule's areas, and reads in
/// each other cell as it would copied there, wrapping round the sheet's edges: the anchor of
/// <c>C5:C10 A1:A3</c> is A1, so <c>C5&gt;6</c> is about E9 in C5. Excel therefore changes a rule cell by cell
/// (Excel 16 over COM, 2026-12-24): each cell's own formula is moved as a formula in that cell would be, and
/// the cells whose formulas then read alike are one rule again. So <c>A2:A10 | $B2&gt;3</c> with row 2 deleted
/// is <c>A2:A9 | $B2&gt;3</c>, where moving the text would lose B2 and every cell with it; and
/// <c>A2:A10 | $B5&gt;3</c> with row 5 deleted is three rules, of which only A2, which read B5, is
/// <c>#REF!</c>.
/// </summary>
static class RuleMovement
{
    /// <summary>
    /// The rules one becomes: none when all its cells went, and more than one where its cells no longer
    /// read alike. Null when its areas or a formula cannot be read.
    /// </summary>
    /// <param name="ranges">The areas covered, as <c>sqref</c> spells them.</param>
    /// <param name="formulas">The rule's formulas, without their <c>=</c>.</param>
    /// <param name="sheet">The sheet the rule is on.</param>
    /// <param name="movement">The edit.</param>
    /// <param name="alone">Whether a cell has one such rule at most, as it has one validation.</param>
    public static List<RulePart>? Parts(string? ranges, IReadOnlyList<string> formulas, string sheet, CellMovement movement, bool alone = false)
    {
        if (Areas(ranges) is not { } areas)
        {
            return null;
        }

        var anchor = Anchor(areas);
        var rows = new SortedSet<int>();
        var columns = new SortedSet<int>();
        var concerned = movement.Concerns(sheet);
        foreach (var formula in formulas)
        {
            List<FormulaToken> tokens;
            try
            {
                tokens = FormulaLexer.Tokenize(formula);
            }
            catch (FormulaSyntaxException)
            {
                return null;
            }

            foreach (var token in tokens)
            {
                if (token.Reference is { } reference &&
                    movement.Concerns(token.Sheet ?? sheet))
                {
                    concerned = true;
                    Cuts(reference, anchor, movement, rows, columns);
                }
            }
        }

        if (!concerned)
        {
            return [new(ranges!, formulas)];
        }

        // The cells whose formulas read alike, each formula written as it reads in A1.
        var groups = new List<(string? Sheet, string[] Formulas, List<(int Area, SheetRange Range)> Ranges)>();
        var byText = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var area = 0; area < areas.Count; area++)
        {
            foreach (var piece in movement.Pieces(sheet, areas[area], alone))
            {
                foreach (var block in Blocks(piece, rows, columns))
                {
                    var texts = formulas
                        .Select(_ => InFirstCell(_, anchor, block, sheet, movement))
                        .ToArray();
                    var key = string.Join('\0', texts.Prepend(block.Sheet ?? string.Empty));
                    if (!byText.TryGetValue(key, out var index))
                    {
                        index = groups.Count;
                        byText[key] = index;
                        groups.Add((block.Sheet, texts, []));
                    }

                    // Cells pasted over others that read the same rule are covered once.
                    List<SheetRange> covered = [block.To];
                    foreach (var (_, taken) in groups[index].Ranges)
                    {
                        covered = covered.SelectMany(_ => CellMove.Without(_, taken)).ToList();
                    }

                    groups[index].Ranges.AddRange(covered.Select(_ => (area, _)));
                }
            }
        }

        return groups.Select(_ => Part(_.Sheet, _.Formulas, _.Ranges, groups.Count > 1)).ToList();

        RulePart Part(string? on, string[] texts, List<(int Area, SheetRange Range)> found, bool split)
        {
            var merged = found
                .GroupBy(_ => _.Area)
                .SelectMany(_ => Merged(_.Select(each => each.Range)))
                .ToList();
            if (split)
            {
                merged = [.. merged.OrderBy(_ => _.FirstRow).ThenBy(_ => _.FirstColumn)];
            }

            var place = Anchor(merged);
            var written = texts
                .Select((text, index) =>
                {
                    var moved = Copied(text, place.Row - 1, place.Column - 1);
                    // A formula nothing happened to keeps its own spelling, $b2 say.
                    if (moved == Copied(formulas[index], 0, 0))
                    {
                        return formulas[index];
                    }

                    return moved;
                })
                .ToList();
            var spelled = string.Join(' ', merged.Select(Spelled));
            if (merged.SequenceEqual(areas))
            {
                spelled = ranges!;
            }

            return new(spelled, written, on);
        }
    }

    // The areas a rule covers; null when one of them cannot be read.
    static List<SheetRange>? Areas(string? ranges)
    {
        var areas = new List<SheetRange>();
        foreach (var part in (ranges ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (CellReference.ParseArea(part) is not { } area)
            {
                return null;
            }

            areas.Add(area);
        }

        if (areas.Count == 0)
        {
            return null;
        }

        return areas;
    }

    static (int Row, int Column) Anchor(List<SheetRange> areas) =>
        (areas.Min(_ => _.FirstRow), areas.Min(_ => _.FirstColumn));

    static string Spelled(SheetRange range)
    {
        if (range is {RowCount: 1, ColumnCount: 1})
        {
            return CellReference.Format(range.FirstColumn, range.FirstRow);
        }

        return $"{CellReference.Format(range.FirstColumn, range.FirstRow)}:{CellReference.Format(range.LastColumn, range.LastRow)}";
    }

    // The rows and columns of the rule's cells from which an end of a reference meets an edge of the edit, or
    // comes round to the sheet's other end: on either side of one, the cells' formulas can part.
    static void Cuts(FormulaReference reference, (int Row, int Column) anchor, CellMovement movement, SortedSet<int> rows, SortedSet<int> columns)
    {
        if (reference.Shape == ReferenceShape.Invalid)
        {
            return;
        }

        if (reference.Shape != ReferenceShape.Columns)
        {
            Add(rows, true, anchor.Row, CellReference.MaxRow, reference.FirstRow, reference.FirstRowAbsolute);
            Add(rows, true, anchor.Row, CellReference.MaxRow, reference.LastRow, reference.LastRowAbsolute);
        }

        if (reference.Shape != ReferenceShape.Rows)
        {
            Add(columns, false, anchor.Column, CellReference.MaxColumn, reference.FirstColumn, reference.FirstColumnAbsolute);
            Add(columns, false, anchor.Column, CellReference.MaxColumn, reference.LastColumn, reference.LastColumnAbsolute);
        }

        void Add(SortedSet<int> cuts, bool along, int from, int max, int end, bool absolute)
        {
            if (absolute)
            {
                return;
            }

            cuts.Add(Round(from + 1 - end, max));
            foreach (var edge in movement.Edges(along))
            {
                cuts.Add(Round(from + edge - end, max));
            }
        }
    }

    // A row (or column) counted on round the sheet's edge, as a rule's relative reference goes.
    static int Round(int value, int max) =>
        ((value - 1) % max + max) % max + 1;

    // A piece cut where the rule's formulas can part.
    static IEnumerable<AreaPiece> Blocks(AreaPiece piece, SortedSet<int> rows, SortedSet<int> columns)
    {
        foreach (var (firstRow, lastRow) in Stretches(piece.From.FirstRow, piece.From.LastRow, rows))
        {
            foreach (var (firstColumn, lastColumn) in Stretches(piece.From.FirstColumn, piece.From.LastColumn, columns))
            {
                var from = new SheetRange(firstRow, firstColumn, lastRow, lastColumn);
                var row = piece.Row + firstRow - piece.From.FirstRow;
                var column = piece.Column + firstColumn - piece.From.FirstColumn;
                var to = piece.To;
                if (piece.To.RowCount == piece.From.RowCount)
                {
                    to = to with
                    {
                        FirstRow = piece.To.FirstRow + firstRow - piece.From.FirstRow,
                        LastRow = piece.To.FirstRow + lastRow - piece.From.FirstRow
                    };
                }

                if (piece.To.ColumnCount == piece.From.ColumnCount)
                {
                    to = to with
                    {
                        FirstColumn = piece.To.FirstColumn + firstColumn - piece.From.FirstColumn,
                        LastColumn = piece.To.FirstColumn + lastColumn - piece.From.FirstColumn
                    };
                }

                yield return new(from, row, column, to, piece.Sheet);
            }
        }
    }

    static IEnumerable<(int First, int Last)> Stretches(int first, int last, SortedSet<int> cuts)
    {
        if (first < last)
        {
            foreach (var cut in cuts.GetViewBetween(first + 1, last))
            {
                yield return (first, cut - 1);
                first = cut;
            }
        }

        yield return (first, last);
    }

    // Pieces of one area that stand against each other made one again: down first, then across.
    static List<SheetRange> Merged(IEnumerable<SheetRange> pieces)
    {
        var down = new List<SheetRange>();
        foreach (var piece in pieces.OrderBy(_ => _.FirstColumn).ThenBy(_ => _.LastColumn).ThenBy(_ => _.FirstRow))
        {
            if (down.Count > 0 &&
                down[^1] is var above &&
                above.FirstColumn == piece.FirstColumn &&
                above.LastColumn == piece.LastColumn &&
                above.LastRow == piece.FirstRow - 1)
            {
                down[^1] = above.Union(piece);
                continue;
            }

            down.Add(piece);
        }

        var across = new List<SheetRange>();
        foreach (var piece in down.OrderBy(_ => _.FirstRow).ThenBy(_ => _.LastRow).ThenBy(_ => _.FirstColumn))
        {
            if (across.Count > 0 &&
                across[^1] is var left &&
                left.FirstRow == piece.FirstRow &&
                left.LastRow == piece.LastRow &&
                left.LastColumn == piece.FirstColumn - 1)
            {
                across[^1] = left.Union(piece);
                continue;
            }

            across.Add(piece);
        }

        return across;
    }

    /// <summary>
    /// A rule's formula as the edit leaves it in a block's cells, written as it would read in A1: each
    /// reference is read in the block's first cell, moved, and written from where that cell is now.
    ///
    /// A reference that comes round the sheet's edge is not to those far cells but to none, as a rule
    /// comparing each cell with the one above it has in row 1 (<c>A1:A20 | A1=A1048576</c>), and keeps its
    /// distance. Excel moves it as if the far cells were meant, for every cell of the rule at once (over
    /// COM, 2026-12-24): a row inserted at 5 makes that rule <c>A1=#REF!</c> in A1:A5.
    /// </summary>
    static string InFirstCell(string formula, (int Row, int Column) anchor, AreaPiece block, string sheet, CellMovement movement) =>
        FormulaRewriter.Rewrite(formula, _ =>
        {
            if (_.Reference is not { } reference ||
                reference.Shape == ReferenceShape.Invalid)
            {
                return null;
            }

            var length = _.Start + _.Length - _.ReferenceStart;
            if (ComesRound(reference, anchor, block.From, movement))
            {
                return (_.ReferenceStart, length, Moved(reference, 1 - anchor.Row, 1 - anchor.Column).Write());
            }

            var here = Moved(reference, block.From.FirstRow - anchor.Row, block.From.FirstColumn - anchor.Column);
            var qualifier = _.Text[..(_.ReferenceStart - _.Start)];
            var moved = movement.RuleFormula(qualifier + here.Write(), sheet, block);
            return (_.Start, _.Length, Copied(moved, 1 - block.Row, 1 - block.Column));
        });

    // Whether a rule's reference, read in a cell, goes past an edge of the sheet that the edit moves cells to
    // or from, and comes round to the other side. Of the two ways a relative row can be read, so many up or so
    // many down, it is the shorter.
    static bool ComesRound(FormulaReference reference, (int Row, int Column) anchor, SheetRange cell, CellMovement movement)
    {
        return (reference.Shape != ReferenceShape.Columns &&
                movement.Edges(true).Any() &&
                (Off(reference.FirstRow, reference.FirstRowAbsolute, anchor.Row, cell.FirstRow, CellReference.MaxRow) ||
                 Off(reference.LastRow, reference.LastRowAbsolute, anchor.Row, cell.FirstRow, CellReference.MaxRow))) ||
               (reference.Shape != ReferenceShape.Rows &&
                movement.Edges(false).Any() &&
                (Off(reference.FirstColumn, reference.FirstColumnAbsolute, anchor.Column, cell.FirstColumn, CellReference.MaxColumn) ||
                 Off(reference.LastColumn, reference.LastColumnAbsolute, anchor.Column, cell.FirstColumn, CellReference.MaxColumn)));

        static bool Off(int end, bool absolute, int from, int cell, int max)
        {
            if (absolute)
            {
                return false;
            }

            var distance = end - from;
            if (distance > max / 2)
            {
                distance -= max;
            }
            else if (distance < -max / 2)
            {
                distance += max;
            }

            return cell + distance < 1 ||
                   cell + distance > max;
        }
    }

    // A formula as it reads so many cells on, its references each spelled one way.
    static string Copied(string formula, int rows, int columns) =>
        FormulaRewriter.Rewrite(formula, _ =>
        {
            if (_.Reference is not { } reference ||
                reference.Shape == ReferenceShape.Invalid)
            {
                return null;
            }

            return (_.ReferenceStart, _.Start + _.Length - _.ReferenceStart, Moved(reference, rows, columns).Write());
        });

    // A reference so many cells on, coming round the sheet's edges, its ends in order: two that read alike are
    // then spelled alike.
    static FormulaReference Moved(FormulaReference reference, int rows, int columns)
    {
        if (reference.Shape != ReferenceShape.Columns)
        {
            reference = reference with
            {
                FirstRow = Move(reference.FirstRow, reference.FirstRowAbsolute, rows, CellReference.MaxRow),
                LastRow = Move(reference.LastRow, reference.LastRowAbsolute, rows, CellReference.MaxRow)
            };
            if (reference.FirstRow > reference.LastRow ||
                (reference.FirstRow == reference.LastRow && reference.LastRowAbsolute))
            {
                reference = reference with
                {
                    FirstRow = reference.LastRow,
                    LastRow = reference.FirstRow,
                    FirstRowAbsolute = reference.LastRowAbsolute,
                    LastRowAbsolute = reference.FirstRowAbsolute
                };
            }
        }

        if (reference.Shape != ReferenceShape.Rows)
        {
            reference = reference with
            {
                FirstColumn = Move(reference.FirstColumn, reference.FirstColumnAbsolute, columns, CellReference.MaxColumn),
                LastColumn = Move(reference.LastColumn, reference.LastColumnAbsolute, columns, CellReference.MaxColumn)
            };
            if (reference.FirstColumn > reference.LastColumn ||
                (reference.FirstColumn == reference.LastColumn && reference.LastColumnAbsolute))
            {
                reference = reference with
                {
                    FirstColumn = reference.LastColumn,
                    LastColumn = reference.FirstColumn,
                    FirstColumnAbsolute = reference.LastColumnAbsolute,
                    LastColumnAbsolute = reference.FirstColumnAbsolute
                };
            }
        }

        return reference;
    }

    static int Move(int value, bool absolute, int by, int max)
    {
        if (absolute)
        {
            return value;
        }

        return Round(value + by, max);
    }
}
