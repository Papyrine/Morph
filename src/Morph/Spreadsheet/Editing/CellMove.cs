/// <summary>
/// Cells cut and pasted elsewhere, on their own sheet or another, and what that does to whatever names them.
/// The rules are Excel's, probed over COM (Excel 16, 2026-12-24) and held against every range of eight rows
/// under forty-one cuts:
///
/// <list type="bullet">
/// <item>A reference to cells that were all cut follows them, to their new sheet too, its <c>$</c>s as they
/// were.</item>
/// <item>One to cells of which an end was cut, across its whole width, and moved along it, stretches after
/// that end when the cells were moved outwards — <c>SUM(A1:A4)</c> with A4 cut to A8 is <c>SUM(A1:A8)</c> — or
/// to within the range. Moved elsewhere on the sheet they leave it as it was, and moved to another sheet they
/// leave it with the rest.</item>
/// <item>One to cells that were all pasted over is <c>#REF!</c>; one that lost an end to cells pasted over it
/// and past it is left with the rest.</item>
/// <item>One to cells of which only the middle was cut or pasted over is as it was.</item>
/// </list>
/// </summary>
/// <param name="source">The sheet cut from.</param>
/// <param name="from">The cells cut.</param>
/// <param name="target">The sheet pasted on.</param>
/// <param name="rows">How many rows further down they are pasted.</param>
/// <param name="columns">How many columns further along.</param>
sealed class CellMove(string source, SheetRange from, string target, int rows, int columns) : CellMovement
{
    public SheetRange From { get; } = from;

    /// <summary>The cells pasted over.</summary>
    public SheetRange Landing { get; } = Offset(from, rows, columns);

    /// <summary>Whether they stay on their sheet.</summary>
    public bool SameSheet { get; } = Same(source, target);

    /// <summary>
    /// The cells pasted over by ones with a validation, which takes the place of theirs. Pasted over by cells
    /// without one they keep their own.
    /// </summary>
    public List<SheetRange> Validated { get; } = [];

    /// <summary>Where a range of the cells cut goes.</summary>
    public SheetRange Moved(SheetRange range) =>
        Offset(range, rows, columns);

    static SheetRange Offset(SheetRange range, int rows, int columns) =>
        new(range.FirstRow + rows, range.FirstColumn + columns, range.LastRow + rows, range.LastColumn + columns);

    static bool Same(string? sheet, string other) =>
        string.Equals(sheet, other, StringComparison.OrdinalIgnoreCase);

    public override bool Concerns(string sheet) =>
        Same(sheet, source) ||
        Same(sheet, target);

    public override string? Landed(string sheet, int row, int column)
    {
        if (SameSheet ||
            !Same(sheet, source) ||
            !Covers(From, new(row, column, row, column)))
        {
            return null;
        }

        return target;
    }

    public override string Formula(string formula, string? ownSheet, string? ownTable = null, string? landed = null) =>
        Formula(formula, ownSheet, landed, false);

    /// <summary>
    /// A rule stays on a cell pasted over, and goes on reading that cell: the highlight of a list's values
    /// is on the value pasted into it.
    /// </summary>
    public override string RuleFormula(string formula, string sheet, AreaPiece cells)
    {
        var over = cells.From == cells.To &&
                   cells.Sheet == null &&
                   Same(sheet, target) &&
                   Covers(Landing, cells.From);
        return Formula(formula, sheet, cells.Sheet, over);
    }

    string Formula(string formula, string? ownSheet, string? landed, bool pastedOver) =>
        FormulaRewriter.Rewrite(formula, _ =>
        {
            if (_ is not {Kind: FormulaTokenKind.Reference, Reference: { } reference} ||
                reference.Shape == ReferenceShape.Invalid ||
                (_.Sheet ?? ownSheet) is not { } named)
            {
                return null;
            }

            var (sheet, moved) = Adjust(named, reference, pastedOver);
            var qualifier = _.Text[..(_.ReferenceStart - _.Start)];
            var written = qualifier;
            if (_.Sheet == null)
            {
                if (!Same(landed ?? ownSheet, sheet))
                {
                    written = SheetNames.Spelled(sheet) + "!";
                }
            }
            else if (!Same(sheet, named))
            {
                written = SheetNames.Spelled(sheet) + "!";
            }

            if (moved == reference &&
                written == qualifier)
            {
                return null;
            }

            return (_.Start, _.Length, written + moved.Write());
        });

    // What a reference names once the cells have moved, and on which sheet; one made in a cell pasted over
    // names what was pasted.
    (string Sheet, FormulaReference Reference) Adjust(string sheet, FormulaReference reference, bool pastedOver)
    {
        var (firstRow, firstColumn, lastRow, lastColumn) = reference.Bounds;
        var range = new SheetRange(firstRow, firstColumn, lastRow, lastColumn);
        if (Same(sheet, source))
        {
            if (Covers(From, range))
            {
                return (target, Placed(reference, Moved(range)));
            }

            if (SameSheet)
            {
                if (Stretched(range) is { } stretched)
                {
                    return (sheet, Placed(reference, stretched));
                }
            }
            else if (Trimmed(range, From, false) is { } left)
            {
                return (sheet, Placed(reference, left));
            }
        }

        if (Same(sheet, target) &&
            !pastedOver)
        {
            if (Covers(Landing, range))
            {
                return (sheet, reference with
                {
                    Shape = ReferenceShape.Invalid
                });
            }

            if (Trimmed(range, Landing, true) is { } left)
            {
                return (sheet, Placed(reference, left));
            }
        }

        return (sheet, reference);
    }

    // A range with an end cut and moved along it; null when that leaves it as it was.
    SheetRange? Stretched(SheetRange range)
    {
        if (columns == 0 &&
            AcrossRows(range, From) &&
            Stretched((range.FirstRow, range.LastRow), (From.FirstRow, From.LastRow), rows) is var (firstRow, lastRow))
        {
            return range with
            {
                FirstRow = firstRow,
                LastRow = lastRow
            };
        }

        if (rows == 0 &&
            AcrossColumns(range, From) &&
            Stretched((range.FirstColumn, range.LastColumn), (From.FirstColumn, From.LastColumn), columns) is var (firstColumn, lastColumn))
        {
            return range with
            {
                FirstColumn = firstColumn,
                LastColumn = lastColumn
            };
        }

        return null;
    }

    static (int First, int Last)? Stretched((int First, int Last) range, (int First, int Last) cut, int by)
    {
        if (cut.First > range.Last ||
            cut.Last < range.First)
        {
            return null;
        }

        var takesFirst = cut.First <= range.First;
        var takesLast = cut.Last >= range.Last;
        if (takesFirst == takesLast)
        {
            return null;
        }

        var landing = (First: cut.First + by, Last: cut.Last + by);
        var outwards = takesFirst == by < 0;
        if (!outwards &&
            (landing.First > range.Last || landing.Last < range.First))
        {
            return null;
        }

        // The end where it is now, and the rest of the range but for what it was pasted over.
        (int First, int Last) end;
        (int First, int Last) rest;
        if (takesFirst)
        {
            end = (range.First + by, cut.Last + by);
            rest = (cut.Last + 1, range.Last);
        }
        else
        {
            end = (cut.First + by, range.Last + by);
            rest = (range.First, cut.First - 1);
        }

        if (landing.First > rest.First ||
            landing.Last < rest.Last)
        {
            if (landing.First <= rest.First &&
                landing.Last >= rest.First)
            {
                rest.First = landing.Last + 1;
            }
            else if (landing.Last >= rest.Last &&
                     landing.First <= rest.Last)
            {
                rest.Last = landing.First - 1;
            }
        }

        return (Math.Min(end.First, rest.First), Math.Max(end.Last, rest.Last));
    }

    // What is left of a range that cells taken from its sheet, or pasted over it, take an end of; null when
    // they take none, or its middle. Cells pasted over have to reach past the end they take.
    static SheetRange? Trimmed(SheetRange range, SheetRange taken, bool past)
    {
        if (AcrossRows(range, taken) &&
            Trimmed((range.FirstRow, range.LastRow), (taken.FirstRow, taken.LastRow), past) is var (firstRow, lastRow))
        {
            return range with
            {
                FirstRow = firstRow,
                LastRow = lastRow
            };
        }

        if (AcrossColumns(range, taken) &&
            Trimmed((range.FirstColumn, range.LastColumn), (taken.FirstColumn, taken.LastColumn), past) is var (firstColumn, lastColumn))
        {
            return range with
            {
                FirstColumn = firstColumn,
                LastColumn = lastColumn
            };
        }

        return null;
    }

    static (int First, int Last)? Trimmed((int First, int Last) range, (int First, int Last) taken, bool past)
    {
        var beyond = 0;
        if (past)
        {
            beyond = 1;
        }

        if (taken.First <= range.First - beyond &&
            taken.Last >= range.First &&
            taken.Last < range.Last)
        {
            return (taken.Last + 1, range.Last);
        }

        if (taken.Last >= range.Last + beyond &&
            taken.First <= range.Last &&
            taken.First > range.First)
        {
            return (range.First, taken.First - 1);
        }

        return null;
    }

    // Whether cells take rows of a range from side to side. Whole columns have no end to take.
    static bool AcrossRows(SheetRange range, SheetRange cells) =>
        cells.FirstColumn <= range.FirstColumn &&
        cells.LastColumn >= range.LastColumn &&
        range.RowCount < CellReference.MaxRow;

    static bool AcrossColumns(SheetRange range, SheetRange cells) =>
        cells.FirstRow <= range.FirstRow &&
        cells.LastRow >= range.LastRow &&
        range.ColumnCount < CellReference.MaxColumn;

    // The reference to a range, its ends in order, each as absolute as it was; the very one when it names the
    // range already, whichever way round.
    static FormulaReference Placed(FormulaReference reference, SheetRange range)
    {
        if (reference.Bounds == (range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn))
        {
            return reference;
        }

        if (reference.FirstRow > reference.LastRow)
        {
            reference = reference with
            {
                FirstRowAbsolute = reference.LastRowAbsolute,
                LastRowAbsolute = reference.FirstRowAbsolute
            };
        }

        if (reference.FirstColumn > reference.LastColumn)
        {
            reference = reference with
            {
                FirstColumnAbsolute = reference.LastColumnAbsolute,
                LastColumnAbsolute = reference.FirstColumnAbsolute
            };
        }

        return reference with
        {
            FirstRow = range.FirstRow,
            LastRow = range.LastRow,
            FirstColumn = range.FirstColumn,
            LastColumn = range.LastColumn
        };
    }

    // How many of the rows cut, and of those pasted over, an end of a range is followed through one by one.
    const int followed = 32;

    public override IEnumerable<int> Edges(bool rows)
    {
        foreach (var cells in new[] {From, Landing})
        {
            var (first, last) = (cells.FirstColumn, cells.LastColumn);
            if (rows)
            {
                (first, last) = (cells.FirstRow, cells.LastRow);
            }

            // An end among them can go to where they stop, as far from each cell of a rule as from no other.
            for (var index = first; index <= Math.Min(last, first + followed); index++)
            {
                yield return index;
            }

            yield return last + 1;
        }
    }

    public override IEnumerable<AreaPiece> Pieces(string sheet, SheetRange area, bool alone)
    {
        var staying = new List<SheetRange>
        {
            area
        };
        var cut = area.Intersect(From);
        var moves = Same(sheet, source) &&
                    !cut.IsEmpty;
        if (moves)
        {
            staying = Without(area, From);
        }

        if (Same(sheet, target))
        {
            // Those pasted over apart from the rest.
            staying =
            [
                .. staying.SelectMany(_ => Without(_, Landing)),
                .. staying.Select(_ => _.Intersect(Landing)).Where(_ => !_.IsEmpty)
            ];
            if (alone)
            {
                foreach (var taken in Validated)
                {
                    staying = staying.SelectMany(_ => Without(_, taken)).ToList();
                }
            }
        }

        foreach (var piece in staying)
        {
            yield return new(piece, piece.FirstRow, piece.FirstColumn, piece);
        }

        if (moves)
        {
            var moved = Moved(cut);
            yield return new(cut, moved.FirstRow, moved.FirstColumn, moved, Landed(sheet, cut.FirstRow, cut.FirstColumn));
        }
    }

    /// <summary>What is left of a range with some cells taken out: above them, beside them and below.</summary>
    public static List<SheetRange> Without(SheetRange range, SheetRange taken)
    {
        var cut = range.Intersect(taken);
        if (cut.IsEmpty)
        {
            return [range];
        }

        List<SheetRange> left =
        [
            range with
            {
                LastRow = cut.FirstRow - 1
            },
            cut with
            {
                FirstColumn = range.FirstColumn,
                LastColumn = cut.FirstColumn - 1
            },
            cut with
            {
                FirstColumn = cut.LastColumn + 1,
                LastColumn = range.LastColumn
            },
            range with
            {
                FirstRow = cut.LastRow + 1
            }
        ];
        return left.Where(_ => !_.IsEmpty).ToList();
    }

    static bool Covers(SheetRange outer, SheetRange inner) =>
        outer.FirstRow <= inner.FirstRow &&
        outer.LastRow >= inner.LastRow &&
        outer.FirstColumn <= inner.FirstColumn &&
        outer.LastColumn >= inner.LastColumn;
}
