static partial class FormulaFunctions
{
    static void RegisterLookup(Action<FormulaFunction> add)
    {
        var each = Each(add);
        add(Taking(new("VLOOKUP", 3, 4, _ => TableLookup(_, true)), ArgumentKind.One, ArgumentKind.Chosen, ArgumentKind.EachWithin, ArgumentKind.One));
        add(Taking(new("HLOOKUP", 3, 4, _ => TableLookup(_, false)), ArgumentKind.One, ArgumentKind.Chosen, ArgumentKind.EachWithin, ArgumentKind.One));
        add(Taking(new("MATCH", 2, 3, Match), ArgumentKind.Each, ArgumentKind.Whole, ArgumentKind.Each));
        add(Taking(new("INDEX", 2, 4, Index), ArgumentKind.Array, ArgumentKind.One) with
        {
            Picks = true
        });
        add(Taking(new("XLOOKUP", 3, 6, XLookup), ArgumentKind.One, ArgumentKind.Array, ArgumentKind.Array, ArgumentKind.Chosen, ArgumentKind.One));
        add(Taking(new("XMATCH", 2, 4, XMatch), ArgumentKind.One, ArgumentKind.Array, ArgumentKind.One));
        add(Taking(new("LOOKUP", 2, 3, Lookup), ArgumentKind.Each, ArgumentKind.Array));
        add(Picking(new("CHOOSE", 2, 255, Choose)));
        add(Taking(new("ROW", 0, 1, _ => Position(_, true)), ArgumentKind.Chosen));
        add(Taking(new("COLUMN", 0, 1, _ => Position(_, false)), ArgumentKind.Chosen));
        add(Taking(new("ROWS", 1, 1, _ => Extent(_, true)), ArgumentKind.Array));
        add(Taking(new("COLUMNS", 1, 1, _ => Extent(_, false)), ArgumentKind.Array));
        add(Taking(new("ANCHORARRAY", 1, 1, Filled), ArgumentKind.Cells) with
        {
            MakesReferences = true
        });
        add(Taking(new("OFFSET", 3, 5, Offset), ArgumentKind.Whole, ArgumentKind.Each) with
        {
            Volatile = true,
            MakesReferences = true,
            Picks = true
        });
        add(Taking(new("INDIRECT", 1, 2, Indirect), ArgumentKind.Each, ArgumentKind.One) with
        {
            Volatile = true,
            MakesReferences = true,
            Picks = true
        });
        each(new("ADDRESS", 2, 5, Address));
    }

    // What VLOOKUP, HLOOKUP and MATCH look for: a blank cell's is 0.
    static FormulaValue Wanted(FunctionArguments args)
    {
        var wanted = args.Scalar(0);
        if (wanted.IsBlank)
        {
            return Number(0);
        }

        return wanted;
    }

    static FormulaValue TableLookup(FunctionArguments args, bool vertical)
    {
        var wanted = Wanted(args);
        if (wanted.IsError)
        {
            return wanted;
        }

        var table = args.Raw(1);
        if (table.IsError)
        {
            return table;
        }

        if (table is
            {
                IsReference: false,
                IsArray: false
            })
        {
            return Error(FormulaError.Value);
        }

        // A list of columns is one lookup, answered for each of them.
        var which = args.Raw(2);
        if (!which.IsArray)
        {
            which = Integer(args, 2, 0);
            if (which.IsError)
            {
                return which;
            }
        }

        // VLOOKUP(A2,D:E,2,) looks for the very same, the last argument being there and nothing.
        var approximate = args.Count < 4 ? FormulaValue.True : args.Boolean(3);
        if (approximate.IsError)
        {
            return approximate;
        }

        var evaluator = args.Evaluator;
        var (rows, columns) = Size(evaluator, table);
        var across = vertical ? columns : rows;
        var keys = new LookupVector(evaluator, table, vertical ? rows : columns, vertical);
        var found = approximate.Boolean ? keys.Approximate(wanted, false) : keys.Exact(wanted);

        if (found < 0)
        {
            return Error(FormulaError.NotAvailable);
        }

        var places = FormulaEvaluator.Map(
            which,
            _ =>
            {
                var place = FormulaCoercion.ToNumber(_, args.DateSystem);
                if (place.IsError)
                {
                    return which.IsArray && _.IsText ? Error(FormulaError.Reference) : place;
                }

                return Math.Truncate(place.Number) switch
                {
                    < 1 => Error(FormulaError.Value),
                    var number when number > across => Error(FormulaError.Reference),
                    var number => Number(number)
                };
            });

        // Typed, one that is none of the table's columns is the answer to them all.
        if (evaluator.Spills &&
            places.IsArray &&
            places.Array.Cast<FormulaValue>().FirstOrDefault(_ => _.IsError) is {IsError: true} wrong)
        {
            return wrong;
        }

        return FormulaEvaluator.Map(
            places,
            _ =>
            {
                if (_.IsError)
                {
                    return _;
                }

                var offset = (int) _.Number - 1;
                return vertical ? At(evaluator, table, found, offset) : At(evaluator, table, offset, found);
            });
    }

    // A one-row or one-column range or array, null for one that is neither.
    static LookupVector? Vector(FormulaEvaluator evaluator, FormulaValue source, RememberedArray? remembered)
    {
        var (rows, columns) = Size(evaluator, source);
        if (rows == 1)
        {
            return new(evaluator, source, columns, false, remembered);
        }

        if (columns == 1)
        {
            return new(evaluator, source, rows, true, remembered);
        }

        return null;
    }

    // LOOKUP finds the last value that is not past the one wanted, and answers with what stands there in its results
    // or, where it has none, at the end of the row or column it was found in: the first row of a table wider than it
    // is tall, and else the first column. An error among what it goes along is passed over, so
    // LOOKUP(2,1/((A2:A9=A2)*(B2:B9=B2)),C2:C9) finds the last row where both hold.
    static FormulaValue Lookup(FunctionArguments args)
    {
        var wanted = Wanted(args);
        if (wanted.IsError)
        {
            return wanted;
        }

        var hasResults = args.Count > 2;
        if (args.IsMissing(1) ||
            (hasResults && args.IsMissing(2)))
        {
            return Error(FormulaError.Value);
        }

        var evaluator = args.Evaluator;
        using var within = args.Within(1);
        var comparisons = LastHeld(evaluator, args.Node(1), wanted);
        var remembered = comparisons == null ? evaluator.Remembered(args.Node(1)) : null;
        var lookIn = comparisons == null ? remembered?.Values ?? args.Raw(1) : FormulaValue.FromArea(comparisons.Size);
        if (lookIn.IsError)
        {
            return lookIn;
        }

        var (rows, columns) = Size(evaluator, lookIn);
        var down = rows >= columns;
        var found = comparisons == null
            ? new LookupVector(evaluator, lookIn, down ? rows : columns, down, remembered).Approximate(wanted, false)
            : ComparedPlaces.Find(evaluator, comparisons, true);
        if (found < 0)
        {
            return Error(FormulaError.NotAvailable);
        }

        if (!hasResults)
        {
            return down ? At(evaluator, lookIn, found, columns - 1) : At(evaluator, lookIn, rows - 1, found);
        }

        var results = args.Raw(2);
        if (results.IsError)
        {
            return results;
        }

        var (tall, wide) = results.IsReference ? (results.Area.Rows, results.Area.Columns) : Size(evaluator, results);
        if ((tall > 1 && wide > 1) ||
            (!results.IsReference && found >= Math.Max(tall, wide)))
        {
            return Error(FormulaError.NotAvailable);
        }

        // Results that lie the other way are gone along all the same, and cells past their end.
        return tall > 1 || (wide == 1 && down) ? At(evaluator, results, found, 0) : At(evaluator, results, 0, found);
    }

    // The comparisons in 1/((A2:A9=A2)*(B2:B9=B2)), whose last place that is no error is where they all hold.
    static Comparisons? LastHeld(FormulaEvaluator evaluator, FormulaNode node, FormulaValue wanted) =>
        node is BinaryNode {Operator: "/", Left: NumberNode {Value: 1}, Right: var held} &&
        wanted is {IsNumber: true, Number: >= 1}
            ? ComparedPlaces.Read(evaluator, held, Number(1)) ?? ComparedPlaces.Read(evaluator, held, FormulaValue.True)
            : null;

    // What INDEX(x,0) and INDEX(x,) are of, which is all of x: they stand in MATCH and SUMPRODUCT to have x worked
    // cell by cell in an ordinary formula.
    static FormulaNode? Whole(FormulaNode node)
    {
        if (node is not CallNode {Name: "INDEX", Arguments: {Count: 2 or 3} arguments} ||
            arguments.Skip(1).Any(_ => _ is not (MissingNode or NumberNode {Value: 0})))
        {
            return null;
        }

        return arguments[0];
    }

    static FormulaValue Match(FunctionArguments args)
    {
        var wanted = Wanted(args);
        if (wanted.IsError)
        {
            return wanted;
        }

        var type = args.Count < 3 ? Number(1) : Integer(args, 2, 0);
        if (type.IsError)
        {
            return type;
        }

        var evaluator = args.Evaluator;
        var node = Whole(args.Node(1));
        using var within = node == null ? args.Within(1) : evaluator.Enter(ArrayWork.All);
        node ??= args.Node(1);
        if (type.Number == 0 &&
            ComparedPlaces.Read(evaluator, node, wanted) is { } comparisons)
        {
            var place = ComparedPlaces.Find(evaluator, comparisons, false);
            return place < 0 ? Error(FormulaError.NotAvailable) : Number(place + 1);
        }

        var remembered = evaluator.Remembered(node);
        if (remembered == null &&
            type.Number == 0 &&
            Place(evaluator, node, wanted) is { } among)
        {
            return among < 0 ? Error(FormulaError.NotAvailable) : Number(among + 1);
        }

        var lookIn = remembered?.Values ?? args.Raw(1);
        if (lookIn.IsError)
        {
            return lookIn;
        }

        if (Vector(evaluator, lookIn, remembered) is not { } vector)
        {
            return Error(FormulaError.NotAvailable);
        }

        var found = Math.Sign(type.Number) switch
        {
            0 => vector.Exact(wanted),
            1 => vector.Approximate(wanted, false),
            _ => vector.Approximate(wanted, true)
        };

        if (found < 0)
        {
            return Error(FormulaError.NotAvailable);
        }

        return Number(found + 1);
    }

    // The first place, counted from 0, of a number among those that operators make of ranges in an array formula,
    // MATCH(0,ABS(A2:A9-A2),0), or -1 where it is none of them; null where they make something else.
    static int? Place(FormulaEvaluator evaluator, FormulaNode node, FormulaValue wanted)
    {
        if (!wanted.IsNumber ||
            !evaluator.ArrayMode ||
            !evaluator.Book.Remembers)
        {
            return null;
        }

        var unsupported = evaluator.Unsupported;
        using var numbers = new ProductNumbers(evaluator);
        if (numbers.Array(node) is not { } array ||
            (array.Rows > 1 && array.Columns > 1))
        {
            evaluator.Unsupported = unsupported;
            return null;
        }

        return array.Numbers.Span.IndexOf(wanted.Number);
    }

    // INDEX of a range is a reference, so INDEX(A1:C9, 2, 3):C9 is a range, and ROW(INDEX(...)) a row.
    static FormulaValue Index(FunctionArguments args)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var row = args.Number(1, 0);
        if (row.IsError)
        {
            return row;
        }

        var column = args.Number(2, 0);
        if (column.IsError)
        {
            return column;
        }

        // Which of several ranges, of which there is never more than one here.
        var which = args.Number(3, args.Count > 3 ? 0 : 1);
        if (which.IsError)
        {
            return which;
        }

        if (row.Number < 0 ||
            column.Number < 0 ||
            which.Number < 1)
        {
            return Error(FormulaError.Value);
        }

        var evaluator = args.Evaluator;
        var (rows, columns) = source.IsReference ? (source.Area.Rows, source.Area.Columns) : Size(evaluator, source);
        var r = (int) row.Number;
        var c = (int) column.Number;

        // One number alone is the place along a row or a column. A range with several of both has no such place, while
        // an array has a row there.
        if (args.Count == 2)
        {
            if (rows == 1)
            {
                c = r;
                r = 1;
            }
            else if (columns == 1)
            {
                c = 1;
            }
            else if (source.IsReference)
            {
                return Error(FormulaError.Reference);
            }
        }

        if (r > rows ||
            c > columns ||
            which.Number >= 2)
        {
            return Error(FormulaError.Reference);
        }

        if (source.IsReference)
        {
            var area = source.Area;
            if (r > 0)
            {
                area = area with
                {
                    FirstRow = area.FirstRow + r - 1,
                    LastRow = area.FirstRow + r - 1
                };
            }

            if (c > 0)
            {
                area = area with
                {
                    FirstColumn = area.FirstColumn + c - 1,
                    LastColumn = area.FirstColumn + c - 1
                };
            }

            return FormulaValue.FromArea(area);
        }

        if (r == 0 &&
            c == 0)
        {
            return source;
        }

        var values = evaluator.ToArray(source);
        if (r > 0 &&
            c > 0)
        {
            return values[r - 1, c - 1];
        }

        return FormulaValue.FromArray(c == 0 ? RowOf(values, r - 1) : ColumnOf(values, c - 1));
    }

    // A row of an array, and a column, by its place from 0.
    static FormulaValue[,] RowOf(FormulaValue[,] values, int row)
    {
        var picked = new FormulaValue[1, values.GetLength(1)];
        for (var column = 0; column < picked.GetLength(1); column++)
        {
            picked[0, column] = values[row, column];
        }

        return picked;
    }

    static FormulaValue[,] ColumnOf(FormulaValue[,] values, int column)
    {
        var picked = new FormulaValue[values.GetLength(0), 1];
        for (var row = 0; row < picked.GetLength(0); row++)
        {
            picked[row, 0] = values[row, column];
        }

        return picked;
    }

    static FormulaValue XLookup(FunctionArguments args)
    {
        var wanted = args.Scalar(0);
        if (wanted.IsError)
        {
            return wanted;
        }

        var evaluator = args.Evaluator;
        using var within = args.Within(1);
        var results = args.Raw(2);
        if (Sought(args, wanted, 4, out var found, out var lookIn, out var isMade) is { } error)
        {
            return error;
        }

        if (results.IsError)
        {
            return results;
        }

        // The results are to have a row for each value of a column that is looked in, or a column for each of a row's,
        // whether it is found or not. Of a single cell they are one row or one column, which is the answer whole.
        var (lookRows, lookColumns) = Stated(lookIn);
        var (rows, columns) = Stated(results);
        var isSingle = lookRows == 1 && lookColumns == 1;
        var vertical = lookRows > 1 || (isSingle && rows == 1);
        var isAlike = isSingle ? rows == 1 || columns == 1 : AreAsLong(evaluator, lookIn, results, isMade || !lookIn.IsReference || !results.IsReference, vertical);
        if (!isAlike)
        {
            return Error(FormulaError.Value);
        }

        if (found < 0)
        {
            if (!args.IsMissing(3))
            {
                return args.Raw(3);
            }

            return Error(FormulaError.NotAvailable);
        }

        if (results.IsReference)
        {
            var area = results.Area;
            if (vertical)
            {
                return FormulaValue.FromArea(area with
                {
                    FirstRow = area.FirstRow + found,
                    LastRow = area.FirstRow + found
                });
            }

            return FormulaValue.FromArea(area with
            {
                FirstColumn = area.FirstColumn + found,
                LastColumn = area.FirstColumn + found
            });
        }

        var values = evaluator.ToArray(results);
        var picked = vertical ? RowOf(values, found) : ColumnOf(values, found);
        return picked.Length == 1 ? picked[0, 0] : FormulaValue.FromArray(picked);
    }

    // How many rows and columns something has, a whole column as many as there are in a sheet.
    static (int Rows, int Columns) Stated(FormulaValue value)
    {
        if (value.IsReference)
        {
            return (value.Area.Rows, value.Area.Columns);
        }

        return value.IsArray ? (value.Array.GetLength(0), value.Array.GetLength(1)) : (1, 1);
    }

    // Whether there are as many rows in one as in the other, or columns. Of a whole column that something was made of
    // there are only those that were worked out, and then as many are counted of the other, if it is one as it was.
    static bool AreAsLong(FormulaEvaluator evaluator, FormulaValue one, FormulaValue other, bool isMade, bool vertical)
    {
        return Length(one) == Length(other);

        int Length(FormulaValue value)
        {
            var (rows, columns) = value.IsReference && isMade ? Stated(FormulaValue.FromArea(evaluator.Cut(value.Area))) : Stated(value);
            return vertical ? rows : columns;
        }
    }

    // Where XLOOKUP and XMATCH find something in their second argument, by how it is to match and to be searched, which
    // are two arguments one after the other; or the error they are instead. What it looks in is something made of
    // ranges where comparisons are gone through instead, and is then of their size alone.
    static FormulaValue? Sought(FunctionArguments args, FormulaValue wanted, int modeIndex, out int found, out FormulaValue lookIn, out bool isMade)
    {
        found = -1;
        var evaluator = args.Evaluator;
        var isExact = args.IsMissing(modeIndex) || args.Node(modeIndex) is NumberNode {Value: 0};
        var comparisons = isExact ? ComparedPlaces.Read(evaluator, args.Node(1), wanted) : null;
        var remembered = comparisons == null ? evaluator.Remembered(args.Node(1)) : null;
        isMade = comparisons != null;
        lookIn = comparisons == null ? remembered?.Values ?? args.Raw(1) : FormulaValue.FromArea(comparisons.Size);
        if (lookIn.IsError)
        {
            return lookIn;
        }

        if (Vector(evaluator, lookIn, remembered) is not { } vector)
        {
            return Error(FormulaError.Value);
        }

        var mode = Integer(args, modeIndex, 0);
        if (mode.IsError)
        {
            return mode;
        }

        var search = Integer(args, modeIndex + 1, 1);
        if (search.IsError)
        {
            return search;
        }

        var backwards = search.Number < 0;
        var side = mode.Number is -1 or 1 ? (int) mode.Number : 0;
        found = comparisons == null
            ? vector.Nearest(wanted, side, mode.Number == 2, backwards)
            : ComparedPlaces.Find(evaluator, comparisons, backwards);
        return null;
    }

    static FormulaValue XMatch(FunctionArguments args)
    {
        var wanted = args.Scalar(0);
        if (wanted.IsError)
        {
            return wanted;
        }

        using var within = args.Within(1);
        if (Sought(args, wanted, 2, out var found, out _, out _) is { } error)
        {
            return error;
        }

        return found < 0 ? Error(FormulaError.NotAvailable) : Number(found + 1);
    }

    static FormulaValue Choose(FunctionArguments args)
    {
        var picks = FormulaEvaluator.Map(
            args.Operand(0),
            _ =>
            {
                var which = FormulaCoercion.ToNumber(_, args.DateSystem);
                if (which.IsError)
                {
                    return which;
                }

                var index = Math.Truncate(which.Number);
                return index < 1 || index >= args.Count ? Error(FormulaError.Value) : Number(index);
            });
        if (picks.IsArray ||
            IsList(args))
        {
            return Picked(args, picks);
        }

        return picks.IsError ? picks : args.Raw((int) picks.Number);
    }

    static FormulaValue Position(FunctionArguments args, bool row)
    {
        var evaluator = args.Evaluator;
        if (args.IsMissing(0))
        {
            if (row)
            {
                return Number(evaluator.Row);
            }

            return Number(evaluator.Column);
        }

        var raw = args.Raw(0);
        if (raw.IsReferences)
        {
            return FormulaEvaluator.Map(
                FormulaValue.FromArray(raw.Array),
                _ => _.IsReference ? Number(row ? _.Area.FirstRow : _.Area.FirstColumn) : _);
        }

        if (!raw.IsReference)
        {
            return raw.IsError ? raw : Error(FormulaError.Value);
        }

        var area = raw.Area;
        return row
            ? Positions(args, area, area.Rows, 1, (number, _) => Number(number))
            : Positions(args, area, 1, area.Columns, (_, number) => Number(number));
    }

    // What there is to say of each cell of a range where ranges are worked cell by cell, and elsewhere of its first.
    // A whole column goes as far as its values do.
    static FormulaValue Positions(FunctionArguments args, FormulaArea area, int rows, int columns, Func<int, int, FormulaValue> of)
    {
        if (args.IsOrdinary ||
            (rows == 1 && columns == 1))
        {
            return of(area.FirstRow, area.FirstColumn);
        }

        var bounded = args.Evaluator.Bounded(area with {LastRow = area.FirstRow + rows - 1, LastColumn = area.FirstColumn + columns - 1});
        var values = new FormulaValue[bounded.Rows, bounded.Columns];
        for (var r = 0; r < values.GetLength(0); r++)
        {
            for (var c = 0; c < values.GetLength(1); c++)
            {
                values[r, c] = of(area.FirstRow + r, area.FirstColumn + c);
            }
        }

        return FormulaValue.FromArray(values);
    }

    static FormulaValue Extent(FunctionArguments args, bool rows)
    {
        var raw = args.Raw(0);
        if (raw.IsError)
        {
            return raw;
        }

        int count;
        if (raw.IsReference)
        {
            count = rows ? raw.Area.Rows : raw.Area.Columns;
        }
        else if (raw.IsArray)
        {
            count = raw.Array.GetLength(rows ? 0 : 1);
        }
        else
        {
            count = 1;
        }

        return Number(count);
    }

    // A1#: the cells that the formula of a cell fills.
    static FormulaValue Filled(FunctionArguments args)
    {
        if (args.Area(0) is {IsSingleCell: true} cell &&
            args.Evaluator.Book.Filled(cell.Sheet, cell.FirstRow, cell.FirstColumn, args.Evaluator) is { } filled)
        {
            return FormulaValue.FromArea(filled);
        }

        return Error(FormulaError.Reference);
    }

    static FormulaValue Offset(FunctionArguments args)
    {
        if (args.Area(0) is not { } area)
        {
            return Error(FormulaError.Value);
        }

        var down = Integer(args, 1, 0);
        if (down.IsError)
        {
            return down;
        }

        var across = Integer(args, 2, 0);
        if (across.IsError)
        {
            return across;
        }

        var height = args.Number(3, area.Rows);
        if (height.IsError)
        {
            return height;
        }

        var width = args.Number(4, area.Columns);
        if (width.IsError)
        {
            return width;
        }

        // So many rows and columns from there on, and with fewer than none back from there.
        if (Stretch(area.FirstRow + (int) down.Number, height.Number) is not var (firstRow, lastRow) ||
            Stretch(area.FirstColumn + (int) across.Number, width.Number) is not var (firstColumn, lastColumn))
        {
            return Error(FormulaError.Reference);
        }

        if (firstRow < 1 ||
            firstColumn < 1 ||
            lastRow > CellReference.MaxRow ||
            lastColumn > CellReference.MaxColumn)
        {
            return Error(FormulaError.Reference);
        }

        return FormulaValue.FromArea(new(area.Sheet, firstRow, firstColumn, lastRow, lastColumn));
    }

    // The first and the last of so many rows from one on, or of so many back from it where that is less than none, a
    // part of one left out; null where it comes to none. Less than one back is two, the one it is from and the next.
    static (int First, int Last)? Stretch(int from, double size)
    {
        var whole = (int) Math.Truncate(size);
        if (size < 0)
        {
            var to = from + whole + 1;
            return (Math.Min(from, to), Math.Max(from, to));
        }

        return whole == 0 ? null : (from, from + whole - 1);
    }

    // INDIRECT reads its text as a formula would read it: a reference, perhaps on a named sheet, or a
    // defined name. With FALSE a reference is one by numbers, R2C3.
    static FormulaValue Indirect(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var isLetters = args.Count < 2 ? FormulaValue.True : args.Boolean(1);
        if (isLetters.IsError)
        {
            return isLetters;
        }

        var evaluator = args.Evaluator;
        var letters = isLetters.Boolean ? text.Text : RowColumnText.ToLetters(text.Text, evaluator.Row, evaluator.Column);
        FormulaNode node;
        try
        {
            node = FormulaParser.Parse(letters ?? text.Text);
        }
        catch (FormulaSyntaxException)
        {
            return Error(FormulaError.Reference);
        }

        // No more than a range as a cell's address has it: C2:C3:C5 and (C2) are none, nor is one after a space.
        var isRange = node is ReferenceNode or BinaryNode {Operator: ":", Left: NameNode or StructuredNode, Right: NameNode or StructuredNode} &&
                      letters is [not ('(' or ' '), ..];
        if (!isRange &&
            node is not (NameNode or StructuredNode))
        {
            return Error(FormulaError.Reference);
        }

        var value = evaluator.EvaluateAlone(node);
        if (!value.IsReference)
        {
            return Error(FormulaError.Reference);
        }

        return value;
    }

    static FormulaValue Address(FunctionArguments args)
    {
        var row = Integer(args, 0, 0);
        if (row.IsError)
        {
            return row;
        }

        var column = Integer(args, 1, 0);
        if (column.IsError)
        {
            return column;
        }

        var kind = Integer(args, 2, 1);
        if (kind.IsError)
        {
            return kind;
        }

        var a1 = args.Boolean(3, true);
        if (a1.IsError)
        {
            return a1;
        }

        var r = (int) row.Number;
        var c = (int) column.Number;
        if (r is < 1 or > CellReference.MaxRow ||
            c is < 1 or > CellReference.MaxColumn ||
            kind.Number is < 1 or > 4)
        {
            return Error(FormulaError.Value);
        }

        var rowAbsolute = kind.Number is 1 or 2;
        var columnAbsolute = kind.Number is 1 or 3;
        string address;
        if (a1.Boolean)
        {
            address = new FormulaReference(null, r, c, r, c, rowAbsolute, columnAbsolute, rowAbsolute, columnAbsolute, ReferenceShape.Cell).Write();
        }
        else
        {
            var rowPart = rowAbsolute ? $"R{r}" : $"R[{r}]";
            var columnPart = columnAbsolute ? $"C{c}" : $"C[{c}]";
            address = rowPart + columnPart;
        }

        if (!args.IsMissing(4))
        {
            var sheet = args.Text(4);
            if (sheet.IsError)
            {
                return sheet;
            }

            var name = sheet.Text;
            if (name.Any(_ => !char.IsLetterOrDigit(_) && _ != '_'))
            {
                name = $"'{name.Replace("'", "''", StringComparison.Ordinal)}'";
            }

            address = $"{name}!{address}";
        }

        return FormulaValue.FromText(address);
    }
}
