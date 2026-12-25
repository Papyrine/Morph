// The functions that put arrays in another order or shape, or make them: SORT, FILTER, SEQUENCE, TAKE, HSTACK and the
// like. The rules, the errors most of all, are what Excel answered when asked over COM (FunctionAnswersTests).
static partial class FormulaFunctions
{
    static void RegisterShaping(Action<FormulaFunction> add)
    {
        add(Placed(new("SEQUENCE", 1, 4, Sequence)));
        add(Placed(new("RANDARRAY", 0, 5, RandArray)) with
        {
            Volatile = true
        });
        add(Placed(new("SORT", 1, 4, _ => Shared("SORT", _, Sort))));
        add(Placed(new("SORTBY", 2, 254, SortBy)));
        add(Placed(new("FILTER", 2, 3, Filter)));
        add(Placed(new("TAKE", 2, 3, _ => Cut(_, true))) with
        {
            MakesReferences = true
        });
        add(Placed(new("DROP", 2, 3, _ => Cut(_, false))) with
        {
            MakesReferences = true
        });
        add(Placed(new("TRIMRANGE", 1, 3, TrimRange)) with
        {
            MakesReferences = true
        });
        add(Placed(new("CHOOSEROWS", 2, 254, _ => ChooseLines(_, false))));
        add(Placed(new("CHOOSECOLS", 2, 254, _ => ChooseLines(_, true))));
        add(Placed(new("EXPAND", 2, 4, Expand)));
        add(Placed(new("HSTACK", 1, 254, _ => Stack(_, false))));
        add(Placed(new("VSTACK", 1, 254, _ => Stack(_, true))));
        add(Placed(new("TOCOL", 1, 3, _ => ToLine(_, true))));
        add(Placed(new("TOROW", 1, 3, _ => ToLine(_, false))));
        add(Placed(new("WRAPROWS", 2, 3, _ => Wrap(_, true))));
        add(Placed(new("WRAPCOLS", 2, 3, _ => Wrap(_, false))));
        add(Placed(new("MMULT", 2, 2, Multiplied)));
        add(Placed(new("MINVERSE", 1, 1, Inverted)));
        add(Placed(new("MDETERM", 1, 1, Determinant)));
        add(Placed(new("MUNIT", 1, 1, Unit)));
        add(Placed(new("PERCENTOF", 2, 2, PercentOf)));
    }

    // Two whole numbers, one where nothing is said; or the error that one of them is.
    static FormulaError? Sizes(FunctionArguments args, int first, out double rows, out double columns)
    {
        var down = Integer(args, first, 1);
        var across = Integer(args, first + 1, 1);
        (rows, columns) = (down.Number, across.Number);
        if (down.IsError ||
            across.IsError)
        {
            return down.IsError ? down.Error : across.Error;
        }

        if (rows < 0 ||
            columns < 0 ||
            rows > CellReference.MaxRow)
        {
            return FormulaError.Value;
        }

        return rows == 0 || columns == 0 ? FormulaError.Calc : null;
    }

    // Each number is the one before it and the step, so SEQUENCE(11,,0,0.1) ends on 0.99999999999999989.
    static FormulaValue Sequence(FunctionArguments args)
    {
        if (Sizes(args, 0, out var rows, out var columns) is { } error)
        {
            return Error(error);
        }

        var start = args.Number(2, 1);
        var step = args.Number(3, 1);
        if (start.IsError ||
            step.IsError)
        {
            return start.IsError ? start : step;
        }

        if (rows * columns > mostMade)
        {
            return TooMany(args.Evaluator);
        }

        var result = new FormulaValue[(int) rows, (int) columns];
        var number = start.Number;
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                result[r, c] = Number(number);
                number += step.Number;
            }
        }

        return FormulaValue.FromArray(result);
    }

    static FormulaValue RandArray(FunctionArguments args)
    {
        if (Sizes(args, 0, out var rows, out var columns) is { } error)
        {
            return Error(error);
        }

        var least = args.Number(2, 0);
        var most = args.Number(3, 1);
        var isWhole = args.Boolean(4, false);
        foreach (var argument in (ReadOnlySpan<FormulaValue>) [least, most, isWhole])
        {
            if (argument.IsError)
            {
                return argument;
            }
        }

        if (least.Number > most.Number ||
            (isWhole.Boolean && (least.Number != Math.Floor(least.Number) || most.Number != Math.Floor(most.Number))))
        {
            return Error(FormulaError.Value);
        }

        if (rows * columns > mostMade)
        {
            return TooMany(args.Evaluator);
        }

        var result = new FormulaValue[(int) rows, (int) columns];
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                var random = Random.Shared.NextDouble();
                result[r, c] = Number(isWhole.Boolean
                    ? least.Number + Math.Floor(random * (most.Number - least.Number + 1))
                    : least.Number + random * (most.Number - least.Number));
            }
        }

        return FormulaValue.FromArray(result);
    }

    // Numbers by size, then texts, logicals and errors, and the blank cells last whichever way the rest are put.
    static int InOrder(FormulaValue left, FormulaValue right, bool isDescending)
    {
        var (leftRank, rightRank) = (OrderRank(left), OrderRank(right));
        if (left.IsBlank ||
            right.IsBlank)
        {
            return leftRank.CompareTo(rightRank);
        }

        var order = leftRank.CompareTo(rightRank);
        if (order == 0)
        {
            order = left.IsError ? FormulaErrors.Number(left.Error).CompareTo(FormulaErrors.Number(right.Error)) : FormulaCoercion.Compare(left, right);
        }

        return isDescending ? -order : order;
    }

    static int OrderRank(FormulaValue value) =>
        value.Kind switch
        {
            FormulaValueKind.Number => 0,
            FormulaValueKind.Text => 1,
            FormulaValueKind.Boolean => 2,
            FormulaValueKind.Blank => 4,
            _ => 3
        };

    // Lines of an array in the order of some keys, each a value for every line, those that are the same in all of them
    // staying as they stand.
    static FormulaValue Ordered(FormulaValue[,] values, bool areColumns, List<(Func<int, FormulaValue> Key, bool IsDescending)> keys)
    {
        var lines = Enumerable.Range(0, values.GetLength(areColumns ? 1 : 0)).ToList();
        lines.Sort((left, right) =>
        {
            foreach (var (key, isDescending) in keys)
            {
                var order = InOrder(key(left), key(right), isDescending);
                if (order != 0)
                {
                    return order;
                }
            }

            return left.CompareTo(right);
        });
        return new ArrayLines(values, areColumns).Take(lines);
    }

    // Whether 1 or -1 says that something is in descending order; null for anything else.
    static bool? IsDescending(double order) =>
        Math.Truncate(order) switch
        {
            1 => false,
            -1 => true,
            _ => null
        };

    static FormulaValue Sort(FunctionArguments args)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var byColumn = args.Boolean(3, false);
        if (byColumn.IsError)
        {
            return byColumn;
        }

        if (Listed(args, 1, 1, out var places) is { } wrongPlace)
        {
            return Error(wrongPlace);
        }

        if (Listed(args, 2, 1, out var orders) is { } wrongOrder)
        {
            return Error(wrongOrder);
        }

        if (orders.Count != 1 &&
            orders.Count != places.Count)
        {
            return Error(FormulaError.Value);
        }

        var values = args.Evaluator.ToArray(source);
        var keys = new List<(Func<int, FormulaValue>, bool)>();
        for (var index = 0; index < places.Count; index++)
        {
            var place = (int) Math.Truncate(places[index]) - 1;
            if (IsDescending(orders[orders.Count == 1 ? 0 : index]) is not { } isDescending ||
                place < 0 ||
                place >= values.GetLength(byColumn.Boolean ? 0 : 1))
            {
                return Error(FormulaError.Value);
            }

            keys.Add((_ => byColumn.Boolean ? values[place, _] : values[_, place], isDescending));
        }

        return Ordered(values, byColumn.Boolean, keys);
    }

    // The numbers of an argument that can be several, a left out one being as given.
    static FormulaError? Listed(FunctionArguments args, int index, double fallback, out List<double> numbers)
    {
        numbers = [];
        if (args.IsMissing(index))
        {
            numbers.Add(fallback);
            return null;
        }

        foreach (var value in args.Evaluator.ToArray(args.Operand(index)))
        {
            var number = FormulaCoercion.ToNumber(value, args.DateSystem);
            if (number.IsError)
            {
                return number.Error;
            }

            numbers.Add(number.Number);
        }

        return null;
    }

    // SORTBY(A2:C9,B2:B9,1,C2:C9,-1): the lines go by others as long, all of them columns, or all of them rows.
    static FormulaValue SortBy(FunctionArguments args)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var values = args.Evaluator.ToArray(source);
        bool? areColumns = null;
        var keys = new List<(Func<int, FormulaValue>, bool)>();
        for (var index = 1; index < args.Count; index += 2)
        {
            var by = args.Raw(index);
            if (by.IsError)
            {
                return by;
            }

            var order = args.Number(index + 1, 1);
            if (order.IsError)
            {
                return order;
            }

            var key = args.Evaluator.ToArray(by);
            var (rows, columns) = (key.GetLength(0), key.GetLength(1));
            bool isAcross;
            if (columns == 1 &&
                rows == values.GetLength(0) &&
                areColumns != true)
            {
                isAcross = false;
            }
            else if (rows == 1 &&
                     columns == values.GetLength(1) &&
                     areColumns != false)
            {
                isAcross = true;
            }
            else
            {
                return Error(FormulaError.Value);
            }

            if (IsDescending(order.Number) is not { } isDescending)
            {
                return Error(FormulaError.Value);
            }

            areColumns = isAcross;
            keys.Add((_ => isAcross ? key[0, _] : key[_, 0], isDescending));
        }

        return Ordered(values, areColumns == true, keys);
    }

    // The rows that something holds for, or the columns where there is one of it for each of those.
    static FormulaValue Filter(FunctionArguments args)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        if (args.IsMissing(1))
        {
            return Error(FormulaError.Value);
        }

        var include = args.Raw(1);
        if (include.IsError)
        {
            return include;
        }

        var evaluator = args.Evaluator;
        var values = evaluator.ToArray(source);
        var held = evaluator.ToArray(include);
        var (rows, columns) = (held.GetLength(0), held.GetLength(1));
        bool areColumns;
        if (columns == 1 &&
            rows == values.GetLength(0))
        {
            areColumns = false;
        }
        else if (rows == 1 &&
                 columns == values.GetLength(1))
        {
            areColumns = true;
        }
        else
        {
            return Error(FormulaError.Value);
        }

        var lines = new List<int>();
        for (var line = 0; line < held.Length; line++)
        {
            var holds = FormulaCoercion.ToBoolean(areColumns ? held[0, line] : held[line, 0]);
            if (holds.IsError)
            {
                return holds;
            }

            if (holds.Boolean)
            {
                lines.Add(line);
            }
        }

        if (lines.Count == 0)
        {
            return args.IsMissing(2) ? Error(FormulaError.Calc) : args.Raw(2);
        }

        return new ArrayLines(values, areColumns).Take(lines);
    }

    // The first or the last few rows and columns, or all but those: of a range a range, and of an array an array.
    static FormulaValue Cut(FunctionArguments args, bool isTaken)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var (rows, columns) = Shape(source);
        if (Within(args, 1, rows, isTaken, out var firstRow, out var lastRow) is { } wrongRows)
        {
            return Error(wrongRows);
        }

        if (Within(args, 2, columns, isTaken, out var firstColumn, out var lastColumn) is { } wrongColumns)
        {
            return Error(wrongColumns);
        }

        if (lastRow < firstRow ||
            lastColumn < firstColumn)
        {
            return Error(FormulaError.Calc);
        }

        return Part(source, firstRow, firstColumn, lastRow, lastColumn);
    }

    // Some rows and columns of a range or an array, by their places from 0.
    static FormulaValue Part(FormulaValue source, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        if (source.IsReference)
        {
            var area = source.Area;
            return FormulaValue.FromArea(new(area.Sheet, area.FirstRow + firstRow, area.FirstColumn + firstColumn, area.FirstRow + lastRow, area.FirstColumn + lastColumn));
        }

        if (!source.IsArray)
        {
            return source;
        }

        var result = new FormulaValue[lastRow - firstRow + 1, lastColumn - firstColumn + 1];
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                result[r, c] = source.Array[firstRow + r, firstColumn + c];
            }
        }

        return FormulaValue.FromArray(result);
    }

    // The first and last of so many lines that TAKE and DROP leave, counted from the end where they are asked for less
    // than none.
    static FormulaError? Within(FunctionArguments args, int index, int count, bool isTaken, out int first, out int last)
    {
        (first, last) = (0, count - 1);
        if (args.IsMissing(index))
        {
            return null;
        }

        var asked = Integer(args, index, 0);
        if (asked.IsError)
        {
            return asked.Error;
        }

        var several = (int) Math.Min(Math.Abs(asked.Number), count);
        if (asked.Number < 0 == isTaken)
        {
            first = isTaken ? count - several : several;
        }
        else
        {
            last = isTaken ? several - 1 : count - several - 1;
        }

        return null;
    }

    // A range without the blank rows and columns at its ends: 1 for those before what is in it, 2 for those after.
    static FormulaValue TrimRange(FunctionArguments args)
    {
        var source = args.Raw(0);
        var rows = args.Number(1, 3);
        var columns = args.Number(2, 3);
        foreach (var argument in (ReadOnlySpan<FormulaValue>) [source, rows, columns])
        {
            if (argument.IsError)
            {
                return argument;
            }
        }

        if (rows.Number is not (0 or 1 or 2 or 3) ||
            columns.Number is not (0 or 1 or 2 or 3))
        {
            return Error(FormulaError.Value);
        }

        if (!source.IsReference)
        {
            return source;
        }

        var area = source.Area;
        var (firstRow, lastRow, firstColumn, lastColumn) = (int.MaxValue, 0, int.MaxValue, 0);
        foreach (var (cell, value) in args.Evaluator.Cells(area))
        {
            if (value.IsBlank)
            {
                continue;
            }

            firstRow = Math.Min(firstRow, cell.Row);
            lastRow = Math.Max(lastRow, cell.Row);
            firstColumn = Math.Min(firstColumn, cell.Column);
            lastColumn = Math.Max(lastColumn, cell.Column);
        }

        if (lastRow == 0)
        {
            return Error(FormulaError.Reference);
        }

        return FormulaValue.FromArea(new(
            area.Sheet,
            rows.Number is 1 or 3 ? firstRow : area.FirstRow,
            columns.Number is 1 or 3 ? firstColumn : area.FirstColumn,
            rows.Number is 2 or 3 ? lastRow : area.LastRow,
            columns.Number is 2 or 3 ? lastColumn : area.LastColumn));
    }

    // Rows or columns by their numbers, counted from the last where they are less than none.
    static FormulaValue ChooseLines(FunctionArguments args, bool areColumns)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var lines = new ArrayLines(args.Evaluator.ToArray(source), areColumns);
        var chosen = new List<int>();
        for (var index = 1; index < args.Count; index++)
        {
            if (Listed(args, index, 0, out var numbers) is { } error)
            {
                return Error(error);
            }

            foreach (var number in numbers)
            {
                var place = Math.Truncate(number);
                if (place == 0 ||
                    Math.Abs(place) > lines.Count)
                {
                    return Error(FormulaError.Value);
                }

                chosen.Add((int) (place > 0 ? place - 1 : lines.Count + place));
            }
        }

        return lines.Take(chosen);
    }

    // An array made larger, with #N/A or what is given where it had nothing.
    static FormulaValue Expand(FunctionArguments args)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var values = args.Evaluator.ToArray(source);
        var rows = Integer(args, 1, values.GetLength(0));
        var columns = Integer(args, 2, values.GetLength(1));
        if (rows.IsError ||
            columns.IsError)
        {
            return rows.IsError ? rows : columns;
        }

        var padding = args.IsMissing(3) ? Error(FormulaError.NotAvailable) : args.Operand(3);
        if (padding.IsArray ||
            rows.Number < values.GetLength(0) ||
            columns.Number < values.GetLength(1) ||
            rows.Number > CellReference.MaxRow)
        {
            return Error(FormulaError.Value);
        }

        if (rows.Number * columns.Number > mostMade)
        {
            return TooMany(args.Evaluator);
        }

        return FormulaValue.FromArray(Laid([values], (int) rows.Number, (int) columns.Number, false, padding));
    }

    // Arrays laid one after another, below or beside the last, with something in the places none of them has.
    static FormulaValue[,] Laid(List<FormulaValue[,]> arrays, int rows, int columns, bool isDown, FormulaValue padding)
    {
        var result = new FormulaValue[rows, columns];
        var (top, left) = (0, 0);
        foreach (var values in arrays)
        {
            var (height, width) = (values.GetLength(0), values.GetLength(1));
            for (var r = top; r < (isDown ? top + height : rows); r++)
            {
                for (var c = left; c < (isDown ? columns : left + width); c++)
                {
                    result[r, c] = r - top < height && c - left < width ? values[r - top, c - left] : padding;
                }
            }

            if (isDown)
            {
                top += height;
            }
            else
            {
                left += width;
            }
        }

        // Past them all, where what they are laid in is larger.
        for (var c = left; !isDown && c < columns; c++)
        {
            for (var r = 0; r < rows; r++)
            {
                result[r, c] = padding;
            }
        }

        return result;
    }

    static FormulaValue Stack(FunctionArguments args, bool isDown)
    {
        var arrays = new List<FormulaValue[,]>();
        var length = 0L;
        for (var index = 0; index < args.Count; index++)
        {
            if (args.IsMissing(index))
            {
                return Error(FormulaError.Value);
            }

            var raw = args.Raw(index);
            var (rows, columns) = Shape(raw);
            length += isDown ? rows : columns;
            arrays.Add(args.Evaluator.ToArray(raw));
        }

        // VSTACK(C:C,D:D) is longer than a sheet.
        if (length > (isDown ? CellReference.MaxRow : CellReference.MaxColumn))
        {
            return Error(FormulaError.Number);
        }

        return FormulaValue.FromArray(Laid(
            arrays,
            isDown ? arrays.Sum(_ => _.GetLength(0)) : arrays.Max(_ => _.GetLength(0)),
            isDown ? arrays.Max(_ => _.GetLength(1)) : arrays.Sum(_ => _.GetLength(1)),
            isDown,
            Error(FormulaError.NotAvailable)));
    }

    // Every value of an array in one column or row, taken row by row or column by column. 1 leaves out the blank cells,
    // 2 the errors, and 3 both.
    static FormulaValue ToLine(FunctionArguments args, bool isColumn)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var ignored = Integer(args, 1, 0);
        if (ignored.IsError)
        {
            return ignored;
        }

        var byColumn = args.Boolean(2, false);
        if (byColumn.IsError)
        {
            return byColumn;
        }

        if (ignored.Number is not (0 or 1 or 2 or 3))
        {
            return Error(FormulaError.Value);
        }

        var values = args.Evaluator.ToArray(source);
        var kept = new List<FormulaValue>();
        var (rows, columns) = (values.GetLength(0), values.GetLength(1));
        for (var place = 0; place < values.Length; place++)
        {
            var value = byColumn.Boolean ? values[place % rows, place / rows] : values[place / columns, place % columns];
            if ((value.IsBlank && ignored.Number is 1 or 3) ||
                (value.IsError && ignored.Number is 2 or 3))
            {
                continue;
            }

            kept.Add(value);
        }

        if (kept.Count == 0)
        {
            return Error(FormulaError.Calc);
        }

        return FormulaValue.FromArray(InLine(kept, isColumn));
    }

    // Values as one column, or as one row.
    static FormulaValue[,] InLine(IReadOnlyList<FormulaValue> values, bool isColumn)
    {
        var result = isColumn ? new FormulaValue[values.Count, 1] : new FormulaValue[1, values.Count];
        for (var index = 0; index < values.Count; index++)
        {
            result[isColumn ? index : 0, isColumn ? 0 : index] = values[index];
        }

        return result;
    }

    // One row or column of values folded into rows, or columns, of so many.
    static FormulaValue Wrap(FunctionArguments args, bool intoRows)
    {
        var source = args.Raw(0);
        if (source.IsError)
        {
            return source;
        }

        var values = args.Evaluator.ToArray(source);
        if (values.GetLength(0) > 1 &&
            values.GetLength(1) > 1)
        {
            return Error(FormulaError.Value);
        }

        var asked = Integer(args, 1, 0);
        if (asked.IsError)
        {
            return asked;
        }

        if (asked.Number < 1)
        {
            return Error(FormulaError.Number);
        }

        var padding = args.IsMissing(2) ? Error(FormulaError.NotAvailable) : args.Scalar(2);
        var width = (int) Math.Min(asked.Number, values.Length);
        var count = (values.Length + width - 1) / width;
        var result = intoRows ? new FormulaValue[count, width] : new FormulaValue[width, count];
        for (var place = 0; place < count * width; place++)
        {
            var value = place >= values.Length ? padding : values.GetLength(0) == 1 ? values[0, place] : values[place, 0];
            if (intoRows)
            {
                result[place / width, place % width] = value;
            }
            else
            {
                result[place % width, place / width] = value;
            }
        }

        return FormulaValue.FromArray(result);
    }

    // The numbers of an array, of which a text, a logical or a blank cell is none.
    static FormulaError? Matrix(FunctionArguments args, int index, out double[,] numbers)
    {
        var values = args.Array(index);
        numbers = new double[values.GetLength(0), values.GetLength(1)];
        FormulaError? wrong = null;
        for (var r = 0; r < values.GetLength(0); r++)
        {
            for (var c = 0; c < values.GetLength(1); c++)
            {
                var value = values[r, c];
                if (value.IsError)
                {
                    return value.Error;
                }

                if (!value.IsNumber)
                {
                    wrong = FormulaError.Value;
                }

                numbers[r, c] = value.Number;
            }
        }

        return wrong;
    }

    static FormulaValue Multiplied(FunctionArguments args)
    {
        if (Matrix(args, 0, out var left) is { } wrongLeft)
        {
            return Error(wrongLeft);
        }

        if (Matrix(args, 1, out var right) is { } wrongRight)
        {
            return Error(wrongRight);
        }

        if (left.GetLength(1) != right.GetLength(0))
        {
            return Error(FormulaError.Value);
        }

        var result = new FormulaValue[left.GetLength(0), right.GetLength(1)];
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                var sum = 0d;
                for (var index = 0; index < right.GetLength(0); index++)
                {
                    sum += left[r, index] * right[index, c];
                }

                result[r, c] = Number(sum);
            }
        }

        return FormulaValue.FromArray(result);
    }

    // A square array as a lower and an upper triangle, in the one array, its rows in the order that the largest number
    // left in each column puts them in. Its sign is that of the determinant for that order, and 0 where the array has
    // no inverse.
    static int Triangles(double[,] matrix, out int[] order)
    {
        var size = matrix.GetLength(0);
        order = [.. Enumerable.Range(0, size)];
        var sign = 1;
        for (var column = 0; column < size; column++)
        {
            var pivot = column;
            for (var row = column + 1; row < size; row++)
            {
                if (Math.Abs(matrix[row, column]) > Math.Abs(matrix[pivot, column]))
                {
                    pivot = row;
                }
            }

            if (matrix[pivot, column] == 0)
            {
                return 0;
            }

            if (pivot != column)
            {
                for (var c = 0; c < size; c++)
                {
                    (matrix[pivot, c], matrix[column, c]) = (matrix[column, c], matrix[pivot, c]);
                }

                (order[pivot], order[column]) = (order[column], order[pivot]);
                sign = -sign;
            }

            for (var row = column + 1; row < size; row++)
            {
                matrix[row, column] /= matrix[column, column];
                for (var c = column + 1; c < size; c++)
                {
                    matrix[row, c] -= matrix[row, column] * matrix[column, c];
                }
            }
        }

        return sign;
    }

    static FormulaError? Square(FunctionArguments args, out double[,] matrix)
    {
        if (Matrix(args, 0, out matrix) is { } error)
        {
            return error;
        }

        return matrix.GetLength(0) == matrix.GetLength(1) ? null : FormulaError.Value;
    }

    static FormulaValue Determinant(FunctionArguments args)
    {
        if (Square(args, out var matrix) is { } error)
        {
            return Error(error);
        }

        double product = Triangles(matrix, out _);
        for (var place = 0; product != 0 && place < matrix.GetLength(0); place++)
        {
            product *= matrix[place, place];
        }

        return Number(product);
    }

    static FormulaValue Inverted(FunctionArguments args)
    {
        if (Square(args, out var matrix) is { } error)
        {
            return Error(error);
        }

        if (Triangles(matrix, out var order) == 0)
        {
            return Error(FormulaError.Number);
        }

        var size = matrix.GetLength(0);
        var result = new FormulaValue[size, size];
        var solved = new double[size];
        for (var column = 0; column < size; column++)
        {
            for (var row = 0; row < size; row++)
            {
                var sum = order[row] == column ? 1d : 0;
                for (var index = 0; index < row; index++)
                {
                    sum -= matrix[row, index] * solved[index];
                }

                solved[row] = sum;
            }

            for (var row = size - 1; row >= 0; row--)
            {
                var sum = solved[row];
                for (var index = row + 1; index < size; index++)
                {
                    sum -= matrix[row, index] * solved[index];
                }

                solved[row] = sum / matrix[row, row];
                result[row, column] = Number(solved[row]);
            }
        }

        return FormulaValue.FromArray(result);
    }

    static FormulaValue Unit(FunctionArguments args)
    {
        var size = Integer(args, 0, 0);
        if (size.IsError)
        {
            return size;
        }

        if (size.Number < 1)
        {
            return Error(FormulaError.Value);
        }

        if (size.Number * size.Number > mostMade)
        {
            return TooMany(args.Evaluator);
        }

        var result = new FormulaValue[(int) size.Number, (int) size.Number];
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                result[r, c] = Number(r == c ? 1 : 0);
            }
        }

        return FormulaValue.FromArray(result);
    }

    // What the numbers of one range are of those of another.
    static FormulaValue PercentOf(FunctionArguments args)
    {
        var sums = new double[2];
        for (var index = 0; index < 2; index++)
        {
            var numbers = new List<double>();
            if (Numbers(args, index, numbers) is { } error)
            {
                return Error(error);
            }

            foreach (var number in numbers)
            {
                sums[index] += number;
            }
        }

        return sums[1] == 0 ? Error(FormulaError.DivideByZero) : Number(sums[0] / sums[1]);
    }
}
