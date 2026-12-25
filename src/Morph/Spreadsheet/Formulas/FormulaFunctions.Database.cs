using System.Runtime.InteropServices;

// DSUM, DGET and the others that take a table with its headings, one of its columns, and cells that say which rows: a
// heading with what is asked for under it, all that is in a row of them being asked for at once, and each row by itself
// enough. They are read as Excel's advanced filter reads them, which is not as COUNTIF does: a text is what others
// begin with, and a formula under a heading that is none of the table's is worked out for each row, moved down to it.
static partial class FormulaFunctions
{
    static void RegisterDatabase(Action<FormulaFunction> add)
    {
        Of("DSUM", _ => Number(Sum(_)));
        Of("DAVERAGE", _ => _.Length == 0 ? Error(FormulaError.DivideByZero) : Number(Sum(_) / _.Length));
        Of("DMAX", _ => Number(_.Length == 0 ? 0 : Greatest(_)));
        Of("DMIN", _ => Number(_.Length == 0 ? 0 : -Greatest([.. _.ToArray().Select(number => -number)])));
        Of("DPRODUCT", Product);
        Of("DSTDEV", SampleDeviation);
        Of("DSTDEVP", PopulationDeviation);
        Of("DVAR", SampleVariance);
        Of("DVARP", PopulationVariance);
        add(OfTable("DCOUNT", _ => RecordCount(_, false)));
        add(OfTable("DCOUNTA", _ => RecordCount(_, true)));
        add(OfTable("DGET", RecordValue));

        void Of(string name, Summarise summarise) =>
            add(OfTable(name, _ => RecordSummary(_, summarise)));

        static FormulaFunction OfTable(string name, Func<FunctionArguments, FormulaValue> invoke) =>
            Taking(new(name, 3, 3, invoke), ArgumentKind.Cells, ArgumentKind.EachOfArray, ArgumentKind.Cells);

        static double Sum(ReadOnlySpan<double> numbers)
        {
            var sum = 0d;
            foreach (var number in numbers)
            {
                sum += number;
            }

            return sum;
        }

        static double Greatest(ReadOnlySpan<double> numbers)
        {
            var greatest = double.NegativeInfinity;
            foreach (var number in numbers)
            {
                greatest = Math.Max(greatest, number);
            }

            return greatest;
        }

        static FormulaValue Product(ReadOnlySpan<double> numbers)
        {
            if (numbers.Length == 0)
            {
                return Number(0);
            }

            var product = 1d;
            foreach (var number in numbers)
            {
                product *= number;
            }

            return Number(product);
        }
    }

    // What the numbers of the column come to, in the rows that are asked for. An error there is what it comes to.
    static FormulaValue RecordSummary(FunctionArguments args, Summarise summarise)
    {
        if (args.IsMissing(1))
        {
            return Error(FormulaError.Value);
        }

        var numbers = new List<double>();
        var records = Records(args, out var error);
        foreach (var value in records)
        {
            if (value.IsError)
            {
                return value;
            }

            if (value.IsNumber)
            {
                numbers.Add(value.Number);
            }
        }

        return error ?? summarise(CollectionsMarshal.AsSpan(numbers));
    }

    // The numbers of the column, or what is in it at all; with no column, the rows.
    static FormulaValue RecordCount(FunctionArguments args, bool all)
    {
        var records = Records(args, out var error);
        return error ?? Number(records.Count(_ => args.IsMissing(1) || (all ? !_.IsBlank : _.IsNumber)));
    }

    // The one value there is.
    static FormulaValue RecordValue(FunctionArguments args)
    {
        if (args.IsMissing(1))
        {
            return Error(FormulaError.Value);
        }

        var records = Records(args, out var error);
        return error ?? records.Count switch
        {
            0 => Error(FormulaError.Value),
            1 => records[0],
            _ => Error(FormulaError.Number)
        };
    }

    // The column's cells in the rows that are asked for.
    static List<FormulaValue> Records(FunctionArguments args, out FormulaValue? error)
    {
        error = null;
        var records = new List<FormulaValue>();
        var evaluator = args.Evaluator;
        if (Table(args, 0, ref error) is not { } table ||
            Table(args, 2, ref error) is not { } asked)
        {
            return records;
        }

        var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var (rows, width) = Size(evaluator, FormulaValue.FromArea(table));
        for (var column = 0; column < width; column++)
        {
            var heading = FormulaCoercion.ToText(evaluator.CellValue(table.Sheet, table.FirstRow, table.FirstColumn + column));
            if (heading is {IsError: false, Text.Length: > 0})
            {
                columns.TryAdd(heading.Text, column);
            }
        }

        var field = 0;
        if (!args.IsMissing(1))
        {
            var wanted = args.Scalar(1);
            if (wanted.IsError)
            {
                error = wanted;
                return records;
            }

            if (wanted.IsText)
            {
                field = columns.GetValueOrDefault(wanted.Text, -1);
            }
            else
            {
                var number = Math.Truncate(FormulaCoercion.ToNumber(wanted, args.DateSystem).Number);
                field = number >= 1 && number <= width ? (int) number - 1 : -1;
            }

            if (field < 0)
            {
                error = Error(FormulaError.Value);
                return records;
            }
        }

        var criteria = RecordCriteria(args, asked, columns);
        evaluator.WentThrough((long) rows * Math.Max(1, criteria.Count));
        for (var row = 1; row < rows; row++)
        {
            var place = row;
            if (criteria.Any(_ => _.All(criterion => criterion(place))))
            {
                records.Add(evaluator.CellValue(table.Sheet, table.FirstRow + row, table.FirstColumn + field));
            }
        }

        return records;

        // What each row of the criteria asks of a row of the table, by how far down that is.
        List<List<Func<int, bool>>> RecordCriteria(FunctionArguments arguments, FormulaArea area, Dictionary<string, int> headings)
        {
            var all = new List<List<Func<int, bool>>>();
            var (down, across) = Size(evaluator, FormulaValue.FromArea(area));
            for (var row = 1; row < down; row++)
            {
                var together = new List<Func<int, bool>>();
                for (var column = 0; column < across; column++)
                {
                    var value = evaluator.CellValue(area.Sheet, area.FirstRow + row, area.FirstColumn + column);
                    if (value.IsBlank)
                    {
                        continue;
                    }

                    var heading = FormulaCoercion.ToText(evaluator.CellValue(area.Sheet, area.FirstRow, area.FirstColumn + column));
                    if (!heading.IsError &&
                        headings.TryGetValue(heading.Text, out var at))
                    {
                        var criterion = FormulaCriterion.ParseFilter(value, arguments.DateSystem);
                        together.Add(_ => criterion.Matches(evaluator.CellValue(table.Sheet, table.FirstRow + _, table.FirstColumn + at)));
                        continue;
                    }

                    if (evaluator.Book.Cell(area.Sheet, area.FirstRow + row, area.FirstColumn + column) is {HasFormula: true} cell)
                    {
                        together.Add(_ => IsTrue(evaluator.MovedDown(cell, _ - 1)));
                        continue;
                    }

                    var holds = IsTrue(value);
                    together.Add(_ => holds);
                }

                all.Add(together);
            }

            return all;
        }

        static bool IsTrue(FormulaValue value) =>
            FormulaCoercion.ToBoolean(value) is {IsBoolean: true, Boolean: true};
    }

    // Cells with headings and something under them, or the error that there are none.
    static FormulaArea? Table(FunctionArguments args, int index, ref FormulaValue? error)
    {
        var raw = args.Raw(index);
        if (raw is {IsReference: true, Area.Rows: > 1})
        {
            return raw.Area;
        }

        error = raw.IsError ? raw : Error(FormulaError.Value);
        return null;
    }
}
