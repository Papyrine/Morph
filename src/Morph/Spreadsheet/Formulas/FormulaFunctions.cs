/// <summary>
/// The functions the engine works out, by name. A formula calling one it has not got keeps the value
/// Excel cached for it, and the workbook asks Excel to work it out on opening
/// (<see cref="FormulaWorkbook.NeedsExcel"/>), so the gaps here cost accuracy only in what the grid
/// shows until the file is next opened in Excel — never what Excel shows.
///
/// The set began from what the corpus calls — IFERROR, IF, ISBLANK, SUBTOTAL, TODAY, VLOOKUP, SUM,
/// TEXT, COUNTIFS, ROW, WEEKDAY, COUNTIF, SUMIFS, COUNTA, MIN, SUMPRODUCT, RANK.EQ — and adds the
/// everyday functions around them.
/// </summary>
static partial class FormulaFunctions
{
    static readonly Dictionary<string, FormulaFunction> functions = Register();

    public static IEnumerable<string> Names => functions.Keys;

    public static bool TryGet(string name, [NotNullWhen(true)] out FormulaFunction? function) =>
        functions.TryGetValue(name, out function);

    static Dictionary<string, FormulaFunction> Register()
    {
        var all = new Dictionary<string, FormulaFunction>(StringComparer.OrdinalIgnoreCase);
        void Add(FormulaFunction function) => all[function.Name] = function;
        RegisterMath(Add);
        RegisterStatistics(Add);
        RegisterLogical(Add);
        RegisterInformation(Add);
        RegisterText(Add);
        RegisterDates(Add);
        RegisterLookup(Add);
        RegisterArrays(Add);
        RegisterShaping(Add);
        RegisterLambdas(Add);
        RegisterTrigonometry(Add);
        RegisterCounting(Add);
        RegisterEngineering(Add);
        RegisterComplex(Add);
        RegisterAggregate(Add);
        RegisterDistributions(Add);
        RegisterSummaries(Add);
        RegisterRegression(Add);
        RegisterFinance(Add);
        RegisterSecurities(Add);
        RegisterSplitting(Add);
        RegisterPatterns(Add);
        RegisterWording(Add);
        RegisterWorkbook(Add);
        RegisterDatabase(Add);
        return all;
    }

    // A function that takes in each place what Excel does (ExcelFunctions.txt).
    static FormulaFunction Placed(FormulaFunction function)
    {
        ExcelFunction? known = null;
        return function with {Kinds = Kind};

        ArgumentKind Kind(int index) =>
            (known ??= ExcelFunction.Find(function.Name)!).Place(index, index + 1) switch
            {
                ArgumentPlace.Value or ArgumentPlace.Move => ArgumentKind.Each,
                ArgumentPlace.ValueOrRange => ArgumentKind.EachOfArray,
                ArgumentPlace.Array or ArgumentPlace.Source or ArgumentPlace.Counted => ArgumentKind.Array,
                ArgumentPlace.One => ArgumentKind.One,
                ArgumentPlace.Choice or ArgumentPlace.Chosen => ArgumentKind.Chosen,
                _ => ArgumentKind.Whole
            };
    }

    // Adds functions that take one value of each of their arguments.
    static Action<FormulaFunction> Each(Action<FormulaFunction> add) =>
        _ => add(Taking(_, ArgumentKind.Each));

    // A function with the kinds of its arguments, the last being that of all there are after it.
    static FormulaFunction Taking(FormulaFunction function, params ArgumentKind[] kinds) =>
        function with {Kinds = _ => kinds[Math.Min(_, kinds.Length - 1)]};

    // One of the ToolPak's, where an argument it has to have is #N/A if it is left empty, EDATE(A1,), and not 0. One
    // before it that is an error already comes first.
    static FormulaFunction Filled(FormulaFunction function) =>
        function with
        {
            Invoke = args =>
            {
                for (var index = 0; index < function.Least; index++)
                {
                    if (args.IsMissing(index))
                    {
                        return Error(FormulaError.NotAvailable);
                    }

                    var given = args.Raw(index);
                    if (given.IsText)
                    {
                        given = FormulaCoercion.ToNumber(given, args.DateSystem);
                    }

                    if (given.IsError)
                    {
                        break;
                    }
                }

                return function.Invoke(args);
            }
        };

    // One that takes pairs of a range and what is asked of it, after so many ranges.
    static FormulaFunction TakingPairs(FormulaFunction function, int first) =>
        function with {Kinds = _ => _ >= first && (_ - first) % 2 == 1 ? ArgumentKind.Each : ArgumentKind.Cells};

    static FormulaValue Error(FormulaError error) =>
        FormulaValue.FromError(error);

    static FormulaValue Number(double value) =>
        FormulaValue.FromNumber(value);

    /// <summary>Every value of the arguments, ranges read cell by cell, and blank cells left out.</summary>
    static IEnumerable<FormulaValue> Values(FunctionArguments args, int first)
    {
        for (var index = first; index < args.Count; index++)
        {
            if (args.IsMissing(index))
            {
                yield return FormulaValue.Blank;
                continue;
            }

            var raw = args.Raw(index);
            if (raw.IsReference)
            {
                foreach (var (_, value) in args.Evaluator.Cells(raw.Area))
                {
                    if (!value.IsBlank)
                    {
                        yield return value;
                    }
                }

                continue;
            }

            if (raw.IsArray)
            {
                foreach (var value in raw.Array)
                {
                    yield return value;
                }

                continue;
            }

            yield return raw;
        }
    }

    // A whole number argument, as Excel truncates them: 2.9 columns is 2.
    static FormulaValue Integer(FunctionArguments args, int index, double fallback)
    {
        var number = args.Number(index, fallback);
        if (number.IsError)
        {
            return number;
        }

        return Number(Math.Truncate(number.Number));
    }

    // The value at a position of a range or an array, by rows and columns from 0.
    static FormulaValue At(FormulaEvaluator evaluator, FormulaValue source, int row, int column)
    {
        if (source.IsReference)
        {
            var area = source.Area;
            return evaluator.CellValue(area.Sheet, area.FirstRow + row, area.FirstColumn + column);
        }

        if (source.IsArray)
        {
            return source.Array[row, column];
        }

        return source;
    }

    // How many rows and columns there are to go along in a range or an array: of a whole column as many as have cells.
    static (int Rows, int Columns) Size(FormulaEvaluator evaluator, FormulaValue source)
    {
        if (source.IsReference)
        {
            var area = source.Area;
            if (area.Sheet < 0 ||
                area.Sheet >= evaluator.Book.Sheets.Count)
            {
                return (area.Rows, area.Columns);
            }

            var sheet = evaluator.Book.Sheets[area.Sheet];
            return (
                area.LastRow == CellReference.MaxRow ? Math.Max(1, Math.Min(area.LastRow, sheet.MaxRow) - area.FirstRow + 1) : area.Rows,
                area.LastColumn == CellReference.MaxColumn ? Math.Max(1, Math.Min(area.LastColumn, sheet.MaxColumn) - area.FirstColumn + 1) : area.Columns);
        }

        if (source.IsArray)
        {
            return (source.Array.GetLength(0), source.Array.GetLength(1));
        }

        return (1, 1);
    }
}
