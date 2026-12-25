using System.Runtime.InteropServices;

// Functions: how far ranges are worked cell by cell in the arguments of one, and a function that takes one value
// worked out for each value of an array.
sealed partial class FormulaEvaluator
{
    /// <summary>What is worked out cell by cell in the part of the formula being worked out.</summary>
    public ArrayWork Work { get; private set; }

    // How many defined names the part being worked out is within.
    int names;

    // What SEARCH has looked for, which it looks for in each cell of a range.
    Dictionary<string, Regex>? searched;

    /// <summary>A text with wildcards as SEARCH looks for it, anywhere in another.</summary>
    public Regex Anywhere(string text)
    {
        searched ??= [];
        if (searched.TryGetValue(text, out var known))
        {
            return known;
        }

        // A formula looks for a few in many texts, or for many in a few.
        if (searched.Count == 16)
        {
            searched.Clear();
        }

        var whole = FormulaCriterion.Wildcard(text).ToString();
        return searched[text] = new(whole[1..^1], RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline);
    }

    /// <summary>What a cell's formula would come to so many rows further down, asked for where the cell itself is.</summary>
    public FormulaValue MovedDown(FormulaCell cell, int rows)
    {
        FormulaNode node;
        try
        {
            node = FormulaParser.Parse(FormulaShifter.Shift(cell.Formula!, rows, 0));
        }
        catch (FormulaSyntaxException)
        {
            Unsupported = true;
            return FormulaValue.FromError(FormulaError.Value);
        }

        var evaluator = new FormulaEvaluator(Book, cell.Sheet, cell.Row, cell.Column)
        {
            ArrayFormula = cell.ArrayRange != null
        };
        var value = evaluator.Final(evaluator.EvaluateCell(node));
        Unsupported |= evaluator.Unsupported;
        Volatile |= evaluator.Volatile;
        return value;
    }

    /// <summary>
    /// Set for an array formula that fills more than its own cell, or that Excel 365 keeps as one because it could
    /// (<c>cm</c>). INDEX and the lookups then find something for each of the values asked for, where in a formula
    /// entered with Ctrl+Shift+Enter in one cell they do for the first alone.
    /// </summary>
    public bool Spills { get; init; }

    /// <summary>
    /// Whether every range is worked cell by cell, those of an IF too: in an array formula, or in a defined name,
    /// which is worked out as one is.
    /// </summary>
    public bool IsArrayFormula => ArrayFormula || names > 0;

    /// <summary>Goes back to how ranges were worked before.</summary>
    public readonly ref struct Within(FormulaEvaluator evaluator, ArrayWork before)
    {
        public void Dispose() => evaluator.Work = before;
    }

    /// <summary>Works ranges cell by cell so far, until what is given back is disposed of.</summary>
    public Within Enter(ArrayWork work)
    {
        var before = Work;
        Work = work;
        return new(this, before);
    }

    /// <summary>How far ranges are worked cell by cell in an argument, by how far they are around the function.</summary>
    public ArrayWork WorkIn(FormulaFunction function, ArgumentKind kind, ArrayWork around)
    {
        if (IsArrayFormula ||
            kind == ArgumentKind.Array)
        {
            return ArrayWork.All;
        }

        switch (kind)
        {
            case ArgumentKind.Whole:
                return around == ArrayWork.All ? ArrayWork.Operators : ArrayWork.None;
            case ArgumentKind.Each or ArgumentKind.EachOfArray or ArgumentKind.FirstCell or ArgumentKind.Cells:
                // SUMPRODUCT(SUM(OFFSET(E1,ROW(E1:E5)-1,0))) reads all five.
                return around == ArrayWork.All || (function.MakesReferences && around == ArrayWork.Operators) ? ArrayWork.All : ArrayWork.None;
            default:
                return ArrayWork.None;
        }
    }

    FormulaValue Call(CallNode node)
    {
        if (!FormulaFunctions.TryGet(node.Name, out var function))
        {
            if (Function(node.Name) is { } made)
            {
                return Invoke(made, node.Arguments);
            }

            Unsupported = true;
            return FormulaValue.FromError(FormulaError.Name);
        }

        if (function.Volatile)
        {
            Volatile = true;
        }

        if (node.Arguments.Count < function.Least ||
            node.Arguments.Count > function.Most)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        var arguments = new FunctionArguments(this, node.Arguments, function);
        if (function.Kinds != null &&
            Stretch(function, arguments) is { } value)
        {
            return value;
        }

        return function.Invoke(arguments);
    }

    /// <summary>
    /// What a function that takes one value comes to for each value of an array that it is given,
    /// <c>MONTH(A2:A9)</c> in a SUMPRODUCT: an array as large, or where there are several arrays as large as the
    /// largest, the others stretched to it as an operator stretches them (<see cref="Pairwise"/>). Null where it
    /// has been given none.
    /// </summary>
    FormulaValue? Stretch(FormulaFunction function, FunctionArguments arguments)
    {
        List<(int Index, FormulaValue[,] Values)>? stretched = null;
        var within = -1;
        for (var index = 0; index < arguments.Count; index++)
        {
            var kind = function.Kind(index);
            if (kind is ArgumentKind.Whole or ArgumentKind.Array or ArgumentKind.Chosen ||
                !CanBeArray(arguments.Node(index)))
            {
                continue;
            }

            var value = Several(kind, arguments, index);
            if (kind == ArgumentKind.EachWithin)
            {
                within = index;
                arguments.Put(index, value.IsReferences ? Read(value) : value);
                continue;
            }

            // LET(x,SORT(A2:A9),COUNTIF(x,5)): what is looked through has to be cells, and is #VALUE! in each place.
            if (value.IsArray &&
                kind == ArgumentKind.Cells)
            {
                (stretched ??= []).Add((index, Map(value, _ => FormulaValue.FromError(FormulaError.Value)).Array));
                continue;
            }

            if (value.IsReferences ||
                value.IsArray)
            {
                (stretched ??= []).Add((index, value.Array));
                continue;
            }

            if (kind == ArgumentKind.EachOfArray &&
                value is {IsReference: true, Area.IsSingleCell: false})
            {
                return FormulaValue.FromError(FormulaError.Value);
            }

            arguments.Put(index, value);
        }

        if (stretched == null)
        {
            return null;
        }

        // VLOOKUP({"a";"b"},D1:E5,{1,2},FALSE) is an answer for each that is looked up, in the first of the columns.
        if (within >= 0)
        {
            arguments.Put(within, First(arguments.Raw(within)));
        }

        var rows = stretched.Max(_ => _.Values.GetLength(0));
        var columns = stretched.Max(_ => _.Values.GetLength(1));
        var result = new FormulaValue[rows, columns];
        var known = Known(function, stretched);
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                result[r, c] = Place(function, arguments, stretched, known, r, c);
            }
        }

        return function.MakesReferences ? FormulaValue.FromReferences(result) : FormulaValue.FromArray(result);
    }

    // What the function has come to by the one value that is another in each place, where it goes through cells
    // for it: a value that stands in the range more than once is asked for as often.
    Dictionary<(FormulaValueKind, double, string), FormulaValue>? Known(FormulaFunction function, List<(int Index, FormulaValue[,] Values)> stretched) =>
        Book.Remembers &&
        stretched is [var (index, _)] &&
        function.Kind(index) == ArgumentKind.Each &&
        function.Kind(0) == ArgumentKind.Cells
            ? []
            : null;

    // The function's result for the values in one place of the arrays; past the end of one that is smaller, #N/A.
    FormulaValue Place(
        FormulaFunction function,
        FunctionArguments arguments,
        List<(int Index, FormulaValue[,] Values)> stretched,
        Dictionary<(FormulaValueKind, double, string), FormulaValue>? known,
        int r,
        int c)
    {
        var last = FormulaValue.Blank;
        foreach (var (index, values) in stretched)
        {
            if (At(values, r, c) is not { } value)
            {
                return FormulaValue.FromError(FormulaError.NotAvailable);
            }

            // SUBTOTAL(9,OFFSET(A1,-1,0)): there are no such cells to go through.
            if (value.IsError &&
                function.Kind(index) == ArgumentKind.Cells)
            {
                return value;
            }

            arguments.Put(index, value);
            last = value;
        }

        if (known == null)
        {
            return One(function.Invoke(arguments), function);
        }

        ref var result = ref CollectionsMarshal.GetValueRefOrAddDefault(
            known,
            (last.Kind, last.IsError ? (int) last.Error : last.Number, last.Text),
            out var isKnown);
        if (!isKnown)
        {
            result = One(function.Invoke(arguments), function);
        }

        return result;
    }

    // One of the values of an array: a function that makes references leaves it one, and of several cells that any
    // other answers with it is the first in an array formula.
    FormulaValue One(FormulaValue value, FormulaFunction function) =>
        function.MakesReferences ? value : First(value);

    // An argument that a function takes one value of, as an array or as several ranges where it is to be worked
    // out for each of them, and otherwise as it is, or as the one value it is taken for.
    FormulaValue Several(ArgumentKind kind, FunctionArguments arguments, int index)
    {
        var raw = arguments.Raw(index);
        switch (kind)
        {
            case ArgumentKind.Cells:
                return raw;
            case ArgumentKind.FirstCell:
                return FirstCell(raw);
            case ArgumentKind.EachOfArray:
                if (raw.IsReference)
                {
                    return raw;
                }

                break;
            case ArgumentKind.EachWithin:
                if (arguments.IsOrdinary &&
                    !IsArrayFormula)
                {
                    return First(raw);
                }

                return raw.IsReference ? FormulaValue.FromArray(Values(raw.Area)) : raw;
            case ArgumentKind.One:
                if (Spills ||
                    IsDrawnOut(arguments.Node(index)))
                {
                    return raw.IsReference && IsArrayFormula ? FormulaValue.FromArray(Values(raw.Area)) : raw;
                }

                return First(raw);
        }

        // An operator's and a function's one value of what IF and the like answer with is the first.
        if (raw.IsArray &&
            arguments.IsOrdinary &&
            !IsArrayFormula &&
            IsPicked(arguments.Node(index)))
        {
            return First(raw);
        }

        if (raw is {IsReference: true, Area.IsSingleCell: false} or {IsReferences: true})
        {
            return arguments.Operand(index);
        }

        return raw;
    }

    // What N and T read: of cells the first, and of several ranges the first of each.
    FormulaValue FirstCell(FormulaValue value)
    {
        if (value.IsReference)
        {
            var area = value.Area;
            return CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
        }

        return value.IsReferences ? Map(FormulaValue.FromArray(value.Array), FirstCell) : value;
    }

    /// <summary>The one value a function takes that is not worked out for several: the first in an array formula.</summary>
    public FormulaValue First(FormulaValue value)
    {
        if (value.IsReference &&
            IsArrayFormula)
        {
            return FirstCell(value);
        }

        return Scalar(value);
    }

    // INDEX(E1:E5,N(IF(1,{1,3}))), which draws out the two where INDEX(E1:E5,{1,3}) is the first.
    static bool IsDrawnOut(FormulaNode node) =>
        node is CallNode {Name: "N" or "T", Arguments: [CallNode {Name: "IF"}]};

    // What a LET or a LAMBDA gives a name, and what a function of theirs answers with, could be a range too.
    bool IsPicked(FormulaNode node) =>
        node switch
        {
            CallNode call => FormulaFunctions.TryGet(call.Name, out var function) ? function.Picks : Given(call.Name) != null,
            NameNode {Sheet: null, Name: var name} => Given(name) != null,
            _ => node is InvokeNode
        };

    /// <summary>Whether something could come to an array, or to more cells than one, without working it out.</summary>
    public static bool CanBeArray(FormulaNode node) =>
        node switch
        {
            NumberNode or TextNode or BooleanNode or ErrorNode or MissingNode => false,
            ReferenceNode {Reference: { } reference} => reference.Shape == ReferenceShape.Invalid || reference.Bounds is var (firstRow, firstColumn, lastRow, lastColumn) && (firstRow != lastRow || firstColumn != lastColumn),
            _ => true
        };

    /// <summary>
    /// Several ranges read as an array for a function that takes them whole: a cell's value for a range of one, and
    /// for any other the first in an array formula and <c>#VALUE!</c> elsewhere.
    /// </summary>
    public FormulaValue Read(FormulaValue references) =>
        Map(
            FormulaValue.FromArray(references.Array),
            _ =>
            {
                if (!_.IsReference)
                {
                    return _;
                }

                var area = _.Area;
                return area.IsSingleCell || IsArrayFormula
                    ? CellValue(area.Sheet, area.FirstRow, area.FirstColumn)
                    : FormulaValue.FromError(FormulaError.Value);
            });
}
