/// <summary>
/// Where one value is wanted in a formula of what could be several. Excel 365 keeps a formula that has such a place as
/// an array formula when it is typed, and fills as many cells as it comes to. In a formula that is not kept so, as one
/// of an older Excel, one value is taken there (implicit intersection), and it is shown with an <c>@</c>:
/// <c>LEN(A1:A5)</c> typed is worked out for each cell, and read from an old file is <c>LEN(@A1:A5)</c>.
///
/// It goes by what is written and not by what it comes to: <c>INDEX(A1:A5,B1)</c> could be all five, were B1 nothing,
/// and <c>INDEX(A1:A5,2)</c> could not; <c>IFS</c> always could. The rules were asked of Excel over COM, some three
/// thousand six hundred formulas (<c>TypedFormulaTests</c>).
/// </summary>
sealed class FormulaNarrowing
{
    readonly FormulaNames names;
    readonly int sheet;

    // Whether it is asked what a formula typed is kept as, where nothing around a place takes lists in it.
    readonly bool typed;

    // What the names that a LET or a LAMBDA gives are.
    readonly Dictionary<string, Part> given = [with(StringComparer.OrdinalIgnoreCase)];

    FormulaNarrowing(FormulaNames names, int sheet, bool typed)
    {
        this.names = names;
        this.sheet = sheet;
        this.typed = typed;
    }

    /// <summary>The parts that one value is taken of: what is shown with an <c>@</c> in an ordinary formula.</summary>
    public List<FormulaNode> Narrowed { get; } = [];

    /// <summary>The <c>@</c>s that change nothing in an ordinary formula, one value being taken there without them.</summary>
    public List<UnaryNode> Implied { get; } = [];

    /// <summary>Those of an ordinary formula.</summary>
    public static FormulaNarrowing Of(FormulaNode formula, FormulaNames names, int sheet) =>
        Of(formula, names, sheet, false);

    /// <summary>Whether Excel 365 keeps a formula that is typed as an array formula.</summary>
    public static bool IsArray(FormulaNode formula, FormulaNames names, int sheet) =>
        Of(formula, names, sheet, true).Narrowed.Count > 0;

    static FormulaNarrowing Of(FormulaNode formula, FormulaNames names, int sheet, bool typed)
    {
        var narrowing = new FormulaNarrowing(names, sheet, typed);
        narrowing.Take(formula, ArgumentPlace.Value, new(ArrayWork.None, false, false));
        return narrowing;
    }

    // How far ranges are worked cell by cell around a part of the formula, whether a list there is taken whole,
    // whether one in an OFFSET that stands there by itself is, and whether a function that does is taken cell by cell.
    readonly record struct Around(ArrayWork Work, bool Lists, bool Moves, bool ByCell = false);

    // What a part comes to, and whether it is cells, as a function that takes a range has to have.
    readonly record struct Part(FormulaExtent Extent, bool IsReference = false)
    {
        public bool IsSeveral => Extent != FormulaExtent.One;
    }

    static readonly Part one = new(FormulaExtent.One);

    // A part of the formula in a place, of which one value is left where one is taken.
    Part Take(FormulaNode node, ArgumentPlace place, Around around)
    {
        var inside = Inside(place, around);
        if (node is UnaryNode {Operator: "@"} single)
        {
            var operand = Visit(single.Operand, inside);
            if (IsNarrowed(operand, place, around, inside))
            {
                Implied.Add(single);
            }

            return one;
        }

        var part = Visit(node, inside);
        if (!IsNarrowed(part, place, around, inside))
        {
            return part;
        }

        Narrowed.Add(node);
        return one;
    }

    Around Inside(ArgumentPlace place, Around around)
    {
        var byCell = place is ArgumentPlace.Array or ArgumentPlace.Source or ArgumentPlace.Counted;
        if (typed)
        {
            return new(ArrayWork.None, false, false, byCell);
        }

        var within = around.Work == ArrayWork.All ? ArrayWork.All : ArrayWork.None;
        var operators = around.Work == ArrayWork.All ? ArrayWork.Operators : ArrayWork.None;
        return place switch
        {
            ArgumentPlace.Value or ArgumentPlace.ValueOrRange => new(within, around.Lists, around.Lists),
            ArgumentPlace.Whole => new(operators, true, around.Lists),
            ArgumentPlace.Array => new(ArrayWork.All, true, true, byCell),
            ArgumentPlace.Source => new(ArrayWork.All, true, false, byCell),
            ArgumentPlace.Counted => new(ArrayWork.All, true, around.Lists, byCell),
            ArgumentPlace.Choice => new(ArrayWork.None, true, true),
            ArgumentPlace.Chosen => new(ArrayWork.None, true, false),
            ArgumentPlace.Kind => new(operators, true, true),
            ArgumentPlace.Move => new(around.Work == ArrayWork.None ? ArrayWork.None : ArrayWork.All, around.Moves, around.Moves),
            _ => new(ArrayWork.None, false, false)
        };
    }

    bool IsNarrowed(Part part, ArgumentPlace place, Around around, Around inside)
    {
        if (!part.IsSeveral)
        {
            return false;
        }

        switch (place)
        {
            case ArgumentPlace.Whole or
                ArgumentPlace.Array or
                ArgumentPlace.Source or
                ArgumentPlace.Counted or
                ArgumentPlace.Chosen:
                return part.Extent == FormulaExtent.Made &&
                       inside is {Work: ArrayWork.None, ByCell: false};
            case ArgumentPlace.One:
                return true;
            case ArgumentPlace.Choice:
                return part.Extent != FormulaExtent.List;
            case ArgumentPlace.RangeOrOne:
                return part.Extent != FormulaExtent.Cells;
            case ArgumentPlace.Kind:
                return part.Extent != FormulaExtent.List &&
                       around.Work != ArrayWork.All;
            case ArgumentPlace.Column:
                return around is {Work: ArrayWork.None, ByCell: false};
            case ArgumentPlace.ValueOrRange when part.Extent == FormulaExtent.Cells || (part.Extent == FormulaExtent.Picked && (part.IsReference || !typed)):
                return false;
        }

        return IsNarrowed(part, inside);
    }

    // Whether one value of something is taken where one is wanted.
    static bool IsNarrowed(Part part, Around around) =>
        part.IsSeveral &&
        around.Work == ArrayWork.None &&
        (part.Extent != FormulaExtent.List || !around.Lists);

    // An operator's operand.
    Part Operand(FormulaNode node, Around around)
    {
        var place = around with
        {
            Moves = around.Lists,
            ByCell = false
        };
        if (node is UnaryNode {Operator: "@"} single)
        {
            if (IsNarrowed(Visit(single.Operand, place), place))
            {
                Implied.Add(single);
            }

            return one;
        }

        var part = Visit(node, place);
        if (!IsNarrowed(part, place))
        {
            return part;
        }

        Narrowed.Add(node);
        return one;
    }

    Part Visit(FormulaNode node, Around around)
    {
        switch (node)
        {
            case ReferenceNode {Reference: var reference}:
                // Jan:Mar!A1 is a cell of each sheet.
                if (reference.Shape is ReferenceShape.Cell or ReferenceShape.Invalid &&
                    reference.Sheet?.Contains(':') != true)
                {
                    return one with {IsReference = true};
                }

                return new(FormulaExtent.Cells, true);
            case StructuredNode structured:
                return new(IsOneCell(structured.Specifier) ? FormulaExtent.One : FormulaExtent.Cells, true);
            case NameNode name:
                return Name(name);
            case ArrayNode:
                return new(FormulaExtent.List);
            case UnaryNode {Operator: "@"} single:
                Visit(single.Operand, around);
                return one;
            case UnaryNode unary:
                return Worked(Operand(unary.Operand, around));
            case PercentNode percent:
                return Worked(Operand(percent.Operand, around));
            case BinaryNode {Operator: ":"} range:
                Take(range.Left, ArgumentPlace.Chosen, around);
                Take(range.Right, ArgumentPlace.Chosen, around);
                return new(FormulaExtent.Cells, true);
            case BinaryNode binary:
                var left = Operand(binary.Left, around);
                var right = Operand(binary.Right, around);
                return Worked(left.IsSeveral ? left : right);
            case CallNode call:
                return Call(call, around);
            case InvokeNode invoke:
                Visit(invoke.Function, around);
                foreach (var argument in invoke.Arguments)
                {
                    Take(argument, ArgumentPlace.Chosen, around);
                }

                return new(FormulaExtent.Picked, true);
            default:
                return one;
        }
    }

    static Part Worked(Part part) =>
        part.IsSeveral ? new(FormulaExtent.List) : one;

    static bool IsOneCell(StructuredSpecifier specifier) =>
        specifier.Items is StructuredItems.ThisRow or StructuredItems.Headers or StructuredItems.Totals &&
        specifier.FirstColumn is { } first &&
        (specifier.LastColumn == null || string.Equals(first, specifier.LastColumn, StringComparison.OrdinalIgnoreCase));

    // A name is what it stands for where that is cells or a constant, and could be anything otherwise.
    Part Name(NameNode node)
    {
        if (node.Sheet == null &&
            given.TryGetValue(FormulaText.WithoutPrefix(node.Name), out var known))
        {
            return known;
        }

        return Named(node) switch
        {
            // =BYROW(A1:B5,SUM)
            null when FormulaText.IsFunction(node, names, sheet) => one,
            ReferenceNode {Reference: {Shape: ReferenceShape.Cell, Sheet: var on}} when on?.Contains(':') != true => one with {IsReference = true},
            NumberNode or TextNode or BooleanNode => one,
            ReferenceNode or StructuredNode => new(FormulaExtent.Cells, true),
            null when node.Sheet == null && names.Table(node.Name) != null => new(FormulaExtent.Cells, true),
            _ => new(FormulaExtent.Cells)
        };
    }

    FormulaNode? Named(NameNode node)
    {
        var scope = node.Sheet is { } on ? names.SheetIndex(on) : sheet;
        if (names.Name(scope, node.Name) is not { } formula)
        {
            return null;
        }

        try
        {
            return FormulaParser.Parse(formula);
        }
        catch (FormulaSyntaxException)
        {
            return null;
        }
    }

    Part Call(CallNode call, Around around)
    {
        var arguments = call.Arguments;
        switch (call.Name)
        {
            case "LET":
                return Let(arguments, around);
            case "LAMBDA":
                return Lambda(arguments, around);
        }

        var function = ExcelFunction.Find(call.Name);
        var parts = new Part[arguments.Count];
        var kept = false;
        for (var index = 0; index < arguments.Count; index++)
        {
            var place = function?.Place(index, arguments.Count) ?? ArgumentPlace.Whole;
            var part = Take(arguments[index], place, around);
            parts[index] = part;
            kept |= part.IsSeveral &&
                    (place is ArgumentPlace.Value or ArgumentPlace.Move or ArgumentPlace.Column ||
                     (place == ArgumentPlace.ValueOrRange && part.Extent is FormulaExtent.List or FormulaExtent.Made));
        }

        switch (call.Name)
        {
            // Always what it could be at the most, whatever it reads.
            case "ANCHORARRAY" or "INDIRECT" or "TRIMRANGE":
                return new(call.Name == "ANCHORARRAY" ? FormulaExtent.Cells : FormulaExtent.Picked, true);
            case "CELL" or "FILTERXML":
                return new(FormulaExtent.Made);
            case "ROW" or "COLUMN" or "ISFORMULA" or "FORMULATEXT":
                return parts.Any(_ => _.IsSeveral) ? new(FormulaExtent.Made) : one;
            case "IFERROR" or "IFNA" or "HYPERLINK":
                return parts.Any(_ => _.IsSeveral) ? new(FormulaExtent.Made) : one;
            case "IF" or "CHOOSE":
                return Chosen(parts);
            case "INDEX":
                return Index(arguments, parts);
            case "OFFSET":
                return kept || !IsOneMoved(arguments, parts) ? new(FormulaExtent.Picked, true) : one with {IsReference = true};
            case "XLOOKUP":
                return kept || IsWide(arguments, parts) ? new(FormulaExtent.List) : one;
        }

        // A function that Excel has not got is one of an add-in, or of the workbook's own.
        if (function == null)
        {
            return new(FormulaExtent.Picked, true);
        }

        return function.AnswersWithList || kept ? new(FormulaExtent.List) : one;
    }

    // IF and CHOOSE are what they choose from, and several where they are asked for several.
    static Part Chosen(Part[] parts)
    {
        if (parts.Length > 0 &&
            parts[0].IsSeveral)
        {
            return new(FormulaExtent.Picked);
        }

        var several = parts.Skip(1).Where(_ => _.IsSeveral).ToList();
        if (several.Count == 0)
        {
            return one with {IsReference = parts.Skip(1).Any(_ => _.IsReference)};
        }

        return new(FormulaExtent.Picked, several.TrueForAll(_ => _.IsReference));
    }

    // INDEX could be a whole row or column where it is not said which with a number, or found with MATCH.
    static Part Index(IReadOnlyList<FormulaNode> arguments, Part[] parts)
    {
        if (parts.Length == 0)
        {
            return one;
        }

        var source = parts[0];
        if (!source.IsSeveral)
        {
            return source;
        }

        var isOne = arguments.Count switch
        {
            1 => false,
            2 => source.IsReference && IsPicked(arguments[1]),
            _ => IsPicked(arguments[1]) && IsPicked(arguments[2])
        };
        return isOne ? one with {IsReference = source.IsReference} : new(FormulaExtent.Picked, source.IsReference);
    }

    static bool IsPicked(FormulaNode node) =>
        node switch
        {
            UnaryNode {Operator: "+", Operand: NumberNode number} => IsPicked(number),
            NumberNode {Value: var value} => value >= 1 && value == Math.Floor(value),
            CallNode {Name: "MATCH"} => true,
            _ => false
        };

    // OFFSET of one cell is one, if it is not to be higher or wider, or could not be.
    static bool IsOneMoved(IReadOnlyList<FormulaNode> arguments, Part[] parts) =>
        parts.Length > 0 &&
        !parts[0].IsSeveral &&
        arguments.Skip(3).All(_ => _ is NumberNode {Value: 1});

    // XLOOKUP answers with as many as the range it answers from has beside what it looks in.
    bool IsWide(IReadOnlyList<FormulaNode> arguments, Part[] parts)
    {
        if (parts.Length < 3 ||
            (parts.Length > 3 && parts[3].IsSeveral))
        {
            return parts.Length >= 3;
        }

        if (Size(arguments[1]) is not var (rows, columns) ||
            Size(arguments[2]) is not var (answerRows, answerColumns))
        {
            return true;
        }

        return (columns == 1 && answerRows == rows && answerColumns > 1) ||
               (rows == 1 && answerColumns == columns && answerRows > 1);
    }

    // How many rows and columns the cells have that something names; null where it names none.
    (int Rows, int Columns)? Size(FormulaNode node)
    {
        switch (node)
        {
            case ReferenceNode {Reference: {Shape: not ReferenceShape.Invalid} reference}:
                var (firstRow, firstColumn, lastRow, lastColumn) = reference.Bounds;
                return (lastRow - firstRow + 1, lastColumn - firstColumn + 1);
            case NameNode name when Named(name) is { } named && named is ReferenceNode or StructuredNode:
                return Size(named);
            case NameNode {Sheet: null} name when names.Table(name.Name) != null:
                return Size(new StructuredNode(name.Name, new(StructuredItems.Data, null, null)));
            case StructuredNode {Specifier: var specifier} structured when names.Table(structured.Table) is { } table:
                var from = specifier.FirstColumn is { } first ? table.ColumnIndex(first) : 0;
                var to = specifier.LastColumn is { } last ? table.ColumnIndex(last) : specifier.FirstColumn != null ? from : table.Columns.Count - 1;
                var rows = specifier.Items switch
                {
                    StructuredItems.Data => table.LastDataRow - table.FirstDataRow + 1,
                    StructuredItems.All => table.Range.RowCount,
                    _ => 1
                };
                return (rows, Math.Abs(to - from) + 1);
            default:
                return null;
        }
    }

    // LET(x,A1:A5,SUM(x*2)): a name is what it is given, and the whole is what the last argument is.
    Part Let(IReadOnlyList<FormulaNode> arguments, Around around)
    {
        for (var index = 0; index + 1 < arguments.Count; index += 2)
        {
            var part = Take(arguments[index + 1], ArgumentPlace.Chosen, around);
            if (arguments[index] is NameNode name)
            {
                // SUM(x*2) takes one value of x, whether it is a range or a list.
                given[FormulaText.WithoutPrefix(name.Name)] = part.IsSeveral ? new(FormulaExtent.Cells, part.IsReference) : part;
            }
        }

        if (arguments.Count == 0)
        {
            return one;
        }

        return Take(arguments[^1], ArgumentPlace.Chosen, around);
    }

    // What a LAMBDA is given can be anything.
    Part Lambda(IReadOnlyList<FormulaNode> arguments, Around around)
    {
        foreach (var argument in arguments.Take(arguments.Count - 1))
        {
            if (FormulaText.Parameter(argument) is var (name, _))
            {
                given[name] = new(FormulaExtent.Cells);
            }
        }

        if (arguments.Count > 0)
        {
            Take(arguments[^1], ArgumentPlace.Chosen, around);
        }

        return one;
    }
}
