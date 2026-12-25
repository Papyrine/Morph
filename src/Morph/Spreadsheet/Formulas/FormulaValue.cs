/// <summary>What a value is: a cell's content, a formula's result, or something in between.</summary>
enum FormulaValueKind : byte
{
    Blank,
    Number,
    Text,
    Boolean,
    Error,

    /// <summary>A rectangle of values: an array constant, or what an operation over a range made.</summary>
    Array,

    /// <summary>
    /// Cells, not yet read: what a reference evaluates to, so that a function can tell <c>SUM(A1:A9)</c>
    /// from <c>SUM(1, 2)</c> — it counts text and logicals typed as arguments but not ones in cells — and
    /// <c>ROW</c> or <c>ISBLANK</c> can see the cell rather than what is in it.
    /// </summary>
    Reference,

    /// <summary>A rectangle of references, which OFFSET and INDIRECT make of one of values, with an error for one there is not.</summary>
    References,

    /// <summary>A function (<see cref="FormulaLambda"/>), which can be given to another. A cell that comes to one has <c>#CALC!</c>.</summary>
    Lambda
}

/// <summary>
/// One value of a formula, as Excel has them: blank, a number, text, a logical, an error, an array of
/// values, or a reference to cells. Dates are numbers (serial days), as they are in the file.
///
/// Kept to 24 bytes, the text, the array or the area being one field, because an operation over a range
/// makes one for every cell of it: SUMPRODUCT over 8,000 rows makes 40,000 of them in a formula.
/// </summary>
readonly struct FormulaValue
{
    readonly object? content;

    FormulaValue(FormulaValueKind kind, double number = 0, object? content = null, FormulaError error = FormulaError.Value)
    {
        Kind = kind;
        Number = number;
        this.content = content;
        Error = error;
    }

    public FormulaValueKind Kind { get; }

    /// <summary>The number, or for a logical 1 or 0.</summary>
    public double Number { get; }

    public string Text => content as string ?? string.Empty;

    public bool Boolean => Number != 0;

    public FormulaError Error { get; }

    public FormulaValue[,] Array => content as FormulaValue[,] ?? new FormulaValue[0, 0];

    public FormulaArea Area
    {
        get
        {
            if (content is FormulaArea area)
            {
                return area;
            }

            return default;
        }
    }

    public bool IsBlank => Kind == FormulaValueKind.Blank;

    public bool IsError => Kind == FormulaValueKind.Error;

    public bool IsNumber => Kind == FormulaValueKind.Number;

    public bool IsText => Kind == FormulaValueKind.Text;

    public bool IsBoolean => Kind == FormulaValueKind.Boolean;

    public bool IsArray => Kind == FormulaValueKind.Array;

    public bool IsReference => Kind == FormulaValueKind.Reference;

    public bool IsReferences => Kind == FormulaValueKind.References;

    /// <summary>The function that it is, null where it is none.</summary>
    public FormulaLambda? Lambda => content as FormulaLambda;

    public static FormulaValue Blank => default;

    public static FormulaValue True { get; } = new(FormulaValueKind.Boolean, 1);

    public static FormulaValue False { get; } = new(FormulaValueKind.Boolean);

    public static FormulaValue EmptyText { get; } = new(FormulaValueKind.Text, content: string.Empty);

    /// <summary>A number; an infinity or a NaN, which Excel has no way to hold, is <c>#NUM!</c>.</summary>
    public static FormulaValue FromNumber(double number)
    {
        if (!double.IsFinite(number))
        {
            return FromError(FormulaError.Number);
        }

        // Excel has no negative zero, and nothing between 0 and the least number of all its digits.
        if (Math.Abs(number) < 2.2250738585072014E-308)
        {
            number = 0;
        }

        return new(FormulaValueKind.Number, number);
    }

    public static FormulaValue FromText(string text) =>
        new(FormulaValueKind.Text, content: text);

    public static FormulaValue FromBoolean(bool value)
    {
        if (value)
        {
            return True;
        }

        return False;
    }

    public static FormulaValue FromError(FormulaError error) =>
        new(FormulaValueKind.Error, error: error);

    public static FormulaValue FromArray(FormulaValue[,] values)
    {
        // A one-by-one array is the value in it, as Excel treats {5}.
        if (values.GetLength(0) == 1 &&
            values.GetLength(1) == 1)
        {
            return values[0, 0];
        }

        return new(FormulaValueKind.Array, content: values);
    }

    /// <summary>An array as it is, of one value too.</summary>
    public static FormulaValue FromWhole(FormulaValue[,] values) =>
        new(FormulaValueKind.Array, content: values);

    public static FormulaValue FromArea(FormulaArea area) =>
        new(FormulaValueKind.Reference, content: area);

    public static FormulaValue FromLambda(FormulaLambda lambda) =>
        new(FormulaValueKind.Lambda, content: lambda);

    public static FormulaValue FromReferences(FormulaValue[,] references)
    {
        if (references.GetLength(0) == 1 &&
            references.GetLength(1) == 1)
        {
            return references[0, 0];
        }

        return new(FormulaValueKind.References, content: references);
    }

    public override string ToString() =>
        Kind switch
        {
            FormulaValueKind.Blank => "(blank)",
            FormulaValueKind.Number => Number.ToString(CultureInfo.InvariantCulture),
            FormulaValueKind.Text => $"\"{Text}\"",
            FormulaValueKind.Boolean when Boolean => "TRUE",
            FormulaValueKind.Boolean => "FALSE",
            FormulaValueKind.Error => FormulaErrors.Text(Error),
            FormulaValueKind.Array or FormulaValueKind.References => $"{{{Array.GetLength(0)}x{Array.GetLength(1)}}}",
            FormulaValueKind.Lambda => FormulaErrors.Text(FormulaError.Calc),
            _ => Area.ToString()
        };
}
