/// <summary>
/// The number format that a formula typed in a cell of none (General) gives it: a sum of prices is a price, and
/// <c>=TODAY()</c> is a date.
///
/// It goes by what is written, and not by what it comes to. Excel reads the formula from left to right, an operator
/// after what it is between, and what it has at the end is the format:
/// <list type="bullet">
/// <item>The first cell with a format gives it its own, and a range is its first cell. One of another sheet, of a name
/// or of a table gives none.</item>
/// <item>A second date makes it General, as the days from one to the other are no date.</item>
/// <item>Any operator but <c>+</c> and <c>-</c> leaves it without one, for good.</item>
/// <item>A function starts afresh where that was among its arguments. Beyond that <c>SUM</c> and a few more leave it
/// as it is, and any other forgets a format that came of its arguments and puts back a date that was there before
/// them. <c>TODAY</c>, <c>PMT</c> and their like have a format of their own, which they give where there was none.</item>
/// <item>A time in hours, minutes and seconds goes past a day (<c>[h]:mm:ss</c>) if the last function is <c>SUM</c>.</item>
/// </list>
/// So <c>=C1+LEN("a")</c> is a price as <c>C1</c> is, <c>=C1+LEN("a"&amp;"b")</c> is not, and with a date in place of
/// the price it is one again. The rules were asked of Excel over COM (<c>FormulaFormatTests</c>).
/// </summary>
sealed class FormulaFormat
{
    static readonly Format general = new("General", null);

    readonly FormulaNames names;
    readonly int sheet;

    // The format code of a cell of the formula's sheet, by its row and column, and its style.
    readonly Func<int, int, Format> at;

    // The format so far. General is one, which nothing but a function changes; null is none.
    Format? found;

    // Whether an operator has left it without one.
    bool cleared;

    // The function last read to its end.
    string last = string.Empty;

    FormulaFormat(FormulaNames names, int sheet, Func<int, int, Format> at)
    {
        this.names = names;
        this.sheet = sheet;
        this.at = at;
    }

    /// <summary>
    /// A number format, by its code. One that a cell has is that of the cell's style too, as two of a file's can have
    /// the one code and be shown otherwise: <c>m/d/yyyy</c> is a date the way the reader's machine writes it when it is
    /// the one that Excel has built in, and as it says when it is not.
    /// </summary>
    public sealed record Format(string? Code, uint? Style);

    /// <summary>The format, or null where the cell is left as it is.</summary>
    public static Format? Of(FormulaNode formula, FormulaNames names, int sheet, Func<int, int, Format> at)
    {
        var format = new FormulaFormat(names, sheet, at);
        format.Read(formula);
        if (format.cleared ||
            format.found == general)
        {
            return null;
        }

        if (format.last == "SUM" &&
            string.Equals(format.found?.Code, "h:mm:ss", StringComparison.OrdinalIgnoreCase))
        {
            return new("[h]:mm:ss", null);
        }

        return format.found;
    }

    void Read(FormulaNode node)
    {
        switch (node)
        {
            case ReferenceNode {Reference: {Shape: not ReferenceShape.Invalid} reference} when reference.Sheet is not { } on || names.SheetIndex(on) == sheet:
                var (row, column, _, _) = reference.Bounds;
                Take(at(row, column));
                break;
            case UnaryNode unary:
                Read(unary.Operand);
                cleared |= unary.Operator == "@";
                break;
            case PercentNode percent:
                Read(percent.Operand);
                cleared = true;
                break;
            case BinaryNode binary:
                Read(binary.Left);
                Read(binary.Right);
                cleared |= binary.Operator is not ("+" or "-");
                break;
            case CallNode call:
                Function(call.Name, call.Arguments);
                break;
            case InvokeNode invoke:
                Function(string.Empty, [invoke.Function, ..invoke.Arguments]);
                break;
        }
    }

    void Take(Format? format)
    {
        if (cleared ||
            format?.Code is null or "General")
        {
            return;
        }

        if (found == null)
        {
            found = format;
        }
        else if (IsDate(found) &&
                 IsDate(format))
        {
            found = general;
        }
    }

    static bool IsDate(Format format) =>
        NumberFormat.ShowsDay(format.Code!);

    void Function(string name, IReadOnlyList<FormulaNode> arguments)
    {
        if (cleared)
        {
            return;
        }

        var before = found;
        foreach (var argument in arguments)
        {
            Read(argument);
        }

        last = name;
        if (cleared)
        {
            cleared = false;
            found = null;
        }

        if (name is
            "SUM" or "AVERAGE" or "MIN" or "MAX" or "MEDIAN" or
            "ROUND" or "ROUNDUP" or "ROUNDDOWN" or "INT" or "TRUNC" or "MOD" or
            "ANCHORARRAY")
        {
            return;
        }

        if (before == null)
        {
            found = Own(name);
        }
        else if (IsDate(before))
        {
            found = before;
            Take(Own(name));
        }
    }

    // The format of a function that has one, whatever it is given.
    static Format? Own(string name) =>
        name switch
        {
            "TODAY" or "DATE" => new("m/d/yyyy", null),
            "NOW" => new("m/d/yyyy h:mm", null),
            "TIME" => new("h:mm AM/PM", null),
            "PMT" or "IPMT" or "PPMT" or "PV" or "FV" or "NPV" or
                "SLN" or "SYD" or "DB" or "DDB" or "VDB" => new("\"$\"#,##0.00_);[Red](\"$\"#,##0.00)", null),
            "RATE" or "IRR" or "MIRR" => new("0%", null),
            _ => null
        };
}
