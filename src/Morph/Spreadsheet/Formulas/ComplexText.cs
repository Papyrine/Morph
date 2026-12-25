using System.Numerics;

/// <summary>A complex number as Excel has one, a text: 3+4i, or with a j.</summary>
static class ComplexText
{
    /// <summary>The number of an argument and the letter it is written with, none where it has no such part.</summary>
    public static (Complex Value, char Letter)? Read(FunctionArguments args, int index, out FormulaValue error)
    {
        if (args.IsMissing(index))
        {
            error = FormulaValue.FromError(FormulaError.NotAvailable);
            return null;
        }

        return Read(args.Scalar(index), out error);
    }

    public static (Complex Value, char Letter)? Read(FormulaValue value, out FormulaValue error)
    {
        error = value.IsError ? value : FormulaValue.FromError(value.IsBoolean ? FormulaError.Value : FormulaError.Number);
        if (value.IsBlank)
        {
            return (Complex.Zero, '\0');
        }

        if (value.IsNumber)
        {
            return (new(value.Number, 0), '\0');
        }

        return value.IsText ? Parse(value.Text) : null;
    }

    static (Complex, char)? Parse(string written)
    {
        var text = written.Replace(" ", string.Empty);
        if (text.Length == 0)
        {
            return null;
        }

        if (text[^1] is not ('i' or 'j'))
        {
            return Number(text) is { } real ? (new(real, 0), '\0') : null;
        }

        var letter = text[^1];
        text = text[..^1];

        // The sign between the two parts is the last that is not of a power of ten.
        var between = text.Length - 1;
        while (between > 0 &&
               (text[between] is not ('+' or '-') || text[between - 1] is 'e' or 'E'))
        {
            between--;
        }

        var before = between > 0 ? Number(text[..between]) : 0;
        var last = between > 0 ? text[between..] : text;
        var imaginary = last switch
        {
            "" or "+" => 1,
            "-" => -1,
            _ => Number(last)
        };
        return before is { } first && imaginary is { } second ? (new(first, second), letter) : null;
    }

    static double? Number(string text) =>
        double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out var number)
            ? number
            : null;

    /// <summary>A number as text, the part that is nothing left out; <c>#NUM!</c> for one that is none.</summary>
    public static FormulaValue Write(Complex value, char letter)
    {
        if (!double.IsFinite(value.Real) ||
            !double.IsFinite(value.Imaginary))
        {
            return FormulaValue.FromError(FormulaError.Number);
        }

        if (value.Imaginary == 0)
        {
            return FormulaValue.FromText(Written(value.Real));
        }

        var imaginary = value.Imaginary switch
        {
            1 => "",
            -1 => "-",
            _ => Written(value.Imaginary)
        };
        var sign = value.Real != 0 && value.Imaginary > 0 ? "+" : "";
        return FormulaValue.FromText((value.Real == 0 ? "" : Written(value.Real)) + sign + imaginary + (letter == '\0' ? 'i' : letter));
    }

    // As it is anywhere, but that a number of 21 digits is written without an E, as one of 20 is.
    static string Written(double value) =>
        Math.Abs(value) is >= 1e20 and < 1e21
            ? decimal.Parse(value.ToString("E14", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture).ToString("0", CultureInfo.InvariantCulture)
            : FormulaCoercion.ToText(FormulaValue.FromNumber(value)).Text;
}
