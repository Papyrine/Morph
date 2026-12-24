using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The numbers an <c>a:custGeom</c> names: DrawingML's own names for a shape's box and the guides its
/// <c>a:avLst</c> and <c>a:gdLst</c> work out from them. Lengths are in EMU and angles in 60000ths of a degree.
/// </summary>
/// <remarks>
/// Every name and operator was measured in PowerPoint 16, Word 16 and Excel 16 (2026-12-24), which agree. A
/// guide is worked out where it stands, from those before it, so none can go round in a circle; one that names
/// a later one, or itself, is a file Office will not open, and here reads it as nothing.
/// </remarks>
sealed class ShapeGuides(double width, double height)
{
    const double unitsPerDegree = 60000;

    // Two billion squared on the way to a coordinate is what Office works with too; past this what is worked
    // out from it might stop being a number
    const double most = 1e30;

    static readonly int[] shares = [2, 3, 4, 5, 6, 8, 10, 12, 32];
    static readonly int[] shorterShares = [2, 4, 6, 8, 16, 32];

    // Few shapes name anything but plain numbers, and those pay for no names
    Dictionary<string, double>? values;

    /// <summary>Works out a list's guides in turn. A name given again takes the new number from there on.</summary>
    public void Read(OpenXmlElement? list)
    {
        if (list == null)
        {
            return;
        }

        foreach (var guide in list.Elements<A.ShapeGuide>())
        {
            if (guide.Name?.Value is { } name &&
                guide.Formula?.Value is { } formula)
            {
                values ??= Names();
                values[name] = Work(formula);
            }
        }
    }

    /// <summary>The number a coordinate, a radius or an angle says, itself or by a name; false for neither.</summary>
    public bool TryRead([NotNullWhen(true)] string? text, out double value)
    {
        if (text == null)
        {
            value = 0;
            return false;
        }

        if (double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out value))
        {
            value = Bounded(value);
            return true;
        }

        values ??= Names();
        return values.TryGetValue(text.Trim(), out value);
    }

    double Work(string formula)
    {
        var words = formula.Split((char[]?) null, StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 0)
        {
            return 0;
        }

        var x = Operand(1);
        var y = Operand(2);
        var z = Operand(3);
        return Bounded(words[0] switch
        {
            "val" => x,
            // Divided by nothing, Office leaves the number as it is
            "*/" => z == 0 ? x * y : x * y / z,
            "+-" => x + y - z,
            "+/" => z == 0 ? x + y : (x + y) / z,
            "?:" => x > 0 ? y : z,
            "abs" => Math.Abs(x),
            "max" => Math.Max(x, y),
            "min" => Math.Min(x, y),
            // The lower bound first, where the two are the wrong way round
            "pin" => y < x ? x : y > z ? z : y,
            "mod" => Math.Sqrt(x * x + y * y + z * z),
            "sqrt" => Math.Sqrt(Math.Max(0, x)),
            "sin" => x * Math.Sin(Radians(y)),
            "cos" => x * Math.Cos(Radians(y)),
            "tan" => x * Math.Tan(Radians(y)),
            "at2" => Math.Atan2(y, x) * 180 / Math.PI * unitsPerDegree,
            "cat2" => x * Math.Cos(Math.Atan2(z, y)),
            "sat2" => x * Math.Sin(Math.Atan2(z, y)),
            _ => 0
        });

        double Operand(int index) =>
            index < words.Length && TryRead(words[index], out var value) ? value : 0;
    }

    static double Radians(double angle) =>
        ShapeFormula.Radians(angle / unitsPerDegree);

    static double Bounded(double value) =>
        double.IsFinite(value) ? Math.Clamp(value, -most, most) : 0;

    Dictionary<string, double> Names()
    {
        var shorter = Math.Min(width, height);
        var names = new Dictionary<string, double>(64, StringComparer.Ordinal)
        {
            ["l"] = 0,
            ["t"] = 0,
            ["r"] = width,
            ["b"] = height,
            ["w"] = width,
            ["h"] = height,
            ["hc"] = width / 2,
            ["vc"] = height / 2,
            ["ss"] = shorter,
            ["ls"] = Math.Max(width, height),
            ["cd2"] = 180 * unitsPerDegree,
            ["cd4"] = 90 * unitsPerDegree,
            ["cd8"] = 45 * unitsPerDegree,
            ["3cd4"] = 270 * unitsPerDegree,
            ["3cd8"] = 135 * unitsPerDegree,
            ["5cd8"] = 225 * unitsPerDegree,
            ["7cd8"] = 315 * unitsPerDegree
        };
        foreach (var share in shares)
        {
            names[$"wd{share}"] = width / share;
            names[$"hd{share}"] = height / share;
        }

        foreach (var share in shorterShares)
        {
            names[$"ssd{share}"] = shorter / share;
        }

        return names;
    }
}
