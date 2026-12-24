/// <summary>
/// Works out one expression of <c>PresetShapes.txt</c>: numbers, names, <c>+ - * /</c>, brackets and the
/// functions that file's head lists. Angles are in degrees.
/// </summary>
ref struct ShapeFormula
{
    readonly ReadOnlySpan<char> text;
    readonly Dictionary<string, double>.AlternateLookup<ReadOnlySpan<char>> names;
    int position;

    ShapeFormula(ReadOnlySpan<char> text, Dictionary<string, double> names)
    {
        this.text = text;
        this.names = names.GetAlternateLookup<ReadOnlySpan<char>>();
    }

    public static double Evaluate(ReadOnlySpan<char> text, Dictionary<string, double> names) =>
        new ShapeFormula(text, names).Sum();

    /// <summary>The numbers of a comma-separated list, each an expression.</summary>
    public static double[] EvaluateList(ReadOnlySpan<char> text, Dictionary<string, double> names)
    {
        var formula = new ShapeFormula(text, names);
        var numbers = new List<double>(4);
        do
        {
            numbers.Add(formula.Sum());
        }
        while (formula.Take(','));

        return [.. numbers];
    }

    double Sum()
    {
        var value = Product();
        while (true)
        {
            if (Take('+'))
            {
                value += Product();
            }
            else if (Take('-'))
            {
                value -= Product();
            }
            else
            {
                return value;
            }
        }
    }

    double Product()
    {
        var value = Unary();
        while (true)
        {
            if (Take('*'))
            {
                value *= Unary();
            }
            else if (Take('/'))
            {
                // A handle dragged to nothing divides by it
                value = Unary() is not 0 and var divisor ? value / divisor : 0;
            }
            else
            {
                return value;
            }
        }
    }

    double Unary()
    {
        if (Take('-'))
        {
            return -Unary();
        }

        if (Take('('))
        {
            var value = Sum();
            Take(')');
            return value;
        }

        var start = position;
        if (char.IsAsciiLetter(text[position]))
        {
            while (position < text.Length &&
                   char.IsAsciiLetterOrDigit(text[position]))
            {
                position++;
            }

            var name = text[start..position];
            return Take('(') ? Function(name) : names[name];
        }

        while (position < text.Length &&
               (char.IsAsciiDigit(text[position]) || text[position] == '.'))
        {
            position++;
        }

        return double.Parse(text[start..position], NumberStyles.Float, CultureInfo.InvariantCulture);
    }

    double Function(ReadOnlySpan<char> name)
    {
        Span<double> given = stackalloc double[4];
        var count = 0;
        do
        {
            given[count] = Sum();
            count++;
        }
        while (Take(','));

        Take(')');
        return name switch
        {
            "min" => Math.Min(given[0], given[1]),
            "max" => Math.Max(given[0], given[1]),
            // The upper bound first, as PowerPoint: a shape too small for its handle bounds it below zero
            "pin" => given[1] < given[0] ? given[0] : given[1] > given[2] ? given[2] : given[1],
            "if" => given[0] > 0 ? given[1] : given[2],
            "abs" => Math.Abs(given[0]),
            "sqrt" => Math.Sqrt(Math.Max(0, given[0])),
            "sin" => Math.Sin(Radians(given[0])),
            "cos" => Math.Cos(Radians(given[0])),
            "tan" => Math.Tan(Radians(given[0])),
            "atan" => Degrees(Math.Atan(given[0])),
            "atan2" => Degrees(Math.Atan2(given[0], given[1])),
            "wrap" => Wrap(given[0]),
            "arcx" => given[0] * Math.Cos(Radians(EllipseAngle(given[0], given[1], given[2]))),
            "arcy" => given[1] * Math.Sin(Radians(EllipseAngle(given[0], given[1], given[2]))),
            "nearest" => Nearest(given[0], given[1], given[2], given[3]),
            _ => throw new InvalidOperationException($"PresetShapes.txt uses an unknown function: {name}")
        };
    }

    static double Nearest(double to, double a, double b, double c)
    {
        if (a == 0)
        {
            return 0;
        }

        var root = Math.Sqrt(Math.Max(0, b * b - a * c));
        var first = (root - b) / a;
        var second = (-root - b) / a;
        return Math.Abs(first - to) <= Math.Abs(second - to) ? first : second;
    }

    bool Take(char expected)
    {
        while (position < text.Length &&
               text[position] == ' ')
        {
            position++;
        }

        if (position == text.Length ||
            text[position] != expected)
        {
            return false;
        }

        position++;
        return true;
    }

    public static double Radians(double degrees) =>
        degrees * Math.PI / 180;

    static double Degrees(double radians) =>
        radians * 180 / Math.PI;

    static double Wrap(double degrees)
    {
        var turned = degrees % 360;
        return turned > 0 ? turned : turned + 360;
    }

    /// <summary>
    /// The angle an ellipse's own equation takes for the point of it that is seen in a direction from its
    /// centre, in the same turn as the direction. DrawingML gives its arcs the direction, so on an ellipse
    /// that is no circle the two differ everywhere but at the ends of its axes.
    /// </summary>
    public static double EllipseAngle(double radiusX, double radiusY, double direction)
    {
        // An ellipse drawn in to a line has no direction but along it, and its equation takes the angle as it
        // is: a quarter turn of no width goes straight up by its height
        if (radiusX == 0 ||
            radiusY == 0)
        {
            return direction;
        }

        var radians = Radians(direction);
        var angle = Degrees(Math.Atan2(radiusX * Math.Sin(radians), radiusY * Math.Cos(radians)));
        return angle + 360 * Math.Round((direction - angle) / 360);
    }
}
