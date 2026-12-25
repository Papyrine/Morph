using System.Numerics;

// IMSUM, IMSQRT and the rest, which take and give a complex number as text: 3+4i.
static partial class FormulaFunctions
{
    static void RegisterComplex(Action<FormulaFunction> add)
    {
        add(Placed(new("COMPLEX", 2, 3, MadeComplex)));
        OfComplex("IMABS", (value, _) => Number(Complex.Abs(value)));
        OfComplex("IMREAL", (value, _) => Number(value.Real));
        OfComplex("IMAGINARY", (value, _) => Number(value.Imaginary));
        OfComplex("IMARGUMENT", (value, _) => value == Complex.Zero ? Error(FormulaError.DivideByZero) : Number(value.Phase));
        ToComplex("IMCONJUGATE", Complex.Conjugate);
        ToComplex("IMEXP", Complex.Exp);
        ToComplex("IMSQRT", _ => _ == Complex.Zero ? _ : Complex.FromPolarCoordinates(Math.Sqrt(Complex.Abs(_)), _.Phase / 2));
        ToComplex("IMLN", _ => Logarithm(_, 1));
        ToComplex("IMLOG10", _ => Logarithm(_, Math.Log(10)));
        ToComplex("IMLOG2", _ => Logarithm(_, Math.Log(2)));
        ToComplex("IMSIN", Sine);
        ToComplex("IMCOS", Cosine);
        ToComplex("IMTAN", _ => Tangent(_));
        ToComplex("IMSEC", _ => Inverse(Cosine(_)));
        ToComplex("IMCSC", _ => Inverse(Sine(_)));
        ToComplex("IMCOT", _ => _ == Complex.Zero ? nothing : Inverse(Tangent(_)));

        // A hyperbolic function is the other one of the number turned by a right angle.
        ToComplex("IMSINH", _ => Turned(Sine(Turned(_, 1)), -1));
        ToComplex("IMCOSH", _ => Cosine(Turned(_, 1)));
        ToComplex("IMSECH", _ => Inverse(Cosine(Turned(_, 1))));
        ToComplex("IMCSCH", _ => Inverse(Turned(Sine(Turned(_, 1)), -1)));
        add(Placed(new("IMDIV", 2, 2, _ => OfTwo(_, (first, second) => second == Complex.Zero ? nothing : first / second))));
        add(Placed(new("IMSUB", 2, 2, _ => OfTwo(_, (first, second) => first - second))));
        add(Placed(new("IMPOWER", 2, 2, Power)));
        add(Filled(Placed(new("IMSUM", 1, 255, _ => OfMany(_, (first, second) => first + second)))));
        add(Filled(Placed(new("IMPRODUCT", 1, 255, _ => OfMany(_, (first, second) => first * second)))));

        void OfComplex(string name, Func<Complex, char, FormulaValue> map) =>
            add(Placed(new(name, 1, 1, args =>
                ComplexText.Read(args, 0, out var error) is var (value, letter) ? map(value, letter) : error)));

        void ToComplex(string name, Func<Complex, Complex> map) =>
            OfComplex(name, (value, letter) => ComplexText.Write(map(value), letter));
    }

    static readonly Complex nothing = new(double.NaN, double.NaN);

    static Complex Logarithm(Complex value, double by) =>
        value == Complex.Zero ? nothing : new(Math.Log(Complex.Abs(value)) / by, value.Phase / by);

    static Complex Sine(Complex value) =>
        new(FormulaAngles.Sin(value.Real) * Math.Cosh(value.Imaginary), FormulaAngles.Cos(value.Real) * Math.Sinh(value.Imaginary));

    static Complex Cosine(Complex value) =>
        new(FormulaAngles.Cos(value.Real) * Math.Cosh(value.Imaginary), -FormulaAngles.Sin(value.Real) * Math.Sinh(value.Imaginary));

    static Complex Tangent(Complex value)
    {
        // Past where the hyperbolic functions have any number it is all but i.
        if (Math.Abs(value.Imaginary) > 350)
        {
            return new(4 * Math.Sin(value.Real) * Math.Cos(value.Real) * Math.Exp(-2 * Math.Abs(value.Imaginary)), Math.Sign(value.Imaginary));
        }

        var below = Math.Pow(Math.Cos(value.Real), 2) + Math.Pow(Math.Sinh(value.Imaginary), 2);
        return new(Math.Sin(value.Real) * Math.Cos(value.Real) / below, Math.Sinh(value.Imaginary) * Math.Cosh(value.Imaginary) / below);
    }

    static Complex Inverse(Complex value) =>
        value == Complex.Zero ? nothing :
        double.IsInfinity(Complex.Abs(value)) ? Complex.Zero :
        Complex.One / value;

    // A number times i, or times -i.
    static Complex Turned(Complex value, int way) =>
        new(-way * value.Imaginary, way * value.Real);

    static FormulaValue MadeComplex(FunctionArguments args)
    {
        var real = Strict(args, 0);
        if (real.IsError)
        {
            return real;
        }

        var imaginary = Strict(args, 1);
        if (imaginary.IsError)
        {
            return imaginary;
        }

        var letter = args.IsMissing(2) ? FormulaValue.EmptyText : args.Text(2);
        return letter.IsError ? letter :
            letter.Text is not ("" or "i" or "j") ? Error(FormulaError.Value) :
            ComplexText.Write(new(real.Number, imaginary.Number), letter.Text == "j" ? 'j' : 'i');
    }

    static FormulaValue OfTwo(FunctionArguments args, Func<Complex, Complex, Complex> map)
    {
        if (ComplexText.Read(args, 0, out var error) is not var (first, letter) ||
            ComplexText.Read(args, 1, out error) is not var (second, other))
        {
            return error;
        }

        return letter != '\0' && other != '\0' && letter != other
            ? Error(FormulaError.Number)
            : ComplexText.Write(map(first, second), letter == '\0' ? other : letter);
    }

    static FormulaValue Power(FunctionArguments args)
    {
        if (ComplexText.Read(args, 0, out var error) is not var (value, letter))
        {
            return error;
        }

        var power = Strict(args, 1);
        if (power.IsError)
        {
            return power;
        }

        if (value == Complex.Zero)
        {
            return power.Number > 0 ? ComplexText.Write(value, letter) : Error(FormulaError.Number);
        }

        return ComplexText.Write(Complex.FromPolarCoordinates(Math.Pow(Complex.Abs(value), power.Number), value.Phase * power.Number), letter);
    }

    static FormulaValue OfMany(FunctionArguments args, Func<Complex, Complex, Complex> map)
    {
        Complex? result = null;
        var known = '\0';
        for (var index = 0; index < args.Count; index++)
        {
            if (args.IsMissing(index))
            {
                continue;
            }

            foreach (var value in args.Array(index))
            {
                if (ComplexText.Read(value, out var error) is not var (number, letter))
                {
                    return error;
                }

                if (letter != '\0')
                {
                    if (known != '\0' &&
                        known != letter)
                    {
                        return Error(FormulaError.Value);
                    }

                    known = letter;
                }

                result = result is { } sum ? map(sum, number) : number;
            }
        }

        return ComplexText.Write(result ?? Complex.Zero, known);
    }
}
