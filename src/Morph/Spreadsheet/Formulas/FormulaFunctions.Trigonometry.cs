// SIN, ATAN2, COTH and the rest, and what is worked out of numbers alone as they are.
static partial class FormulaFunctions
{
    static void RegisterTrigonometry(Action<FormulaFunction> add)
    {
        var each = Each(add);
        each(OfNumber("SIN", _ => Turned(_, FormulaAngles.Sin)));
        each(OfNumber("COS", _ => Turned(_, FormulaAngles.Cos)));
        each(OfNumber("TAN", _ => Turned(_, FormulaAngles.Tan)));
        each(OfOne("COT", _ => Over(1, Turned(_, FormulaAngles.Tan))));
        each(OfOne("SEC", _ => Over(1, Turned(_, FormulaAngles.Cos))));
        each(OfOne("CSC", _ => Over(1, Turned(_, FormulaAngles.Sin))));
        each(OfNumber("SINH", _ => Raised(_, Math.Sinh)));
        each(OfNumber("COSH", _ => Raised(_, Math.Cosh)));
        each(OfNumber("TANH", Math.Tanh));
        each(OfOne("COTH", _ => Over(1, Math.Tanh(_))));
        each(OfOne("SECH", _ => Number(Math.Abs(_) > 710 ? 0 : 1 / Math.Cosh(_))));
        each(OfOne("CSCH", _ => _ != 0 && Math.Abs(_) > 710 ? Number(0) : Over(1, Math.Sinh(_))));
        each(OfNumber("ASIN", Math.Asin));
        each(OfNumber("ACOS", Math.Acos));
        each(OfNumber("ATAN", Math.Atan));
        each(OfNumber("ACOT", _ => _ == 0 ? Math.PI / 2 : _ < 0 ? Math.PI + Math.Atan(1 / _) : Math.Atan(1 / _)));
        each(OfNumber("ASINH", _ => Squared(_, Math.Asinh)));
        each(OfNumber("ACOSH", _ => Squared(_, Math.Acosh)));
        each(OfNumber("ATANH", Math.Atanh));
        each(OfNumber("ACOTH", _ => Math.Abs(_) <= 1 ? double.NaN : Math.Atanh(1 / _)));
        each(OfNumbers("ATAN2", (x, y) => x == 0 && y == 0 ? Error(FormulaError.DivideByZero) : Number(Math.Atan2(y, x))));
        each(OfNumber("DEGREES", _ => _ * 180 / Math.PI));
        each(OfNumber("RADIANS", _ => _ * Math.PI / 180));
        add(Several("SQRTPI", 1, _ => Math.Sqrt(_[0] * Math.PI)));
        add(Several("ERF.PRECISE", 1, _ => SpecialFunctions.Erf(_[0])));
        add(Several("ERFC", 1, _ => SpecialFunctions.Erfc(_[0])));
        add(Several("ERFC.PRECISE", 1, _ => SpecialFunctions.Erfc(_[0])));
        add(Placed(new("ERF", 1, 2, Erf)));
    }

    // An angle that is worked out: none from 2^27 up, which Excel gives up on.
    static double Turned(double angle, Func<double, double> map) =>
        Math.Abs(angle) >= 134217728 ? double.NaN : map(angle);

    // Two that Excel works out of e to the number, and so not past where that has no number.
    static double Raised(double number, Func<double, double> map) =>
        double.IsInfinity(Math.Exp(Math.Abs(number))) ? double.NaN : map(number);

    // And two that it works out of its square.
    static double Squared(double number, Func<double, double> map) =>
        double.IsInfinity(number * number) ? double.NaN : map(number);

    static FormulaValue Over(double value, double by) =>
        by == 0 ? Error(FormulaError.DivideByZero) : Number(value / by);

    // A function of one number that can come to an error of its own.
    static FormulaFunction OfOne(string name, Func<double, FormulaValue> map) =>
        new(name, 1, 1, args =>
        {
            var number = args.Number(0);
            return number.IsError ? number : map(number.Number);
        });

    static FormulaValue Erf(FunctionArguments args)
    {
        var low = Strict(args, 0);
        if (low.IsError ||
            args.Count == 1)
        {
            return low.IsError ? low : Number(SpecialFunctions.Erf(low.Number));
        }

        var high = Strict(args, 1);
        if (high.IsError)
        {
            return high;
        }

        // Of two far from 0 on the same side the difference is that of what they leave of 1.
        return Number(
            low.Number > 0.5 && high.Number > 0.5 ? SpecialFunctions.Erfc(low.Number) - SpecialFunctions.Erfc(high.Number) :
            low.Number < -0.5 && high.Number < -0.5 ? SpecialFunctions.Erfc(-high.Number) - SpecialFunctions.Erfc(-low.Number) :
            SpecialFunctions.Erf(high.Number) - SpecialFunctions.Erf(low.Number));
    }

    /// <summary>
    /// A function that takes so many numbers at the <paramref name="least"/>, and others that are what is given for them
    /// where they are left out. What it comes to that is no number is <c>#NUM!</c>.
    /// </summary>
    static FormulaFunction Several(string name, int least, Func<double[], double> map, params double[] others) =>
        SeveralOf(name, least, _ => Number(map(_)), others);

    /// <summary>The same of one that can come to an error of its own.</summary>
    static FormulaFunction SeveralOf(string name, int least, Func<double[], FormulaValue> map, params double[] others) =>
        SeveralOf(name, least, (numbers, _) => map(numbers), others);

    /// <summary>The same of one that has to know which day a number is.</summary>
    static FormulaFunction SeveralOf(string name, int least, Func<double[], DateSystem, FormulaValue> map, params double[] others)
    {
        bool[]? strict = null;
        return Placed(new(name, least, least + others.Length, Invoke));

        FormulaValue Invoke(FunctionArguments args)
        {
            var numbers = new double[least + others.Length];
            strict ??= [.. numbers.Select((_, index) => ExcelFunction.Find(name)!.Place(index, index + 1) == ArgumentPlace.ValueOrRange)];
            for (var index = 0; index < numbers.Length; index++)
            {
                if (index < args.Count &&
                    args.IsMissing(index) &&
                    emptyPlaces.TryGetValue((name, index), out var known))
                {
                    numbers[index] = known;
                    continue;
                }

                if (index >= least &&
                    args.IsMissing(index))
                {
                    numbers[index] = others[index - least];
                    continue;
                }

                var number = index == logicalPlaces.GetValueOrDefault(name, -1) ? Told(args, index) : strict[index] ? Strict(args, index) : args.Number(index);
                if (number.IsError)
                {
                    return number;
                }

                numbers[index] = number.Number;
            }

            return map(numbers, args.DateSystem);
        }
    }

    // A number for one of the functions that came with Excel's Analysis ToolPak, which take no logical and want
    // something in every place.
    static FormulaValue Strict(FunctionArguments args, int index)
    {
        if (args.IsMissing(index))
        {
            return Error(FormulaError.NotAvailable);
        }

        var value = args.Scalar(index);
        return value.IsBoolean ? Error(FormulaError.Value) : FormulaCoercion.ToNumber(value, args.DateReading);
    }
}
