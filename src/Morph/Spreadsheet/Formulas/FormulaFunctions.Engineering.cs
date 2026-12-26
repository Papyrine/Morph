// DEC2BIN and its like, DELTA, the Bessel functions and CONVERT.
static partial class FormulaFunctions
{
    static void RegisterEngineering(Action<FormulaFunction> add)
    {
        foreach (var (from, radix) in ((string, int)[]) [("BIN", 2), ("OCT", 8), ("HEX", 16), ("DEC", 10)])
        {
            foreach (var (to, other) in ((string, int)[]) [("BIN", 2), ("OCT", 8), ("HEX", 16), ("DEC", 10)])
            {
                if (from != to)
                {
                    add(Placed(new($"{from}2{to}", 1, other == 10 ? 1 : 2, _ => Converted(_, radix, other))));
                }
            }
        }

        add(Several("DELTA", 1, _ => _[0] == _[1] ? 1 : 0, 0));
        add(Several("GESTEP", 1, _ => _[0] >= _[1] ? 1 : 0, 0));
        add(Several("BESSELJ", 2, _ => Bessel(_, false, BesselFunctions.First)));
        add(Several("BESSELY", 2, _ => Bessel(_, true, BesselFunctions.Second)));
        add(Several("BESSELI", 2, _ => Bessel(_, false, BesselFunctions.ModifiedFirst)));
        add(Several("BESSELK", 2, _ => Bessel(_, true, BesselFunctions.ModifiedSecond)));
        add(Placed(new("CONVERT", 3, 3, Convert)));
    }

    // A number of ten digits in one base written in another; one with the first digit set is below 0.
    static FormulaValue Converted(FunctionArguments args, int from, int to)
    {
        if (args.IsMissing(0))
        {
            return Error(FormulaError.NotAvailable);
        }

        var given = args.Scalar(0);
        if (given.IsError ||
            given.IsBoolean)
        {
            return given.IsError ? given : Error(FormulaError.Value);
        }

        double number;
        if (from == 10)
        {
            var decimals = FormulaCoercion.ToNumber(given, args.DateReading);
            if (decimals.IsError)
            {
                return decimals;
            }

            number = Math.Truncate(decimals.Number);
        }
        else
        {
            var text = FormulaCoercion.ToText(given).Text;
            if (text.Length > 10)
            {
                return Error(FormulaError.Number);
            }

            number = 0;
            foreach (var digit in text)
            {
                var value = digitsOfBases.IndexOf(char.ToUpperInvariant(digit));
                if (value < 0 ||
                    value >= from)
                {
                    return Error(FormulaError.Number);
                }

                number = number * from + value;
            }

            var all = Math.Pow(from, 10);
            if (number >= all / 2)
            {
                number -= all;
            }
        }

        if (to == 10)
        {
            return Number(number);
        }

        var places = 0d;
        if (!args.IsMissing(1))
        {
            var asked = Strict(args, 1);
            if (asked.IsError)
            {
                return asked;
            }

            places = Math.Truncate(asked.Number);
            if (places is < 1 or > 10)
            {
                return Error(FormulaError.Number);
            }
        }

        var limit = Math.Pow(to, 10) / 2;
        if (number < -limit ||
            number >= limit)
        {
            return Error(FormulaError.Number);
        }

        if (number < 0)
        {
            return InBase(number + limit * 2, to, 0);
        }

        var written = InBase(number, to, places);
        return places > 0 && written.Text.Length > places ? Error(FormulaError.Number) : written;
    }

    static double Bessel(double[] numbers, bool aboveZero, Func<double, int, double> map)
    {
        var (value, order) = (numbers[0], Math.Truncate(numbers[1]));
        return order is < 0 or > 100000 ||
               (aboveZero && value <= 0)
            ? double.NaN
            : map(value, (int) order);
    }

    static FormulaValue Convert(FunctionArguments args)
    {
        var number = Strict(args, 0);
        if (number.IsError)
        {
            return number;
        }

        var from = args.Text(1);
        var to = args.Text(2);
        if (from.IsError ||
            to.IsError)
        {
            return from.IsError ? from : to;
        }

        return MeasurementUnits.Convert(number.Number, from.Text, to.Text) is { } converted
            ? Number(converted)
            : Error(FormulaError.NotAvailable);
    }
}
