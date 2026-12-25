using System.Numerics;

// COMBIN, GCD, ROMAN, BITAND and the like: what is worked out of whole numbers.
static partial class FormulaFunctions
{
    static void RegisterCounting(Action<FormulaFunction> add)
    {
        add(Several("COMBIN", 2, _ => Combinations(Math.Truncate(_[0]), Math.Truncate(_[1]))));
        add(Several("COMBINA", 2, _ => CombinationsWithRepeats(Math.Truncate(_[0]), Math.Truncate(_[1]))));
        add(Several("PERMUT", 2, _ => Permutations(Math.Truncate(_[0]), Math.Truncate(_[1]))));
        add(Several("PERMUTATIONA", 2, _ => PermutationsWithRepeats(Math.Truncate(_[0]), Math.Truncate(_[1]))));
        add(Several("FACTDOUBLE", 1, _ => DoubleFactorial(Math.Truncate(_[0]))));
        add(Filled(Placed(new("MULTINOMIAL", 1, 255, Multinomial))));
        add(Filled(Placed(new("GCD", 1, 255, _ => Divisor(_, false)))));
        add(Filled(Placed(new("LCM", 1, 255, _ => Divisor(_, true)))));
        add(Filled(Placed(new("SERIESSUM", 4, 4, SeriesSum))));
        add(SeveralOf("CEILING.PRECISE", 1, _ => Number(Stepped(_[0], Math.Abs(_[1]), true)), 1));
        add(SeveralOf("ISO.CEILING", 1, _ => Number(Stepped(_[0], Math.Abs(_[1]), true)), 1));
        add(SeveralOf("FLOOR.PRECISE", 1, _ => Number(Stepped(_[0], Math.Abs(_[1]), false)), 1));
        add(SeveralOf("ECMA.CEILING", 2, _ => _[0] > 0 && _[1] < 0 ? Error(FormulaError.Number) : Number(-Stepped(-_[0] * Math.Sign(_[1]), Math.Abs(_[1]), false) * Math.Sign(_[1]))));
        add(Placed(new("ARABIC", 1, 1, Arabic)));
        add(Placed(new("ROMAN", 1, 2, Roman)));
        add(SeveralOf("BASE", 2, _ => InBase(Math.Truncate(_[0]), (int) Math.Clamp(_[1], -1, 99), Math.Truncate(_[2])), 0));
        add(Placed(new("DECIMAL", 2, 2, FromBase)));
        add(SeveralOf("BITAND", 2, _ => Bits(_, (first, second) => first & second)));
        add(SeveralOf("BITOR", 2, _ => Bits(_, (first, second) => first | second)));
        add(SeveralOf("BITXOR", 2, _ => Bits(_, (first, second) => first ^ second)));
        add(SeveralOf("BITLSHIFT", 2, _ => Shifted(_[0], Math.Truncate(_[1]))));
        add(SeveralOf("BITRSHIFT", 2, _ => Shifted(_[0], -Math.Truncate(_[1]))));
        add(Placed(new("SUMX2MY2", 2, 2, _ => Pairs(_, (first, second) => first * first - second * second))));
        add(Placed(new("SUMX2PY2", 2, 2, _ => Pairs(_, (first, second) => first * first + second * second))));
        add(Placed(new("SUMXMY2", 2, 2, _ => Pairs(_, (first, second) => (first - second) * (first - second)))));
    }

    /// <summary>In how many ways so many can be picked of a number.</summary>
    static double Combinations(double of, double picked)
    {
        if (of < 0 ||
            picked < 0 ||
            picked > of ||
            of >= int.MaxValue)
        {
            return double.NaN;
        }

        picked = Math.Min(picked, of - picked);
        var result = 1d;
        for (var i = 1; i <= picked; i++)
        {
            result = result * (of - picked + i) / i;
            if (double.IsInfinity(result))
            {
                break;
            }
        }

        return result < 1e15 ? Math.Round(result) : result;
    }

    static double CombinationsWithRepeats(double of, double picked)
    {
        if (of < 0 ||
            picked < 0 ||
            (of == 0 && picked > 0))
        {
            return double.NaN;
        }

        return picked == 0 ? 1 : Combinations(of + picked - 1, picked);
    }

    static double Permutations(double of, double picked)
    {
        if (of < 0 ||
            picked < 0 ||
            picked > of)
        {
            return double.NaN;
        }

        var result = 1d;
        for (var i = 0; i < picked && !double.IsInfinity(result); i++)
        {
            result *= of - i;
        }

        return result;
    }

    static double PermutationsWithRepeats(double of, double picked) =>
        of < 0 || picked < 0 ? double.NaN : Math.Pow(of, picked);

    static double DoubleFactorial(double value)
    {
        if (value < -1)
        {
            return double.NaN;
        }

        var result = 1d;
        for (; value > 1 && !double.IsInfinity(result); value -= 2)
        {
            result *= value;
        }

        return result;
    }

    // Every number of the arguments of one of the ToolPak's functions, which take nothing else: null where there is an
    // error, or something that is no number.
    static List<double>? Strictly(FunctionArguments args, int first, out FormulaValue error)
    {
        error = Error(FormulaError.Value);
        var numbers = new List<double>();
        for (var index = first; index < args.Count; index++)
        {
            if (args.IsMissing(index))
            {
                continue;
            }

            foreach (var value in args.Array(index))
            {
                if (value.IsBlank)
                {
                    continue;
                }

                var number = value.IsBoolean ? Error(FormulaError.Value) : FormulaCoercion.ToNumber(value, args.DateSystem);
                if (number.IsError)
                {
                    error = number;
                    return null;
                }

                numbers.Add(number.Number);
            }
        }

        return numbers;
    }

    static FormulaValue Multinomial(FunctionArguments args)
    {
        if (Strictly(args, 0, out var error) is not { } numbers)
        {
            return error;
        }

        var total = 0d;
        var result = 1d;
        foreach (var number in numbers)
        {
            var whole = Math.Truncate(number);
            if (whole < 0)
            {
                return Error(FormulaError.Number);
            }

            total += whole;
            result *= Combinations(total, whole);
        }

        // Excel has the factorial of them all, and goes no further than there is one.
        return Number(total > 170 ? double.NaN : result);
    }

    static FormulaValue Divisor(FunctionArguments args, bool multiple)
    {
        if (Strictly(args, 0, out var error) is not { } numbers)
        {
            return error;
        }

        if (numbers.Count == 0)
        {
            return Error(FormulaError.Value);
        }

        var result = multiple ? 1d : 0;
        foreach (var number in numbers)
        {
            var whole = Math.Truncate(number);
            if (whole is < 0 or >= 9007199254740992)
            {
                return Error(FormulaError.Number);
            }

            if (!multiple)
            {
                result = CommonDivisor(result, whole);
                continue;
            }

            result = whole == 0 || result == 0 ? 0 : result / CommonDivisor(result, whole) * whole;
            if (result >= 9007199254740992)
            {
                return Error(FormulaError.Number);
            }
        }

        return Number(result);
    }

    static double CommonDivisor(double first, double second)
    {
        while (second != 0)
        {
            (first, second) = (second, first % second);
        }

        return first;
    }

    static FormulaValue SeriesSum(FunctionArguments args)
    {
        Span<double> numbers = stackalloc double[3];
        for (var index = 0; index < 3; index++)
        {
            var number = Strict(args, index);
            if (number.IsError)
            {
                return number;
            }

            numbers[index] = number.Number;
        }

        var power = numbers[1];
        var total = 0d;
        foreach (var value in args.Array(3))
        {
            var factor = value.IsBoolean || value.IsText ? Error(FormulaError.Value) : FormulaCoercion.ToNumber(value, args.DateSystem);
            if (factor.IsError)
            {
                return factor;
            }

            // A root of a number below 0 counts as nothing.
            var raised = numbers[0] < 0 && power != Math.Floor(power) ? Number(0) : FormulaPower.Raise(numbers[0], power);
            if (raised.IsError ||
                (numbers[0] == 0 && power <= 0))
            {
                return Error(FormulaError.Number);
            }

            total += factor.Number * raised.Number;
            power += numbers[2];
        }

        return Number(total);
    }

    // The multiple of a step at a number, or the next one up or down.
    static double Stepped(double value, double step, bool up)
    {
        if (step == 0 ||
            value == 0)
        {
            return 0;
        }

        var steps = value / step;
        var nearest = Math.Round(steps);
        if (Math.Abs(steps - nearest) > Math.Abs(steps) * 1e-15)
        {
            nearest = up ? Math.Ceiling(steps) : Math.Floor(steps);
        }

        return nearest * step;
    }

    static FormulaValue Bits(double[] numbers, Func<long, long, long> map)
    {
        foreach (var number in numbers)
        {
            if (!IsBits(number))
            {
                return Error(FormulaError.Number);
            }
        }

        return Number(map((long) numbers[0], (long) numbers[1]));
    }

    // Excel's bits are those of a whole number below 2^48.
    static bool IsBits(double number) =>
        number is >= 0 and < 281474976710656 &&
        number == Math.Truncate(number);

    static FormulaValue Shifted(double number, double by)
    {
        if (!IsBits(number) ||
            Math.Abs(by) > 53)
        {
            return Error(FormulaError.Number);
        }

        var shifted = Math.Truncate(number * Math.Pow(2, by));
        return by == 53 ? Number(0) : Number(shifted >= 281474976710656 ? double.NaN : shifted);
    }

    // The sum of what is made of each two numbers that stand in the same place.
    static FormulaValue Pairs(FunctionArguments args, Func<double, double, double> map)
    {
        if (Paired(args, 0, 1, out var error) is not var (first, second))
        {
            return error;
        }

        if (first.Count == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        var total = 0d;
        for (var index = 0; index < first.Count; index++)
        {
            total += map(first[index], second[index]);
        }

        return Number(total);
    }

    /// <summary>
    /// The numbers of two arguments, those that stand in the same place as something else left out. Null where they are
    /// not as many or there is an error.
    /// </summary>
    static (List<double> First, List<double> Second)? Paired(FunctionArguments args, int one, int other, out FormulaValue error)
    {
        var left = args.Array(one);
        var right = args.Array(other);
        error = Error(FormulaError.NotAvailable);
        var first = new List<double>();
        var second = new List<double>();
        if (left.Length != right.Length)
        {
            foreach (var value in left)
            {
                if (value.IsError)
                {
                    error = value;
                    return null;
                }
            }

            return null;
        }

        using var others = Flat(right).GetEnumerator();
        foreach (var value in left)
        {
            others.MoveNext();
            if (value.IsError ||
                others.Current.IsError)
            {
                error = value.IsError ? value : others.Current;
                return null;
            }

            if (value.IsNumber &&
                others.Current.IsNumber)
            {
                first.Add(value.Number);
                second.Add(others.Current.Number);
            }
        }

        return (first, second);
    }

    static IEnumerable<FormulaValue> Flat(FormulaValue[,] values)
    {
        foreach (var value in values)
        {
            yield return value;
        }
    }

    const string romans = "MDCLXVI";
    static readonly int[] romanValues = [1000, 500, 100, 50, 10, 5, 1];

    // A letter before one that is worth more is taken off, and any other added.
    static FormulaValue Arabic(FunctionArguments args)
    {
        var text = args.Scalar(0);
        if (text.IsError ||
            text.IsBlank)
        {
            return text.IsError ? text : Number(0);
        }

        var letters = text.IsText ? text.Text.Trim(' ') : "?";
        if (letters.Length > 255)
        {
            return Error(FormulaError.Value);
        }

        var isNegative = letters.StartsWith('-');
        if (letters == "-")
        {
            return Error(FormulaError.Number);
        }

        var total = 0;
        var most = 0;
        for (var index = letters.Length - 1; index >= (isNegative ? 1 : 0); index--)
        {
            var place = romans.IndexOf(char.ToUpperInvariant(letters[index]));
            if (place < 0)
            {
                return Error(FormulaError.Value);
            }

            var worth = romanValues[place];
            total += worth < most ? -worth : worth;
            most = Math.Max(most, worth);
        }

        return Number(isNegative ? -total : total);
    }

    static FormulaValue Roman(FunctionArguments args)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        var steps = 0;
        if (!args.IsMissing(1))
        {
            var form = args.Scalar(1);
            var given = FormulaCoercion.ToNumber(form, args.DateSystem);
            if (given.IsError)
            {
                return given;
            }

            // TRUE is the classic one, and FALSE the shortest there is.
            steps = form.IsBoolean ? form.Boolean ? 0 : 4 : (int) Math.Clamp(Math.Truncate(given.Number), -1, 5);
        }

        if (number.Number is <= -1 or >= 4000 ||
            steps is < 0 or > 4)
        {
            return Error(FormulaError.Value);
        }

        return FormulaValue.FromText(Roman((int) number.Number, steps));
    }

    // The more steps, the further down a letter that is taken off can be from the one it is taken off.
    static string Roman(int value, int most)
    {
        var builder = new StringBuilder();
        for (var tens = 0; tens < romans.Length; tens += 2)
        {
            var digit = value / romanValues[tens];
            if (digit % 5 != 4)
            {
                if (digit > 4)
                {
                    builder.Append(romans[tens - 1]);
                }

                builder.Append(romans[tens], digit % 5);
                value %= romanValues[tens];
                continue;
            }

            var from = digit == 4 ? tens - 1 : tens - 2;
            var less = tens;
            for (var step = 0; step < most && less < romans.Length - 1 && romanValues[from] - romanValues[less + 1] <= value; step++)
            {
                less++;
            }

            builder.Append(romans[less]).Append(romans[from]);
            value += romanValues[less] - romanValues[from];
        }

        return builder.ToString();
    }

    const string digitsOfBases = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";

    static FormulaValue InBase(double number, int radix, double least)
    {
        if (number is < 0 or >= 9007199254740992 ||
            radix is < 2 or > 36 ||
            least is < 0 or > 255)
        {
            return Error(FormulaError.Number);
        }

        var builder = new StringBuilder();
        for (var rest = (long) number; rest > 0; rest /= radix)
        {
            builder.Insert(0, digitsOfBases[(int) (rest % radix)]);
        }

        return FormulaValue.FromText(builder.ToString().PadLeft(Math.Max(1, (int) least), '0'));
    }

    static FormulaValue FromBase(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        var radix = args.Number(1);
        if (radix.IsError)
        {
            return radix;
        }

        var written = text.Text;
        if (written.Length > 255)
        {
            return Error(FormulaError.Value);
        }

        // As a program has it: 0xFF, FFh, 101b.
        var digits = written.AsSpan();
        var from = (int) Math.Clamp(radix.Number, 0, 99);
        if (from == 16)
        {
            digits = digits.StartsWith("0x", StringComparison.OrdinalIgnoreCase) ? digits[2..] : digits.StartsWith("x", StringComparison.OrdinalIgnoreCase) ? digits[1..] : digits;
            digits = digits.EndsWith("h", StringComparison.OrdinalIgnoreCase) ? digits[..^1] : digits;
        }
        else if (from == 2)
        {
            digits = digits.EndsWith("b", StringComparison.OrdinalIgnoreCase) ? digits[..^1] : digits;
        }

        var result = 0d;
        foreach (var digit in digits)
        {
            var value = digitsOfBases.IndexOf(char.ToUpperInvariant(digit));
            if (value < 0 ||
                value >= from)
            {
                return Error(FormulaError.Number);
            }

            result = result * from + value;
        }

        return from is < 2 or > 36 ? Error(FormulaError.Number) : Number(result);
    }
}
