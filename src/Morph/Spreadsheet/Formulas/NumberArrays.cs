using System.Buffers;
using System.Numerics;

/// <summary>
/// Formula operators worked out over arrays of numbers, each number of one with the one beside it in the other or
/// with the only one there is. As many are done at once as the machine can: a SUMPRODUCT that has to go through its
/// rows in every formula, <c>SUMPRODUCT((A2:A9&lt;A2)*(A2-A2:A9)*C2:C9)</c>, takes about half the time for it.
/// </summary>
static class NumberArrays
{
    /// <summary>
    /// Adds, takes away, multiplies, divides or raises to a power. False when some result is not a number Excel
    /// could hold, or is an error there.
    /// </summary>
    public static bool Work(string op, ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result) =>
        op switch
        {
            "+" => Work<Addition>(left, right, result),
            "-" => Work<Subtraction>(left, right, result),
            "*" => Work<Multiplication>(left, right, result),
            "/" => Work<Division>(left, right, result),
            "^" when right.Length == 1 && right[0] == 2 => Work<Multiplication>(left, left, result),
            _ => Raise(left, right, result)
        };

    /// <summary>
    /// Puts no number where something has been divided by 0, or was no number before, in what <see cref="Work(string,
    /// ReadOnlySpan{double}, ReadOnlySpan{double}, Span{double})"/> has made; false where a result is none for any
    /// other reason.
    /// </summary>
    public static bool IsDivided(string op, ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result, out bool byZero)
    {
        byZero = false;
        for (var index = 0; index < result.Length; index++)
        {
            if (double.IsFinite(result[index]))
            {
                continue;
            }

            var by = right[right.Length == 1 ? 0 : index];
            if (!double.IsNaN(by) &&
                !double.IsNaN(left[left.Length == 1 ? 0 : index]))
            {
                if (op != "/" ||
                    by != 0)
                {
                    return false;
                }

                byZero = true;
            }

            result[index] = double.NaN;
        }

        return true;
    }

    /// <summary>
    /// How many numbers there are up to each of some limits and past the one before it, in the order the limits are
    /// given, and last how many are past them all. One that is given again has none. The limits are put in order.
    /// </summary>
    public static void Frequencies(ReadOnlySpan<double> numbers, Span<double> limits, Span<double> result)
    {
        var rented = ArrayPool<int>.Shared.Rent(limits.Length);
        var places = rented.AsSpan(0, limits.Length);
        var isInOrder = true;
        for (var index = 0; index < places.Length; index++)
        {
            places[index] = index;
            isInOrder &= index == 0 || limits[index - 1] < limits[index];
        }

        if (!isInOrder)
        {
            limits.Sort(places);
            for (var index = places.Length - 1; index > 0; index--)
            {
                // The first given of those that are the same counts for them all, and stands first among them.
                if (limits[index - 1] == limits[index])
                {
                    places[index - 1] = Math.Min(places[index - 1], places[index]);
                }
            }
        }

        result.Clear();
        foreach (var number in numbers)
        {
            var place = SortedNumbers.Below(limits, number);
            result[place < places.Length ? places[place] : places.Length]++;
        }

        ArrayPool<int>.Shared.Return(rented);
    }

    /// <summary>What a function makes of each two numbers; false where it makes something else of some.</summary>
    public static bool Work(Func<double, double, FormulaValue> map, ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result)
    {
        for (var index = 0; index < result.Length; index++)
        {
            var value = map(left[left.Length == 1 ? 0 : index], right[right.Length == 1 ? 0 : index]);
            if (!value.IsNumber)
            {
                return false;
            }

            result[index] = value.Number;
        }

        return true;
    }

    /// <summary>What a function makes of each number; false where it makes no number of one.</summary>
    public static bool Work(Func<double, double> map, ReadOnlySpan<double> numbers, Span<double> result)
    {
        var finite = true;
        for (var index = 0; index < result.Length; index++)
        {
            result[index] = map(numbers[index]);
            finite &= double.IsFinite(result[index]);
        }

        return finite;
    }

    /// <summary>Compares, for 1 where it holds and 0 where it does not.</summary>
    public static void Compare(string op, ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result)
    {
        switch (op)
        {
            case "=":
                Compare<Same>(op, left, right, result);
                break;
            case "<>":
                Compare<Different>(op, left, right, result);
                break;
            case "<":
                Compare<Less>(op, left, right, result);
                break;
            case ">":
                Compare<More>(op, left, right, result);
                break;
            case "<=":
                Compare<LessOrSame>(op, left, right, result);
                break;
            default:
                Compare<MoreOrSame>(op, left, right, result);
                break;
        }
    }

    /// <summary>Whether a comparison holds for two values in an order, as a number.</summary>
    public static double Holds(string op, int order)
    {
        var holds = op switch
        {
            "=" => order == 0,
            "<>" => order != 0,
            "<" => order < 0,
            ">" => order > 0,
            "<=" => order <= 0,
            _ => order >= 0
        };
        return holds ? 1 : 0;
    }

    static bool Work<TOperation>(ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result)
        where TOperation : struct, IOperation
    {
        // What a number less itself is not where it is no number.
        var nothing = Vector<double>.Zero;
        var together = Together(result.Length);
        for (var index = 0; index < together; index += Vector<double>.Count)
        {
            var numbers = TOperation.Work(At(left, index), At(right, index));
            nothing += numbers - numbers;
            numbers.CopyTo(result[index..]);
        }

        var finite = nothing == Vector<double>.Zero;
        for (var index = together; index < result.Length; index++)
        {
            var number = TOperation.Work(left[left.Length == 1 ? 0 : index], right[right.Length == 1 ? 0 : index]);
            finite &= double.IsFinite(number);
            result[index] = number;
        }

        return finite;
    }

    static bool Raise(ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result)
    {
        var finite = true;
        for (var index = 0; index < result.Length; index++)
        {
            var number = left[left.Length == 1 ? 0 : index];
            var power = right[right.Length == 1 ? 0 : index];

            // 0 to the power of 0 is an error in Excel, where it is 1 here.
            result[index] = number == 0 && power <= 0 ? double.NaN : FormulaPower.Of(number, power);
            finite &= double.IsFinite(result[index]);
        }

        return finite;
    }

    static void Compare<TComparison>(string op, ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result)
        where TComparison : struct, IComparison
    {
        var together = Together(result.Length);
        for (var index = 0; index < together; index += Vector<double>.Count)
        {
            var (first, second) = (At(left, index), At(right, index));

            // Two that are near and not the same might be the same to fifteen digits
            // (FormulaCoercion.CompareNumbers), and are few.
            var near = Vector.LessThanOrEqual(Vector.Abs(first - second), Vector.Max(Vector.Abs(first), Vector.Abs(second)) * 1e-14);
            if (Vector.AndNot(near, Vector.Equals(first, second)) != Vector<long>.Zero)
            {
                One(op, left, right, result, index, index + Vector<double>.Count);
                continue;
            }

            Vector.ConditionalSelect(TComparison.Holds(first, second), Vector<double>.One, Vector<double>.Zero).CopyTo(result[index..]);
        }

        One(op, left, right, result, together, result.Length);
    }

    // Compares one after the other.
    static void One(string op, ReadOnlySpan<double> left, ReadOnlySpan<double> right, Span<double> result, int from, int to)
    {
        for (var index = from; index < to; index++)
        {
            result[index] = Holds(op, FormulaCoercion.CompareNumbers(left[left.Length == 1 ? 0 : index], right[right.Length == 1 ? 0 : index]));
        }
    }

    // How many of so many numbers are worked out several at once: none where the machine does not, which takes
    // longer that way than one by one.
    static int Together(int count) =>
        Vector.IsHardwareAccelerated ? count - count % Vector<double>.Count : 0;

    static Vector<double> At(ReadOnlySpan<double> numbers, int index) =>
        numbers.Length == 1 ? new(numbers[0]) : new(numbers[index..]);

    interface IOperation
    {
        static abstract double Work(double left, double right);

        static abstract Vector<double> Work(Vector<double> left, Vector<double> right);
    }

    interface IComparison
    {
        static abstract Vector<long> Holds(Vector<double> left, Vector<double> right);
    }

    readonly struct Addition : IOperation
    {
        public static double Work(double left, double right) => left + right;

        public static Vector<double> Work(Vector<double> left, Vector<double> right) => left + right;
    }

    readonly struct Subtraction : IOperation
    {
        public static double Work(double left, double right) => left - right;

        public static Vector<double> Work(Vector<double> left, Vector<double> right) => left - right;
    }

    readonly struct Multiplication : IOperation
    {
        public static double Work(double left, double right) => left * right;

        public static Vector<double> Work(Vector<double> left, Vector<double> right) => left * right;
    }

    readonly struct Division : IOperation
    {
        public static double Work(double left, double right) => left / right;

        public static Vector<double> Work(Vector<double> left, Vector<double> right) => left / right;
    }

    readonly struct Same : IComparison
    {
        public static Vector<long> Holds(Vector<double> left, Vector<double> right) => Vector.Equals(left, right);
    }

    readonly struct Different : IComparison
    {
        public static Vector<long> Holds(Vector<double> left, Vector<double> right) => ~Vector.Equals(left, right);
    }

    readonly struct Less : IComparison
    {
        public static Vector<long> Holds(Vector<double> left, Vector<double> right) => Vector.LessThan(left, right);
    }

    readonly struct More : IComparison
    {
        public static Vector<long> Holds(Vector<double> left, Vector<double> right) => Vector.GreaterThan(left, right);
    }

    readonly struct LessOrSame : IComparison
    {
        public static Vector<long> Holds(Vector<double> left, Vector<double> right) => Vector.LessThanOrEqual(left, right);
    }

    readonly struct MoreOrSame : IComparison
    {
        public static Vector<long> Holds(Vector<double> left, Vector<double> right) => Vector.GreaterThanOrEqual(left, right);
    }
}
