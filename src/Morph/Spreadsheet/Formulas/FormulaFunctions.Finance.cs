// PMT, IRR, DB and the rest of what is made of payments, interest and what things lose of their worth.
static partial class FormulaFunctions
{
    static void RegisterFinance(Action<FormulaFunction> add)
    {
        add(SeveralOf("PV", 3, _ => PresentValue(_[0], _[1], _[2], _[3], _[4] != 0), 0, 0));
        add(SeveralOf("FV", 3, _ => _[0] == -1 && _[1] < 0 ? Error(FormulaError.DivideByZero) : Number(FutureValue(_[0], _[1], _[2], _[3], _[4] != 0)), 0, 0));
        add(SeveralOf("PMT", 3, _ => Payment(_[0], _[1], _[2], _[3], _[4] != 0), 0, 0));
        add(SeveralOf("NPER", 3, _ => Periods(_[0], _[1], _[2], _[3], _[4] != 0), 0, 0));
        add(SeveralOf("RATE", 3, _ => Rate(_[0], _[1], _[2], _[3], _[4] != 0, _[5]), 0, 0, 0.1));
        add(SeveralOf("IPMT", 4, _ => InterestPaid(_[0], _[1], _[2], _[3], _[4], _[5] != 0), 0, 0));
        add(SeveralOf("PPMT", 4, PrincipalPaid, 0, 0));
        add(SeveralOf("CUMIPMT", 6, _ => Paid(_, true)));
        add(SeveralOf("CUMPRINC", 6, _ => Paid(_, false)));
        add(SeveralOf("ISPMT", 4, _ => _[2] == 0 ? Error(FormulaError.DivideByZero) : Number(_[3] * _[0] * (_[1] / _[2] - 1))));
        add(Several("EFFECT", 2, _ => _[0] <= 0 || _[1] < 1 ? double.NaN : FormulaPower.Of(1 + _[0] / Math.Truncate(_[1]), Math.Truncate(_[1])) - 1));
        add(Several("NOMINAL", 2, _ => _[0] <= 0 || _[1] < 1 ? double.NaN : Math.Truncate(_[1]) * (FormulaPower.Of(1 + _[0], 1 / Math.Truncate(_[1])) - 1)));
        add(Several("RRI", 3, _ => _[0] <= 0 ? double.NaN : _[1] == 0 && _[2] == 0 ? 0 : _[2] / _[1] < 0 ? double.NaN : FormulaPower.Of(_[2] / _[1], 1 / _[0]) - 1));
        add(Several("PDURATION", 3, _ => _[0] <= 0 || _[1] <= 0 || _[2] <= 0 ? double.NaN : (Math.Log(_[2]) - Math.Log(_[1])) / Math.Log(1 + _[0])));
        add(SeveralOf("DOLLARDE", 2, _ => Dollars(_[0], _[1], true)));
        add(SeveralOf("DOLLARFR", 2, _ => Dollars(_[0], _[1], false)));
        add(Filled(Placed(new("FVSCHEDULE", 2, 2, Schedule))));

        add(Placed(new("NPV", 2, 255, NetPresentValue)));
        add(Placed(new("IRR", 1, 2, InternalRate)));
        add(Placed(new("MIRR", 3, 3, ModifiedRate)));
        add(Filled(Placed(new("XNPV", 3, 3, DatedValue))));
        add(Filled(Placed(new("XIRR", 2, 3, DatedRate))));

        add(SeveralOf("SLN", 3, _ => _[2] == 0 ? Error(FormulaError.DivideByZero) : Number((_[0] - _[1]) / _[2])));
        add(Several("SYD", 4, _ => _[2] <= 0 || _[3] <= 0 || _[3] > _[2] || _[1] < 0 ? double.NaN : (_[0] - _[1]) * (_[2] - _[3] + 1) * 2 / (_[2] * (_[2] + 1))));
        add(Several("DB", 4, FixedDeclining, 12));
        add(Several("DDB", 4, _ => IsDeclining(_[0], _[1], _[2], _[4]) && _[4] > 0 && _[3] > 0 && _[3] <= _[2] ? Declining(_[0], _[1], _[2], _[3], _[4]) : double.NaN, 2));
        add(SeveralOf("VDB", 5, _ => _[2] == 0 ? Error(FormulaError.DivideByZero) : Number(VariableDeclining(_)), 2, 0));
    }

    // What one is worth after so many periods. Of nothing left, it is no number after none.
    static double Growth(double rate, double periods) =>
        rate == -1 && periods == 0 ? double.NaN : FormulaPower.Of(1 + rate, periods);

    static FormulaValue PresentValue(double rate, double periods, double payment, double future, bool isDue)
    {
        if (rate == 0)
        {
            return Number(-(future + payment * periods));
        }

        var growth = Growth(rate, periods);
        return double.IsInfinity(growth) ? Error(FormulaError.DivideByZero) : Over(-(future + payment * (isDue ? 1 + rate : 1) * (growth - 1) / rate), growth);
    }

    static double FutureValue(double rate, double periods, double payment, double present, bool isDue)
    {
        if (rate == 0)
        {
            return -(present + payment * periods);
        }

        var growth = Growth(rate, periods);
        return -(present * growth + payment * (isDue ? 1 + rate : 1) * (growth - 1) / rate);
    }

    static FormulaValue Payment(double rate, double periods, double present, double future, bool isDue)
    {
        if (periods == 0)
        {
            return Error(FormulaError.Number);
        }

        if (rate == 0)
        {
            return Number(-(present + future) / periods);
        }

        var growth = Growth(rate, periods);
        var divisor = (isDue ? 1 + rate : 1) * (growth - 1);
        return rate == -1 || divisor == 0 ? Error(FormulaError.Number) : Number(-(present * growth + future) * rate / divisor);
    }

    static FormulaValue Periods(double rate, double payment, double present, double future, bool isDue)
    {
        if (rate == 0)
        {
            return Over(-(present + future), payment);
        }

        var due = payment * (isDue ? 1 + rate : 1);
        return rate == -1 ? Error(FormulaError.Number) : Number(Math.Log((due - future * rate) / (due + present * rate)) / Math.Log(1 + rate));
    }

    static FormulaValue Rate(double periods, double payment, double present, double future, bool isDue, double guess)
    {
        if (periods <= 0)
        {
            return Error(FormulaError.Number);
        }

        return Secant(Off, guess, 1e-7, 1e-7);

        // With the digits kept where the rate is nearly nothing.
        double Off(double rate)
        {
            var growth = rate > -1 ? double.ExpM1(periods * double.LogP1(rate)) : Growth(rate, periods) - 1;
            return present * (growth + 1) + payment * (rate == 0 ? periods : (isDue ? 1 + rate : 1) * growth / rate) + future;
        }
    }

    // The rate at which something comes to nothing, from a guess on by the secant, as Excel goes about it: which of two
    // it comes to, or that it comes to none, is told by the way.
    static FormulaValue Secant(Func<double, double> at, double guess, double fine, double most, bool stays = false)
    {
        if (guess <= -1)
        {
            return Error(FormulaError.Value);
        }

        var (before, rate) = (guess, guess + 1e-5);
        var (offBefore, off) = (at(before), at(rate));
        for (var i = 0; i < 100 && off != offBefore; i++)
        {
            (before, rate) = (rate, rate - off * (rate - before) / (off - offBefore));
            if (stays &&
                rate <= -1)
            {
                rate = (before - 1) / 2;
            }

            (offBefore, off) = (off, at(rate));
            if (Math.Abs(rate - before) < fine &&
                Math.Abs(off) < most)
            {
                // Where all is lost is no answer, though there is nothing left there either.
                return rate < -1 + 1e-6 ? Error(FormulaError.Number) : Number(rate);
            }
        }

        return off == 0 && offBefore == 0 ? Number(rate) : Error(FormulaError.Number);
    }

    static FormulaValue InterestPaid(double rate, double period, double periods, double present, double future, bool isDue)
    {
        if (period < 1 ||
            period > periods)
        {
            return Error(FormulaError.Number);
        }

        var payment = Payment(rate, periods, present, future, isDue);
        if (payment.IsError)
        {
            return payment;
        }

        if (isDue &&
            period == 1)
        {
            return Number(0);
        }

        var owed = FutureValue(rate, isDue ? period - 2 : period - 1, payment.Number, present, isDue);
        return Number((isDue ? owed - payment.Number : owed) * rate);
    }

    static FormulaValue PrincipalPaid(double[] numbers)
    {
        var interest = InterestPaid(numbers[0], numbers[1], numbers[2], numbers[3], numbers[4], numbers[5] != 0);
        if (interest.IsError)
        {
            return interest;
        }

        return Number(Payment(numbers[0], numbers[2], numbers[3], numbers[4], numbers[5] != 0).Number - interest.Number);
    }

    // The interest, or what is paid off, from one period to another.
    static FormulaValue Paid(double[] numbers, bool isInterest)
    {
        var (rate, periods, present, first, last, when) = (numbers[0], numbers[1], numbers[2], Math.Ceiling(numbers[3]), Math.Truncate(numbers[4]), numbers[5]);
        if (rate <= 0 ||
            periods <= 0 ||
            present <= 0 ||
            first < 1 ||
            last < first ||
            last > periods ||
            when is not (0 or 1))
        {
            return Error(FormulaError.Number);
        }

        var isDue = when == 1;
        var payment = Payment(rate, periods, present, 0, isDue).Number;
        var sum = 0d;
        for (var period = first; period <= last; period++)
        {
            sum += InterestPaid(rate, period, periods, present, 0, isDue).Number;
        }

        return Number(isInterest ? sum : payment * (last - first + 1) - sum);
    }

    // A price in dollars and so many parts of one, written after the point, as a number, and back.
    static FormulaValue Dollars(double price, double parts, bool toDecimal)
    {
        parts = Math.Truncate(parts);
        if (parts <= 0)
        {
            return Error(parts < 0 ? FormulaError.Number : FormulaError.DivideByZero);
        }

        var whole = Math.Truncate(price);
        var scale = Math.Pow(10, Math.Ceiling(Math.Log10(parts)));
        return Number(whole + (toDecimal ? (price - whole) * scale / parts : (price - whole) * parts / scale));
    }

    static FormulaValue Schedule(FunctionArguments args)
    {
        var principal = Strict(args, 0);
        if (principal.IsError)
        {
            return principal;
        }

        var worth = principal.Number;
        foreach (var rate in args.Array(1))
        {
            if (!rate.IsNumber &&
                !rate.IsBlank)
            {
                return rate.IsError ? rate : Error(FormulaError.Value);
            }

            worth *= 1 + (rate.IsBlank ? 0 : rate.Number);
        }

        return Number(worth);
    }

    static FormulaValue NetPresentValue(FunctionArguments args)
    {
        var rate = args.Number(0);
        if (rate.IsError)
        {
            return rate;
        }

        var numbers = new List<double>();
        for (var index = 1; index < args.Count; index++)
        {
            if (Numbers(args, index, numbers) is { } error)
            {
                return Error(error);
            }
        }

        if (rate.Number == -1)
        {
            return Error(FormulaError.DivideByZero);
        }

        return Number(Discounted(numbers, rate.Number, 1));
    }

    static double Discounted(List<double> numbers, double rate, int first)
    {
        var sum = 0d;
        for (var i = 0; i < numbers.Count; i++)
        {
            sum += numbers[i] == 0 || i + first == 0 ? numbers[i] : numbers[i] / Growth(rate, i + first);
        }

        return sum;
    }

    static FormulaValue InternalRate(FunctionArguments args)
    {
        if (Listed(args, 0, out var error) is not { } numbers)
        {
            return error;
        }

        var guess = args.IsMissing(1) ? Number(0.1) : args.Number(1);
        if (guess.IsError)
        {
            return guess;
        }

        if (!numbers.Exists(_ => _ > 0) ||
            !numbers.Exists(_ => _ < 0))
        {
            return Error(FormulaError.Number);
        }

        var size = numbers.Max(Math.Abs);
        return Secant(_ => Discounted(numbers, _, 0), guess.Number, 1e-9, size * 1e-9, true);
    }

    // What is paid is borrowed at one rate, and what comes in lent out at another.
    static FormulaValue ModifiedRate(FunctionArguments args)
    {
        if (Listed(args, 0, out var error) is not { } numbers)
        {
            return error;
        }

        var paid = args.Number(1);
        var earned = args.Number(2);
        if (paid.IsError ||
            earned.IsError)
        {
            return paid.IsError ? paid : earned;
        }

        var gains = Discounted(numbers.ConvertAll(_ => Math.Max(_, 0)), earned.Number, 0);
        var losses = Discounted(numbers.ConvertAll(_ => Math.Min(_, 0)), paid.Number, 0);
        if (gains == 0 ||
            losses == 0 ||
            !double.IsFinite(gains) ||
            numbers.Count < 2)
        {
            return Error(FormulaError.DivideByZero);
        }

        var periods = numbers.Count - 1;
        return Number(FormulaPower.Of(-gains * Growth(earned.Number, periods) / losses, 1d / periods) - 1);
    }

    // The numbers of a function of dated payments, and how many years after the first each comes.
    static (List<double> Numbers, List<double> Years)? Dated(FunctionArguments args, int first, FormulaError other, out FormulaValue error)
    {
        if (Dates(first, out error) is not { } numbers ||
            Dates(first + 1, out error) is not { } dates)
        {
            return null;
        }

        error = Error(FormulaError.Number);
        if (numbers.Count != dates.Count ||
            dates.Exists(_ => _ < 0 || _ > ExcelSerials.MaxSerial(args.DateSystem)))
        {
            return null;
        }

        var days = dates.ConvertAll(Math.Truncate);
        return days.Exists(_ => _ < days[0]) ? null : (numbers, days.ConvertAll(_ => (_ - days[0]) / 365));

        List<double>? Dates(int index, out FormulaValue wrong)
        {
            var list = new List<double>();
            wrong = FormulaValue.Blank;
            foreach (var value in args.Array(index))
            {
                if (!value.IsNumber)
                {
                    wrong = value.IsError ? value : Error(value.IsBlank ? FormulaError.Value : other);
                    return null;
                }

                list.Add(value.Number);
            }

            return list;
        }
    }

    static double DatedSum(List<double> numbers, List<double> years, double rate)
    {
        var sum = 0d;
        for (var i = 0; i < numbers.Count; i++)
        {
            sum += numbers[i] / Growth(rate, years[i]);
        }

        return sum;
    }

    static FormulaValue DatedValue(FunctionArguments args)
    {
        var rate = Strict(args, 0);
        if (rate.IsError)
        {
            return rate;
        }

        if (Dated(args, 1, FormulaError.Number, out var error) is not var (numbers, years))
        {
            return error;
        }

        return rate.Number <= 0 ? Error(FormulaError.Number) : Number(DatedSum(numbers, years, rate.Number));
    }

    static FormulaValue DatedRate(FunctionArguments args)
    {
        if (Dated(args, 0, FormulaError.Value, out var error) is not var (numbers, years))
        {
            return error;
        }

        var guess = args.IsMissing(2) ? Number(0.1) : Strict(args, 2);
        if (guess.IsError)
        {
            return guess;
        }

        if (numbers.Count == 1)
        {
            return Error(FormulaError.NotAvailable);
        }

        if (guess.Number <= -1 ||
            !numbers.Exists(_ => _ > 0) ||
            !numbers.Exists(_ => _ < 0))
        {
            return Error(FormulaError.Number);
        }

        var rate = guess.Number;
        for (var i = 0; i < 100; i++)
        {
            var (sum, slope) = (0d, 0d);
            for (var place = 0; place < numbers.Count; place++)
            {
                var worth = numbers[place] / Growth(rate, years[place]);
                sum += worth;
                slope -= years[place] * worth / (1 + rate);
            }

            var next = rate - sum / slope;
            if (!double.IsFinite(next))
            {
                break;
            }

            // Not past where there is nothing left of what is paid.
            next = next <= -1 ? (rate - 1) / 2 : next;
            var apart = Math.Abs(next - rate);
            rate = next;
            if (apart < 1e-12)
            {
                return Number(rate);
            }
        }

        return Error(FormulaError.Number);
    }

    // At a rate of three decimals, the first and the last year by their months.
    static double FixedDeclining(double[] numbers)
    {
        var (cost, salvage, life, period, months) = (numbers[0], numbers[1], numbers[2], Math.Truncate(numbers[3]), Math.Truncate(numbers[4]));
        if (cost < 0 ||
            salvage < 0 ||
            life <= 0 ||
            period <= 0 ||
            months is < 1 or > 12 ||
            period > life + (months < 12 ? 1 : 0))
        {
            return double.NaN;
        }

        if (cost == 0)
        {
            return 0;
        }

        var rate = Math.Round(1 - FormulaPower.Of(salvage / cost, 1 / life), 3, MidpointRounding.AwayFromZero);
        var lost = cost * rate * months / 12;
        if (period == 1)
        {
            return lost;
        }

        var total = lost;
        for (var i = 2; i <= Math.Min(period, life); i++)
        {
            lost = (cost - total) * rate;
            total += lost;
        }

        return period > life ? (cost - total) * rate * (12 - months) / 12 : lost;
    }

    static bool IsDeclining(double cost, double salvage, double life, double factor) =>
        cost >= 0 && salvage >= 0 && life > 0 && factor >= 0;

    // What is lost in a period of what is left, down to what it is worth in the end.
    static double Declining(double cost, double salvage, double life, double period, double factor)
    {
        var rate = Math.Min(factor / life, 1);
        var before = rate == 1 ? period == 1 ? cost : 0 : cost * Growth(-rate, period - 1);
        var after = cost * Growth(-rate, period);
        return Math.Max(0, before - Math.Max(after, salvage));
    }

    // The same between two moments, and evenly once that loses more, unless it is asked not to.
    static double VariableDeclining(double[] numbers)
    {
        var (cost, salvage, life, first, last, factor, stays) = (numbers[0], numbers[1], numbers[2], numbers[3], numbers[4], numbers[5], numbers[6] != 0);
        if (!IsDeclining(cost, salvage, life, factor) ||
            first < 0 ||
            last < first ||
            last > life)
        {
            return double.NaN;
        }

        // Period by period, and first what the start is past a whole one where it may come to go evenly.
        var rate = Math.Min(factor / life, 1);
        var (left, sum, at) = (cost, 0d, 0d);
        var next = stays || first == Math.Floor(first) ? 1 : first - Math.Floor(first);
        var isEven = false;
        while (at < last)
        {
            var lost = Math.Min(left * rate, left - salvage);
            var even = (left - salvage) / (life - at);
            isEven |= !stays && even > lost && cost >= salvage;
            lost = isEven ? even : lost;
            if (next > first)
            {
                sum += lost * (Math.Min(next, last) - Math.Max(at, first));
            }

            left -= lost * (next - at);
            (at, next) = (next, next + 1);
        }

        return sum;
    }
}
