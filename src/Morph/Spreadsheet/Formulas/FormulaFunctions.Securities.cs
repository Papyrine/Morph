// PRICE, YIELD, COUPNUM, AMORLINC and the rest of what is made of bonds and bills and the days between their dates.
static partial class FormulaFunctions
{
    // What a function of a bond is given: its dates in the order they are asked for, its numbers in the places they stand,
    // how many times a year it pays and how days are counted.
    readonly record struct Bond(DateTime[] Dates, double[] Numbers, int Frequency, int Basis, DateSystem System)
    {
        public Coupons Coupons => new(Dates[1], Frequency, Basis);

        /// <summary>How much of a year there is from one of the dates to another.</summary>
        public double Years(int from, int to) =>
            DayCount.Years(Dates[from], Dates[to], Basis);

        /// <summary>The same with a year as long as it is from the third date, when it was issued, to the first.</summary>
        public double YearsAsHeld(int from, int to) =>
            DayCount.Days(Dates[from], Dates[to], Basis) / DayCount.Year(Dates[2], Dates[0], Basis);

        public FormulaValue Serial(DateTime date) =>
            Number(FormulaCoercion.ToSerial(date, System));
    }

    // What a place stands for that is there and left empty, where that is not what it does when it is not there at all.
    static readonly Dictionary<(string Name, int Index), double> emptyPlaces = new()
    {
        [("DB", 4)] = 0,
        [("DDB", 4)] = 0,
        [("VDB", 5)] = 0,
        [("RATE", 5)] = 0,
        [("ACCRINTM", 3)] = 1000,
        [("ACCRINT", 4)] = 1000
    };

    static void RegisterSecurities(Action<FormulaFunction> add)
    {
        OfCoupons("COUPPCD", _ => _.Serial(_.Coupons.At(_.Coupons.Before(_.Dates[0]))));
        OfCoupons("COUPNCD", _ => _.Serial(_.Coupons.At(_.Coupons.Before(_.Dates[0]) + 1)));
        OfCoupons("COUPNUM", _ => Number(-_.Coupons.Before(_.Dates[0])));
        OfCoupons("COUPDAYBS", _ => Number(Spent(_)));
        OfCoupons("COUPDAYS", _ => Number(_.Coupons.Length(_.Coupons.Before(_.Dates[0]))));
        OfCoupons("COUPDAYSNC", _ => Number(ToGo(_)));

        Of("PRICE", 6, 2, 5, _ => IsBond(_, 2, 3, 4) ? Number(Price(_, _.Numbers[2], _.Numbers[3], _.Numbers[4])) : Error(FormulaError.Number));
        Of("YIELD", 6, 2, 5, _ => IsBond(_, 2, 3, 4) && _.Numbers[3] > 0 ? Yield(_) : Error(FormulaError.Number));
        Of("DURATION", 5, 2, 4, _ => IsBond(_, 2, 3, 3) ? Number(Duration(_)) : Error(FormulaError.Number));
        Of("MDURATION", 5, 2, 4, _ => IsBond(_, 2, 3, 3) ? Number(Duration(_) / (1 + _.Numbers[3] / _.Frequency)) : Error(FormulaError.Number));
        Of("ODDFPRICE", 8, 4, 7, _ => IsOddFirst(_) ? Number(OddFirstPrice(_, _.Numbers[5])) : Error(FormulaError.Number));
        Of("ODDFYIELD", 8, 4, 7, _ => IsOddFirst(_) && _.Numbers[5] > 0 ? Sought(_.Numbers[4], _.Numbers[5], rate => OddFirstPrice(_, rate)) : Error(FormulaError.Number));
        Of("ODDLPRICE", 7, 3, 6, _ => IsOddLast(_) ? Number(OddLastPrice(_)) : Error(FormulaError.Number));
        Of("ODDLYIELD", 7, 3, 6, _ => IsOddLast(_) && _.Numbers[4] > 0 ? Number(OddLastYield(_)) : Error(FormulaError.Number));

        Of("DISC", 4, 2, -1, _ => IsSold(_) ? Number((1 - _.Numbers[2] / _.Numbers[3]) / _.Years(0, 1)) : Error(FormulaError.Number));
        Of("INTRATE", 4, 2, -1, _ => IsSold(_) ? Number((_.Numbers[3] / _.Numbers[2] - 1) / _.Years(0, 1)) : Error(FormulaError.Number));
        Of("RECEIVED", 4, 2, -1, _ => IsSold(_) && 1 - _.Numbers[3] * _.Years(0, 1) is var part and > 0 ? Number(_.Numbers[2] / part) : Error(FormulaError.Number));
        Of("PRICEDISC", 4, 2, -1, _ => IsSold(_) ? Number(_.Numbers[3] * (1 - _.Numbers[2] * _.Years(0, 1))) : Error(FormulaError.Number));
        Of("YIELDDISC", 4, 2, -1, _ => IsSold(_) ? Number((_.Numbers[3] / _.Numbers[2] - 1) / _.Years(0, 1)) : Error(FormulaError.Number));
        Of("PRICEMAT", 5, 3, -1, _ => _.Dates[0] < _.Dates[1] && _.Dates[2] <= _.Dates[0] && _.Numbers[3] >= 0 && _.Numbers[4] >= 0
            ? Number((100 + _.YearsAsHeld(2, 1) * _.Numbers[3] * 100) / (1 + _.YearsAsHeld(0, 1) * _.Numbers[4]) - _.YearsAsHeld(2, 0) * _.Numbers[3] * 100)
            : Error(FormulaError.Number));
        Of("YIELDMAT", 5, 3, -1, _ => _.Dates[0] < _.Dates[1] && _.Dates[2] <= _.Dates[0] && _.Numbers[3] >= 0 && _.Numbers[4] > 0
            ? Number(((1 + _.YearsAsHeld(2, 1) * _.Numbers[3]) / (_.Numbers[4] / 100 + _.YearsAsHeld(2, 0) * _.Numbers[3]) - 1) / _.YearsAsHeld(0, 1))
            : Error(FormulaError.Number));
        Of("ACCRINTM", 4, 2, -1, _ => _.Dates[0] <= _.Dates[1] && _.Numbers[2] > 0 && _.Numbers[3] > 0 ? Number(_.Numbers[2] * _.Numbers[3] * _.Years(0, 1)) : Error(FormulaError.Number));
        Of("ACCRINT", 6, 3, 5, Accrued, 1);

        Of("TBILLPRICE", 3, 2, -2, _ => Bill(_) is { } days && _.Numbers[2] > 0 && _.Numbers[2] * days < 360 ? Number(100 * (1 - _.Numbers[2] * days / 360)) : Error(FormulaError.Number));
        Of("TBILLYIELD", 3, 2, -2, _ => Bill(_) is { } days && _.Numbers[2] > 0 ? Number((100 - _.Numbers[2]) / _.Numbers[2] * 360 / days) : Error(FormulaError.Number));
        Of("TBILLEQ", 3, 2, -2, _ => Bill(_) is { } days && _.Numbers[2] > 0 && _.Numbers[2] * days < 360 ? BillYield(_.Numbers[2], days) : Error(FormulaError.Number));

        add(SeveralOf("AMORLINC", 6, (_, system) => Amortised(_, system, EvenlyAmortised), 0));
        add(SeveralOf("AMORDEGRC", 6, (_, system) => Amortised(_, system, FastAmortised), 0));

        void OfCoupons(string name, Func<Bond, FormulaValue> map) =>
            Of(name, 3, 2, 2, _ => _.Dates[0] < _.Dates[1] ? map(_) : Error(FormulaError.Number));

        // A function whose first places are dates and whose last, but for some, say how often a year and how days are
        // counted. Without the first of those its place is below 0, and at -2 without the other.
        void Of(string name, int least, int dates, int frequency, Func<Bond, FormulaValue> map, params double[] others) =>
            add(SeveralOf(
                name,
                least,
                (numbers, system) =>
                {
                    var days = new DateTime[dates];
                    for (var i = 0; i < dates; i++)
                    {
                        if (OfSerial(numbers[i], system) is not { } day)
                        {
                            return Error(FormulaError.Number);
                        }

                        days[i] = day;
                    }

                    var times = frequency < 0 ? 1 : Math.Truncate(numbers[frequency]);
                    var basis = frequency == -2 ? 2 : Math.Truncate(numbers[least]);
                    if (times is not (1 or 2 or 4) ||
                        basis is < 0 or > 4)
                    {
                        return Error(FormulaError.Number);
                    }

                    return map(new(days, numbers, (int) times, (int) basis, system));
                },
                frequency == -2 ? [] : [0, .. others]));
    }

    // The day of a serial, or null where there is none.
    static DateTime? OfSerial(double serial, DateSystem system) =>
        serial < 0 || serial >= ExcelSerials.MaxSerial(system) + 1 ? null : FormulaCoercion.FromSerial(Math.Truncate(serial), system);

    static bool IsBond(Bond bond, int rate, int yield, int redemption) =>
        bond.Dates[0] < bond.Dates[1] && bond.Numbers[rate] >= 0 && bond.Numbers[yield] >= 0 && (redemption == yield || bond.Numbers[redemption] > 0);

    static bool IsSold(Bond bond) =>
        bond.Dates[0] < bond.Dates[1] && bond.Numbers[2] > 0 && bond.Numbers[3] > 0;

    // The days since the last payment.
    static double Spent(Bond bond) =>
        DayCount.Days(bond.Coupons.At(bond.Coupons.Before(bond.Dates[0])), bond.Dates[0], bond.Basis);

    // The days to the next one.
    static double ToGo(Bond bond)
    {
        var next = bond.Coupons.At(bond.Coupons.Before(bond.Dates[0]) + 1);
        return bond.Basis == 0
            ? 360d / bond.Frequency - Spent(bond)
            : DayCount.Days(bond.Dates[0], next, bond.Basis);
    }

    static double Price(Bond bond, double rate, double yield, double redemption)
    {
        var count = -bond.Coupons.Before(bond.Dates[0]);
        var length = bond.Coupons.Length(-count);
        var spent = Spent(bond) / length;
        var next = 1 - spent;
        var coupon = 100 * rate / bond.Frequency;
        var step = 1 + yield / bond.Frequency;
        if (count == 1)
        {
            return (redemption + coupon) / (1 + next * yield / bond.Frequency) - coupon * spent;
        }

        var sum = redemption / Math.Pow(step, count - 1 + next);
        for (var i = 0; i < count; i++)
        {
            sum += coupon / Math.Pow(step, i + next);
        }

        return sum - coupon * spent;
    }

    static FormulaValue Yield(Bond bond)
    {
        var (rate, price, redemption) = (bond.Numbers[2], bond.Numbers[3], bond.Numbers[4]);
        if (bond.Coupons.Before(bond.Dates[0]) == -1)
        {
            // Its last payment by the days there are, where they are not of 30 to the month.
            bond = bond.Basis is 2 or 3 ? bond with {Basis = 1} : bond;
            var spent = Spent(bond) / bond.Coupons.Length(-1);
            var coupon = rate / bond.Frequency;
            var paid = price / 100 + spent * coupon;
            return Number((redemption / 100 + coupon - paid) / paid * bond.Frequency / (1 - spent));
        }

        return Sought(rate, price, _ => Price(bond, rate, _, redemption));
    }

    // The yield at which a bond has a price, which goes down as the yield goes up.
    static FormulaValue Sought(double guess, double price, Func<double, double> at)
    {
        var (low, high) = (-0.99, Math.Max(guess, 0.05));
        while (at(high) > price)
        {
            (low, high) = (high, high * 2);
            if (high > 1e6)
            {
                return Error(FormulaError.Number);
            }
        }

        // Ridders' way, which stays between the two and takes few steps.
        var (above, below) = (at(low) - price, at(high) - price);
        var found = high;
        for (var i = 0; i < 100 && below != 0; i++)
        {
            var middle = (low + high) / 2;
            var off = at(middle) - price;
            var next = middle + (middle - low) * off / Math.Sqrt(off * off - above * below);
            var isDone = Math.Abs(next - found) <= Math.Abs(next) * 1e-15;
            found = next;
            var there = at(found) - price;
            if (isDone ||
                there == 0)
            {
                break;
            }

            if (Math.Sign(off) != Math.Sign(there))
            {
                (low, above, high, below) = off > 0 ? (middle, off, found, there) : (found, there, middle, off);
            }
            else if (there > 0)
            {
                (low, above) = (found, there);
            }
            else
            {
                (high, below) = (found, there);
            }
        }

        return Number(found);
    }

    // How long, in years, till what a bond pays is paid, each payment by what it is worth today.
    static double Duration(Bond bond)
    {
        var count = -bond.Coupons.Before(bond.Dates[0]);
        var next = 1 - Spent(bond) / bond.Coupons.Length(-count);
        var coupon = 100 * bond.Numbers[2] / bond.Frequency;
        var step = 1 + bond.Numbers[3] / bond.Frequency;
        var (worth, sum) = (0d, 0d);
        for (var i = 0; i < count; i++)
        {
            var paid = (i == count - 1 ? coupon + 100 : coupon) / Math.Pow(step, i + next);
            worth += paid;
            sum += (i + next) * paid;
        }

        return sum / worth / bond.Frequency;
    }

    // Settled on the first date, at its end on the second, issued on the third and first paid on the fourth, from when on it
    // has to pay as others do.
    static bool IsOddFirst(Bond bond) =>
        bond.Coupons.At(bond.Coupons.Before(bond.Dates[3])) == bond.Dates[3] && bond.Dates[1] > bond.Dates[3] && bond.Dates[3] > bond.Dates[0] && bond.Dates[0] > bond.Dates[2] &&
        bond.Numbers[4] >= 0 && bond.Numbers[5] >= 0 && bond.Numbers[6] > 0;

    static double OddFirstPrice(Bond bond, double yield)
    {
        var coupons = new Coupons(bond.Dates[3], bond.Frequency, bond.Basis);
        var coupon = 100 * bond.Numbers[4] / bond.Frequency;
        var step = 1 + yield / bond.Frequency;
        var count = -bond.Coupons.Before(bond.Dates[3]);
        var next = coupons.Between(bond.Dates[0], bond.Dates[3]);
        var sum = bond.Numbers[6] / Math.Pow(step, count + next) +
                  coupon * coupons.Between(bond.Dates[2], bond.Dates[3]) / Math.Pow(step, next);
        for (var i = 1; i <= count; i++)
        {
            sum += coupon / Math.Pow(step, i + next);
        }

        return sum - coupon * coupons.Between(bond.Dates[2], bond.Dates[0], true);
    }

    // Settled on the first date, at its end on the second and last paid on the third.
    static bool IsOddLast(Bond bond) =>
        bond.Dates[1] > bond.Dates[0] && bond.Dates[0] > bond.Dates[2] &&
        bond.Numbers[3] >= 0 && bond.Numbers[4] >= 0 && bond.Numbers[5] > 0;

    static double OddLastPrice(Bond bond)
    {
        var coupons = LastCoupons(bond);
        var coupon = 100 * bond.Numbers[3] / bond.Frequency;
        return (bond.Numbers[5] + coupon * coupons.Between(bond.Dates[2], bond.Dates[1])) /
               (1 + coupons.Between(bond.Dates[0], bond.Dates[1]) * bond.Numbers[4] / bond.Frequency) -
               coupon * coupons.Between(bond.Dates[2], bond.Dates[0]);
    }

    // Which take a year of 360 or of 365 days for one of the days it has.
    static Coupons LastCoupons(Bond bond) =>
        new(bond.Dates[2], bond.Frequency, bond.Basis is 2 or 3 ? 1 : bond.Basis);

    static double OddLastYield(Bond bond)
    {
        var coupons = LastCoupons(bond);
        var coupon = 100 * bond.Numbers[3] / bond.Frequency;
        var paid = bond.Numbers[4] + coupon * coupons.Between(bond.Dates[2], bond.Dates[0]);
        return (bond.Numbers[5] + coupon * coupons.Between(bond.Dates[2], bond.Dates[1]) - paid) / paid *
               bond.Frequency / coupons.Between(bond.Dates[0], bond.Dates[1]);
    }

    // Issued on the first date, first paid on the second and settled on the third.
    static FormulaValue Accrued(Bond bond)
    {
        var (issued, first, settled) = (bond.Dates[0], bond.Dates[1], bond.Dates[2]);
        if (issued >= settled ||
            bond.Numbers[3] <= 0 ||
            bond.Numbers[4] <= 0)
        {
            return Error(FormulaError.Number);
        }

        // Every part by the days of the first of them. Not to count from the start, once it has paid, is to go by the days
        // there are alone.
        var coupons = new Coupons(first, bond.Frequency, bond.Basis);
        var length = coupons.Length(coupons.Before(issued));
        var sum = bond.Numbers[7] == 0 && settled > first
            ? DayCount.Days(issued, settled, bond.Basis) / length
            : coupons.Between(issued, settled, false, length);
        return Number(bond.Numbers[4] * bond.Numbers[3] / bond.Frequency * sum);
    }

    // How many days a bill runs, of a year at the most.
    static int? Bill(Bond bond)
    {
        var days = (bond.Dates[1] - bond.Dates[0]).Days;
        return days > 0 && bond.Dates[1] <= bond.Dates[0].AddYears(1) ? days : null;
    }

    // What a bill would yield if it paid as a bond does, twice a year where it runs for longer than a half.
    static FormulaValue BillYield(double discount, int days)
    {
        if (days <= 182)
        {
            return Number(365 * discount / (360 - discount * days));
        }

        var price = (100 - discount * 100 * days / 360) / 100;
        var part = days / (days == 366 ? 366d : 365d);
        return Number(2 * (Math.Sqrt(part * part - (2 * part - 1) * (1 - 1 / price)) - part) / (2 * part - 1));
    }

    // What a thing loses of its worth in a period of France's way of counting, the first by the days it has.
    static FormulaValue Amortised(double[] numbers, DateSystem system, Func<double, double, double, double, double, FormulaValue> map)
    {
        var (cost, salvage, period, rate, basis) = (numbers[0], numbers[3], Math.Truncate(numbers[4]), numbers[5], Math.Truncate(numbers[6]));
        if (OfSerial(numbers[1], system) is not { } bought ||
            OfSerial(numbers[2], system) is not { } first ||
            bought > first ||
            cost <= 0 ||
            salvage < 0 ||
            salvage > cost ||
            period < 0 ||
            rate <= 0 ||
            basis is < 0 or > 4 or 2)
        {
            return Error(FormulaError.Number);
        }

        // Of a year as long as the one it was bought in, and a whole one where the first period ends on that very day.
        var part = basis == 1
            ? (first - bought).Days / (DateTime.IsLeapYear(bought.Year) ? 366d : 365)
            : DayCount.Years(bought, first, (int) basis);
        return map(cost, salvage, period, rate, part == 0 ? 1 : part);
    }

    static FormulaValue EvenlyAmortised(double cost, double salvage, double period, double rate, double part)
    {
        var (first, each) = (Math.Min(part * rate * cost, cost - salvage), cost * rate);
        var before = period == 0 ? 0 : first + each * (period - 1);
        return Number(Math.Clamp(cost - salvage - before, 0, period == 0 ? first : each));
    }

    // Faster than evenly, the more so the longer the life, and half of what is left in each of the last two periods.
    static FormulaValue FastAmortised(double cost, double salvage, double period, double rate, double part)
    {
        var life = 1 / rate;
        if (life <= 2)
        {
            return Error(FormulaError.Number);
        }

        rate *= life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5;
        var last = Math.Ceiling(life - 1e-9) - 1;
        var lost = Rounded(part * rate * cost);
        var left = cost - lost;
        if (period == 0)
        {
            return Number(Math.Min(lost, cost - salvage));
        }

        for (var i = 1; i <= period; i++)
        {
            if (i > last ||
                left <= salvage)
            {
                return Number(0);
            }

            lost = i < last - 1 ? left * rate : i == last - 1 ? left / 2 : lost;
            left -= lost;
        }

        return Number(Rounded(lost));

        static double Rounded(double number) =>
            Math.Round(number, MidpointRounding.AwayFromZero);
    }
}
