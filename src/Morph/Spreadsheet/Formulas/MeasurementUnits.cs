/// <summary>
/// The units CONVERT goes between, each by the kind of thing it measures and how much of that kind's first unit it is.
/// Which there are, what they are called and which can have a prefix was asked of Excel over COM.
/// </summary>
static class MeasurementUnits
{
    const double inch = 0.0254;
    const double foot = 0.3048;
    const double yard = 0.9144;
    const double mile = 1609.344;
    const double nauticalMile = 1852;
    const double lightYear = 9460730472580800;
    const double point = inch / 72;
    const double pound = 453.59237;
    const double gallon = 231 * inch * inch * inch;

    // With a star those that can have a prefix; the names of one unit after one another.
    static readonly Dictionary<string, (string Kind, double Factor, int Power, bool IsMetric)> units = Read(
        ("mass", "*g", 1),
        ("mass", "sg", pound * 9.80665 / foot),
        ("mass", "lbm", pound),
        ("mass", "*u", 1.660538782e-24),
        ("mass", "ozm", pound / 16),
        ("mass", "grain", pound / 7000),
        ("mass", "cwt shweight", pound * 100),
        ("mass", "uk_cwt lcwt hweight", pound * 112),
        ("mass", "stone", pound * 14),
        ("mass", "ton", pound * 2000),
        ("mass", "uk_ton LTON brton", pound * 2240),
        ("distance", "*m", 1),
        ("distance", "mi", mile),
        ("distance", "Nmi", nauticalMile),
        ("distance", "in", inch),
        ("distance", "ft", foot),
        ("distance", "yd", yard),
        ("distance", "*ang", 1e-10),
        ("distance", "ell", 1.143),
        ("distance", "*ly", lightYear),
        ("distance", "*parsec *pc", 30856775812815532),
        ("distance", "Picapt Pica", point),
        ("distance", "pica", inch / 6),
        ("distance", "survey_mi", 5280 * 1200 / 3937d),
        ("time", "yr", 31557600),
        ("time", "day d", 86400),
        ("time", "hr", 3600),
        ("time", "mn min", 60),
        ("time", "*sec *s", 1),
        ("pressure", "*Pa *p", 1),
        ("pressure", "*atm *at", 101325),
        ("pressure", "*mmHg", 133.322),
        ("pressure", "psi", pound / 1000 * 9.80665 / (inch * inch)),
        ("pressure", "Torr", 101325 / 760d),
        ("force", "*N", 1),
        ("force", "*dyn *dy", 1e-5),
        ("force", "lbf", pound / 1000 * 9.80665),
        ("force", "*pond", 0.00980665),
        ("energy", "*J", 1),
        ("energy", "*e", 1e-7),
        ("energy", "*c", 4.184),
        ("energy", "*cal", 4.1868),
        ("energy", "*eV *ev", 1.602176487e-19),
        ("energy", "HPh hh", 550 * 3600 * foot * pound / 1000 * 9.80665),
        ("energy", "*Wh *wh", 3600),
        ("energy", "flb", foot * pound / 1000 * 9.80665),
        ("energy", "BTU btu", 1055.05585262),
        ("power", "HP h", 550 * foot * pound / 1000 * 9.80665),
        ("power", "PS", 735.49875),
        ("power", "*W *w", 1),
        ("magnetism", "*T", 1),
        ("magnetism", "*ga", 1e-4),
        (temperature, "C cel", 0),
        (temperature, "F fah", 1),
        (temperature, "*K *kel", 2),
        (temperature, "Rank", 3),
        (temperature, "Reau", 4),
        ("volume", "tsp", gallon / 768),
        ("volume", "tspm", 5e-6),
        ("volume", "tbs", gallon / 256),
        ("volume", "oz", gallon / 128),
        ("volume", "cup", gallon / 16),
        ("volume", "pt us_pt", gallon / 8),
        ("volume", "*uk_pt", 0.00454609 / 8),
        ("volume", "qt", gallon / 4),
        ("volume", "uk_qt", 0.00454609 / 4),
        ("volume", "gal", gallon),
        ("volume", "uk_gal", 0.00454609),
        ("volume", "*l *L *lt", 1e-3),
        ("volume", "barrel", gallon * 42),
        ("volume", "bushel", 2150.42 * inch * inch * inch),
        ("volume", "GRT regton", 100 * foot * foot * foot),
        ("volume", "MTON", 40 * foot * foot * foot),
        ("volume", "*ang3 *ang^3", 1e-10),
        ("volume", "ft3 ft^3", foot),
        ("volume", "in3 in^3", inch),
        ("volume", "ly3 ly^3", lightYear),
        ("volume", "*m3 *m^3", 1),
        ("volume", "mi3 mi^3", mile),
        ("volume", "yd3 yd^3", yard),
        ("volume", "Nmi3 Nmi^3", nauticalMile),
        ("volume", "Picapt3 Picapt^3 Pica3 Pica^3", point),
        ("area", "uk_acre", 4840 * yard * yard),
        ("area", "us_acre", 43560 * (1200 / 3937d) * (1200 / 3937d)),
        ("area", "*ar", 100),
        ("area", "ha", 10000),
        ("area", "Morgen", 2500),
        ("area", "*ang2 *ang^2", 1e-10),
        ("area", "ft2 ft^2", foot),
        ("area", "in2 in^2", inch),
        ("area", "ly2 ly^2", lightYear),
        ("area", "*m2 *m^2", 1),
        ("area", "mi2 mi^2", mile),
        ("area", "yd2 yd^2", yard),
        ("area", "Nmi2 Nmi^2", nauticalMile),
        ("area", "Picapt2 Picapt^2 Pica2 Pica^2", point),
        (information, "*bit", 1),
        (information, "*byte", 8),
        ("speed", "admkn", 6080 * foot / 3600),
        ("speed", "kn", nauticalMile / 3600),
        ("speed", "*m/h *m/hr", 1 / 3600d),
        ("speed", "*m/s *m/sec", 1),
        ("speed", "*mph", mile / 3600));

    const string temperature = "temperature";
    const string information = "information";

    static readonly Dictionary<string, double> prefixes = new(StringComparer.Ordinal)
    {
        ["Y"] = 1e24, ["Z"] = 1e21, ["E"] = 1e18, ["P"] = 1e15, ["T"] = 1e12, ["G"] = 1e9, ["M"] = 1e6, ["k"] = 1e3, ["h"] = 1e2, ["e"] = 1e1, ["da"] = 1e1,
        ["d"] = 1e-1, ["c"] = 1e-2, ["m"] = 1e-3, ["u"] = 1e-6, ["n"] = 1e-9, ["p"] = 1e-12, ["f"] = 1e-15, ["a"] = 1e-18, ["z"] = 1e-21, ["y"] = 1e-24
    };

    static readonly string[] binaryPrefixes = ["ki", "Mi", "Gi", "Ti", "Pi", "Ei", "Zi", "Yi"];

    /// <summary>So much of one unit in another; null where there is no such unit or they are not of one kind.</summary>
    public static double? Convert(double value, string from, string to)
    {
        if (Find(from) is not { } source ||
            Find(to) is not { } target ||
            source.Kind != target.Kind)
        {
            return null;
        }

        return source.Kind == temperature
            ? Temperature(value * source.Times, (int) source.Factor, (int) target.Factor) / target.Times
            : value * (source.Factor * source.Times) / (target.Factor * target.Times);
    }

    static Dictionary<string, (string Kind, double Factor, int Power, bool IsMetric)> Read(params (string Kind, string Names, double Factor)[] rows)
    {
        var result = new Dictionary<string, (string, double, int, bool)>(StringComparer.Ordinal);
        foreach (var (kind, names, factor) in rows)
        {
            foreach (var each in names.Split(' '))
            {
                var name = each.TrimStart('*');

                // Of m3 a prefix is that of the metre, and what is given for it is the side of one.
                var power = kind is "volume" or "area" && name[^1] is '2' or '3' ? name[^1] - '0' : 1;
                result[name] = (kind, Math.Pow(factor, power), power, each != name);
            }
        }

        return result;
    }

    static (string Kind, double Factor, double Times)? Find(string name)
    {
        if (units.TryGetValue(name, out var unit))
        {
            return (unit.Kind, unit.Factor, 1);
        }

        foreach (var length in (ReadOnlySpan<int>) [1, 2])
        {
            if (name.Length <= length ||
                !units.TryGetValue(name[length..], out unit) ||
                !unit.IsMetric)
            {
                continue;
            }

            var prefix = name[..length];
            if (prefixes.TryGetValue(prefix, out var times))
            {
                return (unit.Kind, unit.Factor, Math.Pow(times, unit.Power));
            }

            if (unit.Kind == information &&
                Array.IndexOf(binaryPrefixes, prefix) is >= 0 and var place)
            {
                return (unit.Kind, unit.Factor, Math.Pow(1024, place + 1));
            }
        }

        return null;
    }

    // By way of degrees above nothing at all.
    static double Temperature(double value, int from, int to)
    {
        if (from == to)
        {
            return value;
        }

        var kelvin = from switch
        {
            0 => value + 273.15,
            1 => (value - 32) / 1.8 + 273.15,
            3 => value / 1.8,
            4 => value * 1.25 + 273.15,
            _ => value
        };
        return to switch
        {
            0 => kelvin - 273.15,
            1 => (kelvin - 273.15) * 1.8 + 32,
            3 => kelvin * 1.8,
            4 => (kelvin - 273.15) / 1.25,
            _ => kelvin
        };
    }
}
