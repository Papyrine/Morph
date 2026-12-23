/// <summary>
/// Spec tests for the ECMA-376 number-format engine.
///
/// The expectations are Excel's own output, and the cases are drawn from the format codes the
/// spreadsheet corpus actually contains — currency, accounting, dates, percent and the conditional
/// phone-number pattern — plus the language features those rest on. This runs without any rendering,
/// which is why it is the first thing built: a wrong number here is invisible in a page comparison,
/// showing up only as slightly-wrong text inside an otherwise correct-looking grid.
/// </summary>
public class NumberFormatTests
{
    public static IEnumerable<(string Code, double Value, string Expected)> NumericCases() =>
    [
        // General
        ("General", 1234.5, "1234.5"),
        ("General", 42, "42"),
        ("General", -7, "-7"),

        // General is eleven characters at most, a minus sign aside, however wide the cell: fixed,
        // rounded to the decimals that leaves, or scientific where that shows more of the number.
        ("General", 99999999999, "99999999999"),
        ("General", -99999999999, "-99999999999"),
        ("General", 999999999999, "1E+12"),
        ("General", 123456789012, "1.23457E+11"),
        ("General", 12345678901.5, "12345678902"),
        ("General", 99999999999.9, "1E+11"),
        ("General", 123456.789012345, "123456.789"),
        ("General", -1234.5678901234, "-1234.56789"),
        ("General", 0.12345678901234, "0.123456789"),
        ("General", 0.000123456789, "0.000123457"),
        ("General", 0.000012345, "0.000012345"),
        ("General", 0.00001, "0.00001"),
        ("General", 0.0000001234, "1.234E-07"),
        ("General", 0.30000000000000004, "0.3"),
        ("General", 0.99999999999, "1"),
        ("General", 1e15, "1E+15"),
        ("General", 1.23456789012345e20, "1.23457E+20"),
        ("General", -1.23456789012345e-20, "-1.23457E-20"),
        ("General", 1.5e-100, "1.5E-100"),

        // Builtin shapes
        ("0", 42.6, "43"),
        ("0", -42.6, "-43"),
        ("0.00", 3.14159, "3.14"),
        ("#,##0", 1234567, "1,234,567"),
        ("#,##0.00", 1234.5, "1,234.50"),
        ("0%", 0.42, "42%"),
        ("0.00%", 0.4256, "42.56%"),

        // A '#' before the point drops a lone leading zero; a '0' keeps it.
        ("#.##", 0.5, ".5"),
        ("0.##", 0.5, "0.5"),

        // Zero padding
        ("00000", 42, "00042"),

        // The corpus's dominant currency code, and its bracketed-locale variant.
        ("\"$\"#,##0.00", 1234.5, "$1,234.50"),
        ("\"$\"#,##0.00", -1234.5, "-$1,234.50"),
        ("[$$-409]#,##0.00", 99.9, "$99.90"),

        // Negative section supplies its own parentheses, so no automatic minus is added.
        ("\"$\"#,##0.00_);(\"$\"#,##0.00)", -1234.5, "($1,234.50)"),
        ("\"$\"#,##0.00_);(\"$\"#,##0.00)", 1234.5, "$1,234.50 "),

        // Zero section
        ("0.00;-0.00;\"zero\"", 0, "zero"),

        // An empty section hides the value.
        ("0.00;;", 0, ""),

        // Trailing comma scales by a thousand.
        ("#,##0,", 1234567, "1,235"),

        // The conditional phone-number pattern the corpus uses.
        ("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", 5551234, "555-1234"),
        ("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", 2065551234, "(206) 555-1234"),

        // Rounded on the number as it reads to fifteen digits, as Excel rounds: 750 * 1.0875 is the
        // double 815.6249999999999, which Excel shows as $815.63; 1.005 is 1.00499999999999989...
        ("\"$\"#,##0.00", 750 * 1.0875, "$815.63"),
        ("0.00", 1.005, "1.01"),
        ("0.00", 2.675, "2.68"),
        ("0.0", 0.1 + 0.2 + 0.05, "0.4"),
        ("0%", 0.125 * 4 + 0.005, "51%"),
        ("0.00", -1.005, "-1.01"),
        ("#,##0", 1e20, "100,000,000,000,000,000,000")
    ];

    [Test]
    [MethodDataSource(nameof(NumericCases))]
    public async Task Numeric(string code, double value, string expected) =>
        await Assert.That(NumberFormat.Format(value, code, DateSystem.From1900).Text).IsEqualTo(expected);

    // Read off Excel 16.0 (build 20625, 2026-12-24) over COM, Range.Text in a column 100 characters wide.
    public static IEnumerable<(string Code, double Value, string Expected)> ProbedCases() =>
    [
        // A number that rounds to nothing shows no minus sign, one that does not shows it before
        // everything, a sign of the code's own included
        ("0", -0.4, "0"),
        ("0.0", -0.04, "0.0"),
        ("0.0", -0.05, "-0.1"),
        ("#", -0.4, ""),
        ("-0", -5, "--5"),
        ("(0)", -5, "-(5)"),

        // Placeholders with no digit: 0 shows 0, ? a space, # nothing, and the point always shows
        ("#.##", 5, "5."),
        ("0.", 5, "5."),
        (".0", 5, "5.0"),
        ("0.?0", 0, "0. 0"),
        ("0.#0", 0, "0.0"),
        ("???", 5, "  5"),
        ("0,000", 12, "0,012"),
        ("000\\-00\\-0000", 123456789, "123-45-6789"),

        // A comma after the last placeholder scales, after the decimals as well; one with a
        // placeholder on both sides groups; any other is text
        ("0.0,,\"M\"", 1234567, "1.2M"),
        ("0.0,", 1234567, "1234.6"),
        ("#,##0.00,", 1234567.891, "1,234.57"),
        ("0 ,", 5, "5 ,"),

        // Each percent sign multiplies by a hundred
        ("0.0%", 0.1234, "12.3%"),
        ("0%%", 0.5, "5000%%"),

        // Fifteen digits, as Excel keeps
        ("0", 1234567890123456, "1234567890123460"),

        // Scientific: the exponent steps by as many as the whole part has places
        ("0.00E+00", 1234567, "1.23E+06"),
        ("0.00E+00", 0.000123, "1.23E-04"),
        ("0.00E+00", -1234567, "-1.23E+06"),
        ("0.00E+00", 0, "0.00E+00"),
        ("0.00E-00", 1234567, "1.23E06"),
        ("0.00E-00", 0.000123, "1.23E-04"),
        ("##0.0E+0", 123456, "123.5E+3"),
        ("##0.0E+0", 12345678, "12.3E+6"),
        ("0E+0", 9.7, "1E+1"),
        (".00E+00", 1234, ".12E+04"),
        ("0.0E+0%", 1, "1.0E+0%"),

        // Fractions, each part in its own places
        ("# ?/?", 1.5, "1 1/2"),
        ("# ?/?", 0.5, " 1/2"),
        ("# ?/?", 5, "5    "),
        ("# ?/?", 0, "0    "),
        ("# ?/?", 1.33, "1 1/3"),
        // a third, where 32/97 is nearer
        ("# ??/??", 1.33, "1  1/3 "),
        ("# ??/??", 0.25, "  1/4 "),
        ("# ?/?", -1.5, "-1 1/2"),
        ("?/?", 1.5, "3/2"),
        ("# ?/8", 1.5, "1 4/8"),
        ("# ??/16", 1.5, "1  8/16"),
        ("# #/#", 0.5, "1/2"),

        // General among text, and a locale before it
        ("General \"units\"", 5, "5 units"),
        ("General \"units\"", -5, "-5 units"),
        ("\"n \"General", -5, "-n 5"),
        ("General \"units\"", 1234567890123, "1.23457E+12 units"),
        ("[$-409]General", 1.5, "1.5"),
        ("General%", 5, "5%"),

        // A section for text shows a number as General does, and nothing else
        ("@", 5, "5"),
        ("\"a\"@\"b\"", 5, "5"),
        ("\"a\"@\"b\"", -1.5, "-1.5"),
        ("0.0;@", 5, "5.0"),
        ("0.0;@", -5, "-5.0")
    ];

    [Test]
    [MethodDataSource(nameof(ProbedCases))]
    public async Task Probed(string code, double value, string expected) =>
        await Assert.That(NumberFormat.Format(value, code, DateSystem.From1900).Text).IsEqualTo(expected);

    // Which section takes a number, and whether its minus sign is shown there: not in one that takes
    // negative numbers alone. Probed as above.
    [Test]
    [Arguments("\"a\"0;\"b\"0", 0, "a0")]
    [Arguments("\"a\"0;\"b\"0", -5, "b5")]
    [Arguments("[<5]\"a\"0;\"b\"0", -20, "-a20")]
    [Arguments("[>=-5]\"a\"0;\"b\"0", -20, "b20")]
    [Arguments("[<=0]\"a\"0;\"b\"0", -5, "-a5")]
    [Arguments("[<0]\"a\"0;\"b\"0", -5, "a5")]
    [Arguments("[>5]0;0.0", -5, "-5.0")]
    [Arguments("[=0]\"nil\";0.0", -5, "-5.0")]
    [Arguments("[>5]\"a\"0;\"b\"0;\"c\"0", -20, "b20")]
    [Arguments("[>5]\"a\"0;\"b\"0;\"c\"0", 0, "c0")]
    [Arguments("[>5]\"a\"0;\"b\"0;\"c\"0", 3, "c3")]
    [Arguments("\"a\"0;[=0]\"b\"0;\"c\"0", -20, "-c20")]
    [Arguments("[>5]\"a\"0", 3, "3")]
    // No section for it, which Excel fills the cell with # for
    [Arguments("[>100]\"a\"0;[>5]\"b\"0", 3, NumberFormat.DefaultHashes)]
    [Arguments("\"a\"0;[>5]\"b\"0", 0, NumberFormat.DefaultHashes)]
    public async Task Sections(string code, double value, string expected) =>
        await Assert.That(NumberFormat.Format(value, code, DateSystem.From1900).Text).IsEqualTo(expected);

    [Test]
    [Arguments("\"a\"@\"b\"", "aabcb")]
    [Arguments("0;@\" x\"", "abc x")]
    [Arguments("0;0;0;\"always\"", "always")]
    [Arguments("0.00;\"neg\"", "abc")]
    [Arguments(";;;", "")]
    public async Task TextSections(string code, string expected) =>
        await Assert.That(NumberFormat.FormatText("abc", code).Text).IsEqualTo(expected);

    [Test]
    [Arguments("[Green]0", "00FF00")]
    [Arguments("[Color10]0", "008000")]
    [Arguments("[Color43]0", "99CC00")]
    [Arguments("[$-409][Red]d mmm", "FF0000")]
    [Arguments("[Color57]0", null)]
    public async Task ColourGroups(string code, string? expected) =>
        await Assert.That(NumberFormat.Format(5, code, DateSystem.From1900).ColorHex).IsEqualTo(expected);

    public static IEnumerable<(string Code, double Serial, string Expected)> DateCases() =>
    [
        // Serial 44927 is 2023-01-01; 1 is 1900-01-01.
        ("m/d/yyyy", 44927, "1/1/2023"),
        ("mm/dd/yy", 44927, "01/01/23"),
        ("m/d/yy", 45000, "3/15/23"),
        ("d-mmm-yy", 44927, "1-Jan-23"),
        ("mmmm d, yyyy", 44927, "January 1, 2023"),
        ("mmm", 44927, "Jan"),
        ("mmmmm", 44927, "J"),
        ("dddd", 44927, "Sunday"),
        ("ddd", 44927, "Sun"),
        ("m/d/yyyy", 1, "1/1/1900"),

        // 'm' is a minute next to an hour or a second, a month otherwise. 0.5 is noon.
        ("h:mm", 0.5, "12:00"),
        ("hh:mm:ss", 0.5, "12:00:00"),
        ("h:mm AM/PM", 0.5, "12:00 PM"),
        ("h:mm AM/PM", 0.25, "6:00 AM"),

        // Elapsed totals do not wrap: 1.5 days is 36 hours, not 12.
        ("[h]:mm", 1.5, "36:00"),

        // Probed in Excel 2026-12-24. 45322.5208333333 is 2024-01-31 12:30.
        // A bracketed language prints nothing, and names the days and months after it
        ("[$-409]d mmm yyyy", 45322, "31 Jan 2024"),
        ("[$-409]mmmm d, yyyy", 45322, "January 31, 2024"),
        ("[$-409]h:mm AM/PM", 45322.5208333333, "12:30 PM"),
        ("[$-en-US]d mmm yyyy", 45322, "31 Jan 2024"),
        ("[$-407]d mmmm", 45322, "31 Januar"),
        ("[$-407]dddd", 45322, "Mittwoch"),
        ("[$-40C]mmmm", 45322, "janvier"),
        ("[$-1]mmmm", 45322, "January"),
        ("[$USD-409] d mmm", 45322, "USD 31 Jan"),

        // The first m after an hour or a second is a minute, whatever stands between, and so is the
        // one before a second; the next is a month, and three or more always are
        ("hh\"h\"mm\"m\"", 45322.5208333333, "12h30m"),
        ("h\\hmm", 45322.5208333333, "12h30"),
        ("h \"o'clock\" m", 45322.5208333333, "12 o'clock 30"),
        ("h AM/PM mm", 45322.5208333333, "12 PM 30"),
        ("[h]\"h\" mm", 1.5208333333, "36h 30"),
        ("h:mm mm", 45322.5208333333, "12:30 01"),
        ("h:mm dd/mm/yyyy", 45322.5208333333, "12:30 31/01/2024"),
        ("mm\" m \"ss", 45322.5208333333, "30 m 00"),
        ("mm hh", 45322.5208333333, "01 12"),
        ("mm yyyy ss", 45322.5208333333, "01 2024 00"),
        ("hh mmm", 45322.5208333333, "12 Jan"),

        // Other tokens
        ("mmmmmm", 45322, "January"),
        ("yyy", 45322, "2024"),
        ("ddddd", 45322, "Wednesday"),
        ("h A/P", 45322.5208333333, "12 P"),
        ("e", 45322, "2024"),
        ("bbbb", 45322, "2567")
    ];

    [Test]
    [MethodDataSource(nameof(DateCases))]
    public async Task Dates(string code, double serial, string expected) =>
        await Assert.That(NumberFormat.Format(serial, code, DateSystem.From1900).Text).IsEqualTo(expected);

    [Test]
    public async Task RedNegativeCarriesItsColour()
    {
        var negative = NumberFormat.Format(-5, "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)", DateSystem.From1900);
        await Assert.That(negative.ColorHex).IsEqualTo("FF0000");

        var positive = NumberFormat.Format(5, "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)", DateSystem.From1900);
        await Assert.That(positive.ColorHex).IsNull();
    }

    [Test]
    public async Task TextUsesTheFourthSection()
    {
        const string accounting = "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)";
        await Assert.That(NumberFormat.FormatText("hello", accounting).Text).IsEqualTo(" hello ");

        // With no section for text, a text cell passes through untouched.
        await Assert.That(NumberFormat.FormatText("hello", "#,##0").Text).IsEqualTo("hello");
    }

    [Test]
    public async Task AccountingDashesZeroAndPadsWidth()
    {
        const string accounting = "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)";
        await Assert.That(NumberFormat.Format(0, accounting, DateSystem.From1900).Text).Contains("-");
        await Assert.That(NumberFormat.Format(1234.5, accounting, DateSystem.From1900).Text).Contains("1,234.50");
        await Assert.That(NumberFormat.Format(-1234.5, accounting, DateSystem.From1900).Text).Contains("(1,234.50)");
    }

    [Test]
    [Arguments(14, "m/d/yyyy")]
    [Arguments(9, "0%")]
    [Arguments(44, "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)")]
    [Arguments(49, "@")]
    public async Task BuiltinIdsResolve(int id, string expected) =>
        await Assert.That(BuiltinNumberFormats.Code(id)).IsEqualTo(expected);

    [Test]
    public async Task CustomIdsAreNotBuiltin() =>
        await Assert.That(BuiltinNumberFormats.Code(164)).IsNull();

    // 37377 is 1 May 2002, chart-area's first category. Each culture is given its short-date pattern and
    // separator outright, since ICU and Windows disagree on some (en-AU is d/M/yyyy in one, d/MM/yyyy in
    // the other); an empty pattern is the invariant culture.
    public static IEnumerable<(string Pattern, string Separator, string Code, string Expected)> CultureCases() =>
    [
        // The system short date follows the culture, as Office follows the machine.
        ("", "/", "m/d/yyyy", "5/1/2002"),
        ("M/d/yyyy", "/", "m/d/yyyy", "5/1/2002"),
        ("d/MM/yyyy", "/", "m/d/yyyy", "1/05/2002"),
        ("dd/MM/yyyy", "/", "m/d/yyyy", "01/05/2002"),
        ("dd.MM.yyyy", ".", "m/d/yyyy", "01.05.2002"),
        ("yyyy/MM/dd", "/", "m/d/yyyy", "2002/05/01"),

        // '/' in a pattern stands for the culture's own separator.
        ("dd/MM/yyyy", "-", "m/d/yyyy", "01-05-2002"),

        // Month names and quoted text carry over.
        ("d MMM yyyy", "/", "m/d/yyyy", "1 May 2002"),
        ("yyyy'年'M'月'd'日'", "/", "m/d/yyyy", "2002年5月1日"),

        // Any other code is the document's own, whatever the culture.
        ("d/MM/yyyy", "/", "mm/dd/yyyy", "05/01/2002"),
        ("d/MM/yyyy", "/", "d-mmm-yy", "1-May-02")
    ];

    // [$-F800] and [$-F400] are the system's long date and time, whatever code follows them, as
    // probate-inventory's [$-F800]dddd\,\ mmmm\ dd\,\ yyyy prints Wednesday, 8 December 1965 on an
    // Australian machine. The invariant culture is no system's, and leaves the code as written.
    [Test]
    [Arguments("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", true, "Friday, 31 December 2021")]
    [Arguments("[$-x-sysdate]dddd, mmmm dd, yyyy", true, "Friday, 31 December 2021")]
    [Arguments("[$-F400]h:mm:ss AM/PM", true, "18:30:15")]
    [Arguments("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", false, "Friday, December 31, 2021")]
    [Arguments("[$-F400]h:mm:ss AM/PM", false, "6:30:15 PM")]
    public async Task SystemLongDateAndTimeFollowTheCulture(string code, bool own, string expected)
    {
        var culture = CultureInfo.InvariantCulture;
        if (own)
        {
            culture = (CultureInfo) CultureInfo.GetCultureInfo("en-AU").Clone();
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            culture.DateTimeFormat.LongTimePattern = "HH:mm:ss";
        }

        // 44561 is 31 December 2021
        await Assert.That(NumberFormat.Format(44561 + 66615.0 / 86400, NumberFormat.Localize(code, culture), DateSystem.From1900).Text).IsEqualTo(expected);
    }

    [Test]
    [MethodDataSource(nameof(CultureCases))]
    public async Task SystemShortDateFollowsTheCulture(string pattern, string separator, string code, string expected)
    {
        var culture = CultureInfo.InvariantCulture;
        if (pattern.Length > 0)
        {
            culture = (CultureInfo) CultureInfo.GetCultureInfo("en-US").Clone();
            culture.DateTimeFormat.ShortDatePattern = pattern;
            culture.DateTimeFormat.DateSeparator = separator;
        }

        await Assert.That(NumberFormat.Format(37377, NumberFormat.Localize(code, culture), DateSystem.From1900).Text).IsEqualTo(expected);
    }
}
