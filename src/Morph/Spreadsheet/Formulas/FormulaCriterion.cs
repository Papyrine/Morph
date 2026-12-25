/// <summary>
/// A criterion of COUNTIF, SUMIFS and the like: <c>5</c>, <c>"&gt;0"</c>, <c>"&lt;&gt;"</c>, <c>"apple*"</c>,
/// <c>"=" &amp; A1</c>, read once and then asked of each cell. Equality with a number matches that number
/// and the text that reads as it, where being other than it, more or less looks at numbers alone; text
/// matches as <c>=</c> has it, without regard to case, with <c>*</c> and <c>?</c> as wildcards and
/// <c>~</c> escaping them; an empty criterion matches blank cells and empty text.
/// </summary>
sealed class FormulaCriterion
{
    readonly DateSystem dateSystem;

    FormulaCriterion(CriterionKind kind, CriterionTest test, double number, string text, DateSystem dateSystem)
    {
        Kind = kind;
        Test = test;
        Number = number;
        Text = text;
        this.dateSystem = dateSystem;
        if (kind == CriterionKind.Pattern)
        {
            Pattern = Wildcard(text);
        }
    }

    /// <summary>What a text has to match, where one with wildcards is asked for.</summary>
    public Regex? Pattern { get; }

    public CriterionKind Kind { get; }

    public CriterionTest Test { get; }

    /// <summary>The number asked for, 1 or 0 for a logical, or an error's number.</summary>
    public double Number { get; }

    /// <summary>The text asked for, wildcards and all.</summary>
    public string Text { get; }

    /// <summary>
    /// The value it asks for more or less than, or null when it asks for something else. It holds for cells of
    /// the value's own kind alone, and for those as <see cref="FormulaCoercion.Compare"/> orders them.
    /// </summary>
    public FormulaValue? Limit
    {
        get
        {
            if (Test is CriterionTest.Equal or CriterionTest.NotEqual)
            {
                return null;
            }

            return Kind switch
            {
                CriterionKind.Number => FormulaValue.FromNumber(Number),
                CriterionKind.Text => FormulaValue.FromText(Text),
                CriterionKind.Boolean => FormulaValue.FromBoolean(Number != 0),
                _ => null
            };
        }
    }

    public static FormulaCriterion Parse(FormulaValue criterion, DateSystem dateSystem)
    {
        FormulaCriterion Make(CriterionKind kind, CriterionTest test, double number = 0, string text = "") =>
            new(kind, test, number, text, dateSystem);

        switch (criterion.Kind)
        {
            case FormulaValueKind.Number:
                return Make(CriterionKind.Number, CriterionTest.Equal, criterion.Number);
            case FormulaValueKind.Boolean:
                return Make(CriterionKind.Boolean, CriterionTest.Equal, criterion.Number);
            case FormulaValueKind.Error:
                return Make(CriterionKind.Error, CriterionTest.Equal, (int) criterion.Error);
            case FormulaValueKind.Blank:
                // A blank cell's criterion is 0, which no blank cell matches.
                return Make(CriterionKind.Number, CriterionTest.Equal);
        }

        var (test, length) = Leading(criterion.Text);
        var text = criterion.Text[length..];
        if (text.Length == 0)
        {
            return test switch
            {
                // "=" alone matches only cells with nothing in them; "" matches empty text as well.
                CriterionTest.Equal when length == 0 => Make(CriterionKind.Empty, test),
                CriterionTest.Equal or CriterionTest.NotEqual => Make(CriterionKind.Blank, test),
                _ => Make(CriterionKind.Nothing, test)
            };
        }

        if (FormulaCoercion.ParseNumber(text, dateSystem) is { } number)
        {
            return Make(CriterionKind.Number, test, number);
        }

        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
        {
            return Make(CriterionKind.Boolean, test, 1);
        }

        if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
        {
            return Make(CriterionKind.Boolean, test);
        }

        if (FormulaErrors.TryParse(text, out var error))
        {
            return Make(CriterionKind.Error, test, (int) error);
        }

        if (test is CriterionTest.Equal or CriterionTest.NotEqual &&
            text.AsSpan().ContainsAny('*', '?', '~'))
        {
            return Make(CriterionKind.Pattern, test, text: text);
        }

        return Make(CriterionKind.Text, test, text: text);
    }

    /// <summary>
    /// A criterion as DSUM and Excel's advanced filter read one: a text by itself is what others begin with, so
    /// <c>ab</c> asks for abc too, and <c>=ab</c> for ab alone.
    /// </summary>
    public static FormulaCriterion ParseFilter(FormulaValue criterion, DateSystem dateSystem)
    {
        var read = Parse(criterion, dateSystem);
        return criterion.IsText &&
               Leading(criterion.Text).Length == 0 &&
               read.Kind is CriterionKind.Text or CriterionKind.Pattern or CriterionKind.Empty
            ? new(CriterionKind.Pattern, CriterionTest.Equal, 0, criterion.Text + "*", dateSystem)
            : read;
    }

    // The comparison a criterion starts with, and how long it is.
    static (CriterionTest Test, int Length) Leading(string text)
    {
        var second = text.Length > 1 ? text[1] : '\0';
        return (text.Length > 0 ? text[0] : '\0', second) switch
        {
            ('<', '>') => (CriterionTest.NotEqual, 2),
            ('<', '=') => (CriterionTest.LessOrEqual, 2),
            ('>', '=') => (CriterionTest.GreaterOrEqual, 2),
            ('<', _) => (CriterionTest.Less, 1),
            ('>', _) => (CriterionTest.Greater, 1),
            ('=', _) => (CriterionTest.Equal, 1),
            _ => (CriterionTest.Equal, 0)
        };
    }

    public bool Matches(FormulaValue value)
    {
        switch (Kind)
        {
            case CriterionKind.Number:
                if (value.IsNumber)
                {
                    return Holds(FormulaCoercion.CompareNumbers(value.Number, Number));
                }

                // The text "5" is as good as 5 to a criterion of 5, but not the 5 that <>5 leaves out.
                return Test == CriterionTest.NotEqual ||
                       (Test == CriterionTest.Equal &&
                        value.IsText &&
                        FormulaCoercion.ParseNumber(value.Text, dateSystem) is { } parsed &&
                        FormulaCoercion.CompareNumbers(parsed, Number) == 0);
            case CriterionKind.Boolean:
                if (value.IsBoolean)
                {
                    return Holds(value.Number.CompareTo(Number));
                }

                break;
            case CriterionKind.Error:
                if (value.IsError)
                {
                    return (int) value.Error == (int) Number == (Test != CriterionTest.NotEqual);
                }

                break;
            case CriterionKind.Text:
                if (value.IsText)
                {
                    return Holds(TextOrder.Compare(value.Text, Text));
                }

                break;
            case CriterionKind.Pattern:
                if (value.IsText)
                {
                    return Pattern!.IsMatch(value.Text) == (Test == CriterionTest.Equal);
                }

                break;
            case CriterionKind.Blank:
                return value.IsBlank == (Test == CriterionTest.Equal);
            case CriterionKind.Empty:
                return value.IsBlank ||
                       (value.IsText && value.Text.Length == 0);
        }

        // A value of another kind is not what was asked for, and nothing to order by it.
        return Test == CriterionTest.NotEqual;
    }

    bool Holds(int order) =>
        Holds(Test, order);

    /// <summary>Whether a comparison holds for a value that comes before another, after it or with it.</summary>
    public static bool Holds(CriterionTest test, int order) =>
        test switch
        {
            CriterionTest.Greater => order > 0,
            CriterionTest.Less => order < 0,
            CriterionTest.GreaterOrEqual => order >= 0,
            CriterionTest.LessOrEqual => order <= 0,
            CriterionTest.NotEqual => order != 0,
            _ => order == 0
        };

    /// <summary>Excel's wildcards as a regular expression: * any run, ? any one, ~ escaping either.</summary>
    public static Regex Wildcard(string text)
    {
        var pattern = new StringBuilder("^");
        for (var index = 0; index < text.Length; index++)
        {
            var ch = text[index];
            if (ch == '~' &&
                index + 1 < text.Length &&
                text[index + 1] is '*' or '?' or '~')
            {
                pattern.Append(Regex.Escape(text[index + 1].ToString()));
                index++;
                continue;
            }

            pattern.Append(ch switch
            {
                '*' => ".*",
                '?' => ".",
                _ => Regex.Escape(ch.ToString())
            });
        }

        pattern.Append('$');
        return new(pattern.ToString(), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline);
    }
}
