using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// The condition half of <see cref="ConditionalFormats"/>: whether a rule holds at a cell.
///
/// Every answer here was read off Excel (16.0 build 20625, 2026-12-24, <c>DisplayFormat</c> over some
/// 140 small workbooks), and <c>ConditionalFormatTests</c> keeps them. What a rule that stops keeps from
/// a cell was read with Excel's filters by colour and by icon instead: where the two rules have
/// different ranges, <c>DisplayFormat</c> reports a fill the filter leaves out, and an icon is left out too.
/// </summary>
sealed partial class ConditionalFormats
{
    /// <summary>
    /// Whether a rule holds at a cell. The rules about text, blanks and errors go by the formula Excel
    /// writes beside them — <c>NOT(ISERROR(SEARCH("apple",A1)))</c> — and by nothing else: one whose
    /// formula looks for another word than its <c>text</c> attribute finds that word, and one with no
    /// formula holds nowhere. So does the engine's <c>expression</c>.
    /// </summary>
    bool Matches(Rule rule, string text, double? number, int row, int column) =>
        rule.Type switch
        {
            "colorScale" => number != null,
            "cellIs" => CellIs(rule, row, column),
            // A cell that shows something is not blank, whatever else: LEN(TRIM(A1))>0 is an error on
            // an error, and Excel still finds that cell not blank
            "notContainsBlanks" => rule.Formulas.Count > 0 && (Shows(text, number) || Expression(rule, row, column)),
            "containsBlanks" => !Shows(text, number) && Expression(rule, row, column),
            "expression" or
                "containsText" or
                "notContainsText" or
                "beginsWith" or
                "endsWith" or
                "containsErrors" or
                "notContainsErrors" or
                "timePeriod" => Expression(rule, row, column),
            "top10" or "aboveAverage" => number is { } value && Reaches(rule.Limit, value),
            "duplicateValues" => Repeats(rule, row, column) == true,
            "uniqueValues" => Repeats(rule, row, column) == false,
            _ => false
        };

    static bool Shows(string text, double? number) =>
        number != null ||
        text.Trim(' ').Length > 0;

    /// <summary>
    /// Whether an <c>expression</c> rule's formula is true at the cell. to-do-list colours a task's
    /// status by <c>$F6="completed"</c>, which no cached value records.
    /// </summary>
    bool Expression(Rule rule, int row, int column) =>
        rule.Formulas.Count > 0 &&
        Worked(rule.Formulas[0], rule.Origin, row, column) is { } value &&
        FormulaCoercion.ToBoolean(value) is
        {
            IsBoolean: true,
            Boolean: true
        };

    /// <summary>
    /// A <c>cellIs</c> comparison, of the cell with one operand or two, each a constant, a cell or any
    /// formula. It is the comparison a formula makes: text is above every number and a logical above
    /// all text, so <c>greaterThan 3</c> fills <c>apple</c>, and a blank cell is 0, "" or FALSE, so
    /// <c>lessThan 3</c> fills one. An error on either side holds nowhere, <c>notEqual</c> included, and
    /// <c>between</c> takes its two ends in either order.
    /// </summary>
    bool CellIs(Rule rule, int row, int column)
    {
        if (rule.Formulas.Count == 0 ||
            Context is not var (book, sheet) ||
            Worked(rule.Formulas[0], rule.Origin, row, column) is not {IsError: false} first)
        {
            return false;
        }

        var value = book.Value(sheet, row, column);
        if (value.IsError)
        {
            return false;
        }

        if (rule.Operator is "between" or "notBetween")
        {
            if (rule.Formulas.Count < 2 ||
                Worked(rule.Formulas[1], rule.Origin, row, column) is not {IsError: false} second)
            {
                return false;
            }

            var (low, high) = FormulaCoercion.Compare(first, second) <= 0 ? (first, second) : (second, first);
            var within = FormulaCoercion.Compare(value, low) >= 0 &&
                         FormulaCoercion.Compare(value, high) <= 0;
            return within == (rule.Operator == "between");
        }

        var order = FormulaCoercion.Compare(value, first);
        return rule.Operator switch
        {
            "equal" => order == 0,
            "notEqual" => order != 0,
            "greaterThan" => order > 0,
            "greaterThanOrEqual" => order >= 0,
            "lessThan" => order < 0,
            "lessThanOrEqual" => order <= 0,
            _ => false
        };
    }

    /// <summary>
    /// What a rule's formula gives at a cell: written against <paramref name="origin"/> and moved to
    /// the cell as a relative reference moves, and worked as an array formula, as Excel works one. Null
    /// where it cannot be worked out, or rests on TODAY, NOW or RAND.
    /// </summary>
    FormulaValue? Worked(string formula, (int Row, int Column) origin, int row, int column)
    {
        if (Context is not var (book, sheet))
        {
            return null;
        }

        FormulaNode? node;
        try
        {
            node = book.Parse(FormulaShifter.Shift(formula, row - origin.Row, column - origin.Column));
        }
        catch (FormulaSyntaxException)
        {
            return null;
        }

        if (node == null)
        {
            return null;
        }

        var evaluator = new FormulaEvaluator(book, sheet, row, column)
        {
            ArrayFormula = true
        };
        var value = evaluator.Scalar(evaluator.Evaluate(node));
        if (evaluator.Volatile || evaluator.Unsupported)
        {
            return null;
        }

        return value;
    }

    (FormulaWorkbook Book, int Sheet)? Context
    {
        get
        {
            if (!contextRead)
            {
                context = formulas?.Invoke();
                contextRead = true;
            }

            return context;
        }
    }

    static bool Reaches((double Number, bool Above, bool Inclusive)? limit, double value)
    {
        if (limit is not var (number, above, inclusive))
        {
            return false;
        }

        var order = FormulaCoercion.CompareNumbers(value, number);
        if (order == 0)
        {
            return inclusive;
        }

        return order > 0 == above;
    }

    /// <summary>
    /// The numbers a <c>top10</c> rule holds for: from the nth greatest up, or the nth least down, so
    /// all that tie with it. A percentage is of the count of numbers, rounded down but one at least,
    /// and no rank at all, or 0, is every number.
    /// </summary>
    static (double Number, bool Above, bool Inclusive)? TopLimit(S.ConditionalFormattingRule rule, List<double> sorted)
    {
        if (sorted.Count == 0)
        {
            return null;
        }

        var rank = (double) (rule.Rank?.Value ?? 0);
        var count = rule.Percent?.Value == true
            ? Math.Max(1, (int) Math.Floor(sorted.Count * Math.Min(rank, 100) / 100))
            : rank < 1
                ? sorted.Count
                : (int) Math.Min(rank, sorted.Count);
        if (rule.Bottom?.Value == true)
        {
            return (sorted[count - 1], false, true);
        }

        return (sorted[^count], true, true);
    }

    /// <summary>
    /// The numbers an <c>aboveAverage</c> rule holds for: past the average of the range's numbers, or
    /// at so many standard deviations from it or further, the deviation being that of the whole
    /// population: 10 is one above among 0, 10, 5 and 9, and the sample's would leave it out.
    /// </summary>
    static (double Number, bool Above, bool Inclusive)? AverageLimit(S.ConditionalFormattingRule rule, List<double> numbers)
    {
        if (numbers.Count == 0)
        {
            return null;
        }

        var limit = numbers.Average();
        var above = rule.AboveAverage?.Value != false;
        var inclusive = rule.EqualAverage?.Value == true;
        if (rule.StdDev?.Value is { } deviations and > 0)
        {
            var mean = limit;
            var deviation = Math.Sqrt(numbers.Sum(_ => (_ - mean) * (_ - mean)) / numbers.Count);
            limit += deviation * (above ? deviations : -deviations);
            inclusive = true;
        }

        return (limit, above, inclusive);
    }

    /// <summary>
    /// Whether another cell of the rule's ranges holds the cell's value; null for a blank cell, which is
    /// neither a duplicate nor unique. It is COUNTIF's idea of the same value: text without regard to
    /// case, <c>1</c> and the text <c>1.0</c> alike, and <c>a*</c> repeated by any text that starts
    /// with an a. A logical is only ever like a logical.
    /// </summary>
    bool? Repeats(Rule rule, int row, int column)
    {
        if (Context is not var (book, sheet) ||
            Key(book.Value(sheet, row, column), book.DateSystem) is not { } key)
        {
            return null;
        }

        var counts = rule.Counts ??= Counts(book, sheet, rule.Ranges);
        if (key.Kind == FormulaValueKind.Text &&
            key.Value.AsSpan().IndexOfAny('*', '?') >= 0)
        {
            var pattern = FormulaCriterion.Wildcard(key.Value);
            return counts
                .Where(_ => _.Key.Kind == FormulaValueKind.Text && pattern.IsMatch(_.Key.Value))
                .Sum(_ => _.Value) > 1;
        }

        return counts.GetValueOrDefault(key) > 1;
    }

    static Dictionary<(FormulaValueKind Kind, string Value), int> Counts(FormulaWorkbook book, int sheet, SheetRange[] ranges)
    {
        Dictionary<(FormulaValueKind, string), int> counts = [];
        for (var index = 0; index < ranges.Length; index++)
        {
            var range = ranges[index];
            foreach (var cell in book.Sheets[sheet].In(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn))
            {
                // A cell two of the ranges hold is one cell
                if (!Covers(ranges.AsSpan(0, index), cell.Row, cell.Column) &&
                    Key(book.Value(sheet, cell.Row, cell.Column), book.DateSystem) is { } key)
                {
                    counts[key] = counts.GetValueOrDefault(key) + 1;
                }
            }
        }

        return counts;
    }

    static (FormulaValueKind Kind, string Value)? Key(FormulaValue value, DateSystem dateSystem) =>
        value.Kind switch
        {
            FormulaValueKind.Number => (FormulaValueKind.Number, FormulaCoercion.NumberText(value.Number)),
            FormulaValueKind.Text when FormulaCoercion.ParseNumber(value.Text, dateSystem) is { } number => (FormulaValueKind.Number, FormulaCoercion.NumberText(number)),
            FormulaValueKind.Text => (FormulaValueKind.Text, value.Text.ToUpperInvariant()),
            FormulaValueKind.Boolean => (FormulaValueKind.Boolean, value.Boolean.ToString()),
            FormulaValueKind.Error => (FormulaValueKind.Error, value.Error.ToString()),
            _ => null
        };
}
