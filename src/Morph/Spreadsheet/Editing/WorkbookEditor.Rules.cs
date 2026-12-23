using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using XM = DocumentFormat.OpenXml.Office.Excel;

static partial class WorkbookEditor
{
    /// <summary>
    /// The conditional formats and validations on every sheet, Excel 2010's forms of both included, after an
    /// edit that moves cells: where each stands and what its formulas read (<see cref="RuleMovement"/>). One
    /// whose cells no longer read alike is written as several, each a rule of its own, in the place the one
    /// had among the rest.
    /// </summary>
    static void MoveRules(SpreadsheetDocument document, CellMovement movement)
    {
        foreach (var (worksheet, name) in Sheets(document))
        {
            var divided = false;
            foreach (var format in worksheet.Elements<S.ConditionalFormatting>().ToList())
            {
                divided |= MoveFormats(format, format.Elements<S.ConditionalFormattingRule>().ToList(), name, movement);
            }

            foreach (var format in worksheet.Descendants<X14.ConditionalFormatting>().ToList())
            {
                divided |= MoveFormats(format, format.Elements<X14.ConditionalFormattingRule>().ToList(), name, movement);
            }

            if (divided)
            {
                NumberFormats(worksheet);
            }

            foreach (var validation in worksheet.Descendants<S.DataValidation>().ToList())
            {
                MoveValidation(validation, name, movement);
            }

            foreach (var validation in worksheet.Descendants<X14.DataValidation>().ToList())
            {
                MoveValidation(validation, name, movement);
            }

            if (worksheet.GetFirstChild<S.DataValidations>() is { } validations)
            {
                validations.Count = (uint) validations.Elements<S.DataValidation>().Count();
            }

            foreach (var list in worksheet.Descendants<X14.DataValidations>())
            {
                list.Count = (uint) list.Elements<X14.DataValidation>().Count();
            }
        }
    }

    // No two of a sheet's conditional formats may have one priority, which says which of them wins: those
    // that share one are numbered on from it, and the rest no further than they have to be.
    static void NumberFormats(S.Worksheet worksheet)
    {
        var priorities = worksheet.Descendants()
            .Select(_ => _ switch
            {
                S.ConditionalFormattingRule rule => rule.Priority,
                X14.ConditionalFormattingRule rule => rule.Priority,
                _ => null
            })
            .OfType<Int32Value>()
            .OrderBy(_ => _.Value);
        var last = 0;
        foreach (var priority in priorities.ToList())
        {
            last = Math.Max(last + 1, priority.Value);
            priority.Value = last;
        }
    }

    // A block of conditional formats: the rules that still cover what it covers stay in it, and each part
    // of one that does not is a block of its own after it. Whether any rule was divided.
    static bool MoveFormats(OpenXmlCompositeElement block, IReadOnlyList<OpenXmlElement> rules, string sheet, CellMovement movement)
    {
        var ranges = RangesOf(block);
        if (RuleMovement.Parts(ranges, [], sheet, movement) is not { } whole)
        {
            // Areas that cannot be read are left, and the formulas moved as they are written.
            foreach (var formula in rules.SelectMany(FormulasOf))
            {
                Rewrite(formula, movement, sheet);
            }

            return false;
        }

        if (whole.Count == 0)
        {
            Prune(block);
            return false;
        }

        var divided = false;
        OpenXmlElement after = block;
        foreach (var rule in rules)
        {
            var formulas = FormulasOf(rule);
            if (RuleMovement.Parts(ranges, formulas.Select(_ => _.Text).ToList(), sheet, movement) is not { } parts)
            {
                continue;
            }

            if (parts is [var only] &&
                only.Ranges == whole[0].Ranges)
            {
                WriteFormulas(formulas, only);
                continue;
            }

            foreach (var part in parts)
            {
                var copy = (OpenXmlCompositeElement) block.CloneNode(false);
                var own = rule.CloneNode(true);
                if (own is X14.ConditionalFormattingRule {Id: not null} named)
                {
                    // Two rules may not share an id, and nothing needs these to have one.
                    named.Id = null;
                }

                WriteFormulas(FormulasOf(own), part);
                copy.AppendChild(own);
                SetRanges(copy, part.Ranges);
                block.Parent!.InsertAfter(copy, after);
                after = copy;
            }

            rule.Remove();
            divided = true;
        }

        if (rules.All(_ => _.Parent == null))
        {
            Prune(block);
        }
        else
        {
            SetRanges(block, whole[0].Ranges);
        }

        return divided;
    }

    static void MoveValidation(OpenXmlCompositeElement validation, string sheet, CellMovement movement)
    {
        var formulas = FormulasOf(validation);
        var ranges = RangesOf(validation);
        // Formulas that cannot be read stay as they are, in cells that move all the same.
        var found = RuleMovement.Parts(ranges, formulas.Select(_ => _.Text).ToList(), sheet, movement) ??
                    RuleMovement.Parts(ranges, [], sheet, movement);
        if (found is not { } parts)
        {
            foreach (var formula in formulas)
            {
                Rewrite(formula, movement, sheet);
            }

            return;
        }

        if (parts.Count == 0)
        {
            Prune(validation);
            return;
        }

        OpenXmlElement after = validation;
        foreach (var part in parts.Skip(1))
        {
            var copy = (OpenXmlCompositeElement) validation.CloneNode(true);
            WriteFormulas(FormulasOf(copy), part);
            SetRanges(copy, part.Ranges);
            validation.Parent!.InsertAfter(copy, after);
            after = copy;
        }

        WriteFormulas(formulas, parts[0]);
        SetRanges(validation, parts[0].Ranges);
    }

    // A rule's formulas, in order: the format's formula, the validation's formula1 and formula2, or the xm:f
    // of Excel 2010's forms of them.
    static List<OpenXmlLeafTextElement> FormulasOf(OpenXmlElement rule) =>
        rule.Descendants<OpenXmlLeafTextElement>()
            .Where(_ => _ is S.Formula or S.Formula1 or S.Formula2 or XM.Formula &&
                        _.Text.Length > 0)
            .ToList();

    static void WriteFormulas(List<OpenXmlLeafTextElement> formulas, RulePart part)
    {
        for (var index = 0; index < part.Formulas.Count; index++)
        {
            if (formulas[index].Text != part.Formulas[index])
            {
                formulas[index].Text = part.Formulas[index];
            }
        }
    }

    static string? RangesOf(OpenXmlElement holder) =>
        holder switch
        {
            S.ConditionalFormatting format => format.SequenceOfReferences?.InnerText,
            S.DataValidation validation => validation.SequenceOfReferences?.InnerText,
            _ => holder.GetFirstChild<XM.ReferenceSequence>()?.Text
        };

    static void SetRanges(OpenXmlCompositeElement holder, string ranges)
    {
        if (RangesOf(holder) == ranges)
        {
            return;
        }

        switch (holder)
        {
            case S.ConditionalFormatting format:
                format.SequenceOfReferences = new()
                {
                    InnerText = ranges
                };
                break;
            case S.DataValidation validation:
                validation.SequenceOfReferences = new()
                {
                    InnerText = ranges
                };
                break;
            default:
                if (holder.GetFirstChild<XM.ReferenceSequence>() is { } sequence)
                {
                    sequence.Text = ranges;
                }
                else
                {
                    holder.AppendChild(new XM.ReferenceSequence(ranges));
                }

                break;
        }
    }
}
