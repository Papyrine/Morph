using System.Security.Cryptography;
using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using XM = DocumentFormat.OpenXml.Office.Excel;

static partial class WorkbookEditor
{
    /// <summary>
    /// The conditional formats and validations on every sheet, Excel 2010's forms of both included, after an
    /// edit that moves cells: where each stands and what its formulas read (<see cref="RuleMovement"/>). One
    /// whose cells no longer read alike is written as several, each a rule of its own, in the place the one
    /// had among the rest; cells that moved to another sheet take their rules there.
    /// </summary>
    static void MoveRules(SpreadsheetDocument document, CellMovement movement)
    {
        var sheets = Sheets(document).ToList();
        // Put on their new sheets once every sheet's own rules have been moved, or they would be moved twice.
        var landed = new List<(string Sheet, OpenXmlCompositeElement Rule)>();
        foreach (var (worksheet, name) in sheets)
        {
            var divided = false;
            foreach (var format in worksheet.Elements<S.ConditionalFormatting>().ToList())
            {
                divided |= MoveFormats(format, format.Elements<S.ConditionalFormattingRule>().ToList(), name, movement, landed);
            }

            foreach (var format in worksheet.Descendants<X14.ConditionalFormatting>().ToList())
            {
                divided |= MoveFormats(format, format.Elements<X14.ConditionalFormattingRule>().ToList(), name, movement, landed);
            }

            if (divided)
            {
                NumberFormats(worksheet);
            }

            // The points of a colour scale, a data bar or an icon set, which can only name fixed cells.
            foreach (var point in worksheet.Descendants<S.ConditionalFormatValueObject>())
            {
                if (point.Val?.Value is {Length: > 0} value &&
                    movement.Formula(value, name) is var moved &&
                    moved != value)
                {
                    point.Val = moved;
                }
            }

            foreach (var validation in worksheet.Descendants<S.DataValidation>().ToList())
            {
                MoveValidation(validation, name, movement, landed);
            }

            foreach (var validation in worksheet.Descendants<X14.DataValidation>().ToList())
            {
                MoveValidation(validation, name, movement, landed);
            }
        }

        foreach (var (sheet, rule) in landed)
        {
            Land(sheets.First(_ => _.Name == sheet).Worksheet, rule);
        }

        foreach (var (worksheet, name) in sheets)
        {
            // Once they are all there, or each would come before the one ahead of it.
            if (landed.Any(_ => _.Sheet == name))
            {
                NumberFormats(worksheet);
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

    // A rule put on the sheet its cells moved to: a format ahead of the sheet's own, as pasted formats are.
    static void Land(S.Worksheet worksheet, OpenXmlCompositeElement rule)
    {
        switch (rule)
        {
            case S.ConditionalFormatting:
                if (worksheet.Elements<S.ConditionalFormatting>().LastOrDefault() is { } last)
                {
                    worksheet.InsertAfter(rule, last);
                }
                else
                {
                    worksheet.AddChild(rule);
                }

                break;
            case X14.ConditionalFormatting:
                Extension<X14.ConditionalFormattings>(worksheet, "{78C0D931-6437-407d-A8EE-F0AAD7539E65}").AppendChild(rule);
                break;
            case S.DataValidation:
                if (worksheet.GetFirstChild<S.DataValidations>() is not { } validations)
                {
                    validations = new();
                    worksheet.AddChild(validations);
                }

                validations.AppendChild(rule);
                return;
            default:
                Extension<X14.DataValidations>(worksheet, "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}").AppendChild(rule);
                return;
        }

        foreach (var priority in rule.Elements().Select(Priority).OfType<Int32Value>())
        {
            priority.Value -= int.MaxValue / 2;
        }
    }

    // The list of Excel 2010's rules a sheet keeps in an extension, made if it has none.
    static T Extension<T>(S.Worksheet worksheet, string uri)
        where T : OpenXmlCompositeElement, new()
    {
        if (worksheet.Descendants<T>().FirstOrDefault() is { } existing)
        {
            return existing;
        }

        if (worksheet.GetFirstChild<S.WorksheetExtensionList>() is not { } extensions)
        {
            extensions = new();
            worksheet.AddChild(extensions);
        }

        var made = new T();
        var extension = new S.WorksheetExtension(made)
        {
            Uri = uri
        };
        extension.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
        extensions.AppendChild(extension);
        return made;
    }

    static Int32Value? Priority(OpenXmlElement element) =>
        element switch
        {
            S.ConditionalFormattingRule rule => rule.Priority,
            X14.ConditionalFormattingRule rule => rule.Priority,
            _ => null
        };

    // No two of a sheet's conditional formats may have one priority, which says which of them wins: those
    // that share one are numbered on from it, and the rest no further than they have to be.
    static void NumberFormats(S.Worksheet worksheet)
    {
        var priorities = worksheet.Descendants()
            .Select(Priority)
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
    // of one that does not is a block of its own after it, or on the sheet its cells moved to. Whether any rule
    // was divided.
    static bool MoveFormats(
        OpenXmlCompositeElement block,
        IReadOnlyList<OpenXmlElement> rules,
        string sheet,
        CellMovement movement,
        List<(string Sheet, OpenXmlCompositeElement Rule)> landed)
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
        var staying = whole.FirstOrDefault(_ => _.Sheet == null)?.Ranges;
        OpenXmlElement after = block;
        foreach (var rule in rules)
        {
            var formulas = FormulasOf(rule);
            // Formulas that cannot be read stay as they are, in cells that move all the same.
            var parts = RuleMovement.Parts(ranges, formulas.Select(_ => _.Text).ToList(), sheet, movement) ??
                        whole.ToList();
            foreach (var part in parts)
            {
                if (part.Sheet is { } target)
                {
                    landed.Add((target, Block(rule, part)));
                }
            }

            parts.RemoveAll(_ => _.Sheet != null);
            if (parts is [var only] &&
                only.Ranges == staying)
            {
                WriteFormulas(formulas, only);
                continue;
            }

            foreach (var part in parts)
            {
                var copy = Block(rule, part);
                block.Parent!.InsertAfter(copy, after);
                after = copy;
                divided = true;
            }

            rule.Remove();
        }

        if (rules.All(_ => _.Parent == null) ||
            staying == null)
        {
            Prune(block);
        }
        else
        {
            SetRanges(block, staying);
        }

        return divided;

        OpenXmlCompositeElement Block(OpenXmlElement rule, RulePart part)
        {
            var copy = (OpenXmlCompositeElement) block.CloneNode(false);
            var own = rule.CloneNode(true);
            Rename(own, part.Sheet);
            WriteFormulas(FormulasOf(own), part);
            copy.AppendChild(own);
            SetRanges(copy, part.Ranges);
            return copy;
        }
    }

    // No two rules may share an id. One divided on its own sheet needs none; the two halves of a data bar, the
    // one of Excel 2007 and the one of 2010, are joined by it, and take the same new one where they land.
    static void Rename(OpenXmlElement rule, string? sheet)
    {
        if (rule is X14.ConditionalFormattingRule {Id.Value: { } id} named)
        {
            named.Id = null;
            if (sheet != null)
            {
                named.Id = Landed(id);
            }

            return;
        }

        if (sheet == null)
        {
            return;
        }

        foreach (var joined in rule.Descendants<X14.Id>())
        {
            joined.Text = Landed(joined.Text);
        }

        string Landed(string old) =>
            new Guid(MD5.HashData(Encoding.UTF8.GetBytes($"{old} on {sheet}"))).ToString("B").ToUpperInvariant();
    }

    static void MoveValidation(OpenXmlCompositeElement validation, string sheet, CellMovement movement, List<(string Sheet, OpenXmlCompositeElement Rule)> landed)
    {
        var formulas = FormulasOf(validation);
        var ranges = RangesOf(validation);
        // Formulas that cannot be read stay as they are, in cells that move all the same.
        var found = RuleMovement.Parts(ranges, formulas.Select(_ => _.Text).ToList(), sheet, movement, true) ??
                    RuleMovement.Parts(ranges, [], sheet, movement, true);
        if (found is not { } parts)
        {
            foreach (var formula in formulas)
            {
                Rewrite(formula, movement, sheet);
            }

            return;
        }

        foreach (var part in parts)
        {
            if (part.Sheet is { } target)
            {
                landed.Add((target, Copy(part)));
            }
        }

        parts.RemoveAll(_ => _.Sheet != null);
        if (parts.Count == 0)
        {
            Prune(validation);
            return;
        }

        OpenXmlElement after = validation;
        foreach (var part in parts.Skip(1))
        {
            var copy = Copy(part);
            validation.Parent!.InsertAfter(copy, after);
            after = copy;
        }

        WriteFormulas(formulas, parts[0]);
        SetRanges(validation, parts[0].Ranges);

        OpenXmlCompositeElement Copy(RulePart part)
        {
            var copy = (OpenXmlCompositeElement) validation.CloneNode(true);
            WriteFormulas(FormulasOf(copy), part);
            SetRanges(copy, part.Ranges);
            return copy;
        }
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
