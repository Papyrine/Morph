using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;
using OoxmlFieldCode = DocumentFormat.OpenXml.Wordprocessing.FieldCode;

/// <summary>
/// Reads complex fields: the field codes of the body and a legacy form field's
/// <c>w:ffData</c>.
/// </summary>
static class FieldParser
{
    /// <summary>
    /// The complex fields of a body's runs, read one run at a time in document order: a field's begin,
    /// its instruction, its separator, its cached result and its end stand in runs of their own.
    /// </summary>
    public sealed class ComplexFields
    {
        readonly Stack<StringBuilder> instructionStack = new();
        readonly Stack<StringBuilder> resultStack = new();
        readonly Stack<bool> inResult = new();

        public List<FieldCode> Codes { get; } = [];

        public void Read(OoxmlRun run)
        {
            foreach (var child in run.ChildElements)
            {
                switch (child)
                {
                    case FieldChar fc when fc.FieldCharType?.Value == FieldCharValues.Begin:
                        instructionStack.Push(new());
                        resultStack.Push(new());
                        inResult.Push(false);
                        break;

                    case OoxmlFieldCode instr when instructionStack.Count > 0:
                        if (!inResult.Peek())
                        {
                            instructionStack.Peek().Append(instr.Text);
                        }

                        break;

                    case FieldChar fc when fc.FieldCharType?.Value == FieldCharValues.Separate &&
                                           inResult.Count > 0:
                        inResult.Pop();
                        inResult.Push(true);
                        break;

                    case Text t when instructionStack.Count > 0 &&
                                     inResult.Peek():
                        resultStack.Peek().Append(t.Text.ReplaceSeparatorsWithSpace());
                        break;

                    case FieldChar fc when fc.FieldCharType?.Value == FieldCharValues.End &&
                                           instructionStack.Count > 0:
                        var instruction = instructionStack.Pop().TrimmedToString();
                        var resultText = resultStack.Pop().ToString();
                        inResult.Pop();
                        if (instruction.Length > 0)
                        {
                            Codes.Add(
                                new()
                                {
                                    Instruction = instruction,
                                    Result = resultText
                                });
                        }

                        break;
                }
            }
        }
    }

    public static IReadOnlyList<FieldCode> ExtractFieldCodes(BodyScan scan)
    {
        var result = new List<FieldCode>(scan.Fields.Codes);

        // Legacy w:fldSimple (single-element field). The instruction lives in @w:instr and the
        // cached result is the descendant text.
        foreach (var simple in scan.SimpleFields)
        {
            var rawInstruction = simple.Instruction?.Value;
            if (!rawInstruction.TryTrim(out var instruction))
            {
                continue;
            }

            var resultText = string.Concat(simple.Descendants<Text>().Select(_ => _.Text));
            result.Add(
                new()
                {
                    Instruction = instruction,
                    Result = resultText
                });
        }

        return result;
    }

    /// <summary>
    /// Parses the legacy form field that a begin character of <paramref name="run"/> opens, if its
    /// FormFieldData says it is one.
    /// </summary>
    public static FormFieldElement? ParseFormField(FieldChar fieldChar, OoxmlRun run)
    {
        // Word nests w:ffData INSIDE the w:fldChar element (it is the field character's
        // payload, not a run sibling); tolerate both placements.
        var ffData = fieldChar.GetFirstChild<FormFieldData>() ?? run.GetFirstChild<FormFieldData>();
        if (ffData == null)
        {
            return null;
        }

        // Get common properties
        var nameElement = ffData.GetFirstChild<FormFieldName>();
        var name = nameElement?.Val?.Value;

        var enabledElement = ffData.GetFirstChild<Enabled>();
        var enabled = enabledElement?.Val?.Value != false;

        // Check for checkbox
        var checkbox = ffData.GetFirstChild<CheckBox>();
        if (checkbox != null)
        {
            // A box nobody has ticked or cleared since the form was made says only how it starts out. Word
            // draws that, whatever else w:default says once there is a w:checked (asked over COM, 36 boxes).
            var defaultChecked = checkbox.GetFirstChild<DefaultCheckBoxFormFieldState>().IsOn();
            var checkedElement = checkbox.GetFirstChild<Checked>();
            var sizeElement = checkbox.GetFirstChild<FormFieldSize>();

            var size = sizeElement?.Val.HalfPointsToPoints() ?? 0;

            return new CheckBoxFormFieldElement
            {
                Name = name,
                Enabled = enabled,
                Checked = checkedElement == null ? defaultChecked : checkedElement.IsOn(),
                DefaultChecked = defaultChecked,
                SizePoints = size
            };
        }

        // Check for text input
        var textInput = ffData.GetFirstChild<TextInput>();
        if (textInput != null)
        {
            var typeElement = textInput.GetFirstChild<TextBoxFormFieldType>();
            var defaultElement = textInput.GetFirstChild<DefaultTextBoxFormFieldString>();
            var maxLengthElement = textInput.GetFirstChild<MaxLength>();

            var textType = TextFormFieldType.Regular;
            if (typeElement?.Val?.HasValue == true)
            {
                var val = typeElement.Val.Value;
                if (val == TextBoxFormFieldValues.Number)
                {
                    textType = TextFormFieldType.Number;
                }
                else if (val == TextBoxFormFieldValues.Date)
                {
                    textType = TextFormFieldType.Date;
                }
                else if (val == TextBoxFormFieldValues.CurrentDate)
                {
                    textType = TextFormFieldType.CurrentDate;
                }
                else if (val == TextBoxFormFieldValues.CurrentTime)
                {
                    textType = TextFormFieldType.CurrentTime;
                }
                else if (val == TextBoxFormFieldValues.Calculated)
                {
                    textType = TextFormFieldType.Calculated;
                }
            }

            return new TextFormFieldElement
            {
                Name = name,
                Enabled = enabled,
                DefaultText = defaultElement?.Val?.Value,
                Value = defaultElement?.Val?.Value ?? "",
                MaxLength = maxLengthElement?.Val?.Value ?? 0,
                TextType = textType,
                // Default width
                WidthPoints = 100
            };
        }

        // Check for drop-down list
        var dropDown = ffData.GetFirstChild<DropDownListFormField>();
        if (dropDown != null)
        {
            var items = dropDown.Elements<ListEntryFormField>()
                .Select(li => li.Val?.Value ?? "")
                .ToList();

            var resultElement = dropDown.GetFirstChild<DropDownListSelection>();
            var selectedIndex = resultElement?.Val?.Value ?? 0;

            return new DropDownFormFieldElement
            {
                Name = name,
                Enabled = enabled,
                Items = items,
                SelectedIndex = selectedIndex,
                // Default width
                WidthPoints = 100
            };
        }

        return null;
    }
}
