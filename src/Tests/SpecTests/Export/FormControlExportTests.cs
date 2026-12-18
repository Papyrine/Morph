// Morph has its own Run and Paragraph in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;
using W14 = DocumentFormat.OpenXml.Office2010.Word;

/// <summary>
/// With <see cref="HtmlExportOptions.WriteFormControls"/>, a checkbox, drop-down, combo box or date
/// content control, and a legacy checkbox, text or drop-down form field, is written as the disabled form element it is,
/// once for all the runs that show its value. Without, each is the text Word prints.
/// </summary>
public class FormControlExportTests
{
    static MemoryStream Package(params OpenXmlElement[] children)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(new W.Body(new W.Paragraph(children)));
        }

        stream.Position = 0;
        return stream;
    }

    static W.SdtRun Control(OpenXmlElement kind, string title, params string[] shown) =>
        new(
            new W.SdtProperties(new W.SdtAlias
            {
                Val = title
            }, kind),
            new W.SdtContentRun(shown.Select(_ => new W.Run(new W.Text(_))).ToArray<OpenXmlElement>()));

    static W.SdtRun CheckBox(bool ticked) =>
        Control(
            new W14.SdtContentCheckBox(new W14.Checked
            {
                Val = ticked ? W14.OnOffValues.One : W14.OnOffValues.Zero
            }),
            "Agree",
            ticked ? "☒" : "☐");

    static W.SdtRun DropDown(params string[] shown) =>
        Control(
            new W.SdtContentDropDownList(
                new W.ListItem
                {
                    DisplayText = "Small",
                    Value = "S"
                },
                new W.ListItem
                {
                    DisplayText = "Medium",
                    Value = "M"
                },
                new W.ListItem
                {
                    DisplayText = "Large",
                    Value = "L"
                }),
            "Size",
            shown);

    static W.SdtRun ComboBox() =>
        Control(
            new W.SdtContentComboBox(
                new W.ListItem
                {
                    DisplayText = "Red",
                    Value = "R"
                },
                new W.ListItem
                {
                    DisplayText = "Blue",
                    Value = "B"
                }),
            "Colour",
            "Teal");

    static W.SdtRun Date(DateTime? date) =>
        Control(
            date == null
                ? new W.SdtContentDate(new W.DateFormat
                {
                    Val = "d/MM/yyyy"
                })
                : new W.SdtContentDate(new W.DateFormat
                {
                    Val = "d/MM/yyyy"
                })
                {
                    FullDate = date.Value
                },
            "When",
            "15/06/2025");

    static OpenXmlElement[] LegacyCheckBox(bool ticked) =>
    [
        new W.Run(new W.FieldChar(new W.FormFieldData(new W.CheckBox(new W.AutomaticallySizeFormField(), new W.Checked
        {
            Val = ticked
        })))
        {
            FieldCharType = W.FieldCharValues.Begin
        }),
        new W.Run(new W.FieldCode(" FORMCHECKBOX ")),
        new W.Run(new W.FieldChar
        {
            FieldCharType = W.FieldCharValues.End
        })
    ];

    // A legacy field: begin (with its ffData), instruction, separate, its cached result, end.
    static OpenXmlElement[] LegacyField(W.FormFieldData data, string instruction, params string[] shown) =>
    [
        new W.Run(new W.FieldChar(data)
        {
            FieldCharType = W.FieldCharValues.Begin
        }),
        new W.Run(new W.FieldCode(instruction)),
        new W.Run(new W.FieldChar
        {
            FieldCharType = W.FieldCharValues.Separate
        }),
        .. shown.Select(_ => new W.Run(
            new W.Text(_)
            {
                Space = SpaceProcessingModeValues.Preserve
            })),
        new W.Run(new W.FieldChar
        {
            FieldCharType = W.FieldCharValues.End
        })
    ];

    static OpenXmlElement[] LegacyText(params string[] shown) =>
        LegacyField(
            new(
                new W.FormFieldName
                {
                    Val = "Name"
                },
                new W.TextInput()),
            " FORMTEXT ",
            shown);

    static OpenXmlElement[] LegacyDropDown(string shown) =>
        LegacyField(
            new(
                new W.FormFieldName
                {
                    Val = "Size"
                },
                new W.DropDownListFormField(
                    new W.DropDownListSelection
                    {
                        Val = 1
                    },
                    new W.ListEntryFormField
                    {
                        Val = "Small"
                    },
                    new W.ListEntryFormField
                    {
                        Val = "Medium"
                    },
                    new W.ListEntryFormField
                    {
                        Val = "Large"
                    })),
            " FORMDROPDOWN ",
            shown);

    static string Html(MemoryStream package, bool writeFormControls = true) =>
        DocumentConverter.ConvertToHtml(
            package,
            new()
            {
                EmitDocument = false,
                WriteFormControls = writeFormControls
            });

    static int Count(string html, string text) =>
        html.Split(text).Length - 1;

    [Test]
    public async Task ACheckBox_IsADisabledCheckbox()
    {
        var html = Html(Package(CheckBox(true), new W.Run(new W.Text(" I agree"))));

        await Assert.That(html).Contains("<input type=\"checkbox\" disabled checked aria-label=\"Agree\">");
        await Assert.That(html).DoesNotContain("☒");
        await Assert.That(html).Contains("I agree");
    }

    [Test]
    public async Task AnUntickedCheckBox_IsNotChecked() =>
        await Assert.That(Html(Package(CheckBox(false)))).Contains("<input type=\"checkbox\" disabled aria-label=\"Agree\">");

    [Test]
    public async Task ADropDown_IsASelectWithItsChoiceChosen()
    {
        var html = Html(Package(DropDown("Medium")));

        await Assert.That(html).Contains("<select disabled aria-label=\"Size\"><option>Small</option><option selected>Medium</option><option>Large</option></select>");
    }

    [Test]
    public async Task ADropDownShowingNoItem_ShowsWhatItShows()
    {
        var html = Html(Package(DropDown("Choose an item.")));

        await Assert.That(html).Contains("<option selected>Choose an item.</option><option>Small</option>");
    }

    [Test]
    public async Task AControlOfSeveralRuns_IsWrittenOnce()
    {
        var html = Html(Package(DropDown("Med", "ium")));

        await Assert.That(Count(html, "<select")).IsEqualTo(1);
        await Assert.That(html).Contains("<option selected>Medium</option>");
    }

    [Test]
    public async Task TwoControlsSideBySide_AreTwo()
    {
        var html = Html(Package(CheckBox(true), CheckBox(false)));

        await Assert.That(Count(html, "<input type=\"checkbox\"")).IsEqualTo(2);
    }

    [Test]
    public async Task AComboBox_IsAnInputWithItsChoices()
    {
        var html = Html(Package(ComboBox()));

        await Assert.That(html).Contains("<input type=\"text\" disabled value=\"Teal\" list=\"morph-choices-1\" aria-label=\"Colour\"><datalist id=\"morph-choices-1\"><option value=\"Red\"></option><option value=\"Blue\"></option></datalist>");
    }

    [Test]
    public async Task ADate_IsADateInput() =>
        await Assert.That(Html(Package(Date(new DateTime(2025, 6, 15))))).Contains("<input type=\"date\" disabled value=\"2025-06-15\" aria-label=\"When\">");

    [Test]
    public async Task ADateWithoutItsDate_IsItsText()
    {
        var html = Html(Package(Date(null)));

        await Assert.That(html).DoesNotContain("<input");
        await Assert.That(html).Contains("15/06/2025");
    }

    [Test]
    public async Task ALegacyCheckBox_IsADisabledCheckbox()
    {
        var html = Html(Package(LegacyCheckBox(true)));

        await Assert.That(html).Contains("<input type=\"checkbox\" disabled checked>");
        await Assert.That(html).DoesNotContain("☒");
    }

    [Test]
    public async Task TurnedOff_EachIsItsText()
    {
        var html = Html(Package([CheckBox(true), DropDown("Medium"), .. LegacyCheckBox(false)]), writeFormControls: false);

        await Assert.That(html).DoesNotContain("<input");
        await Assert.That(html).DoesNotContain("<select");
        await Assert.That(html).Contains("☒");
        await Assert.That(html).Contains("Medium");
        await Assert.That(html).Contains("☐");
    }

    [Test]
    public async Task ALegacyTextField_IsADisabledTextInput_OnceForItsRuns()
    {
        var html = Html(Package([
            new W.Run(
                new W.Text("Name: ")
                {
                    Space = SpaceProcessingModeValues.Preserve
                }),
            .. LegacyText("Ada ", "Lovelace"),
            new W.Run(new W.Text("."))
        ]));

        await Assert.That(html).Contains("<input type=\"text\" disabled value=\"Ada Lovelace\" size=\"12\">");
        await Assert.That(Count(html, "<input")).IsEqualTo(1);
        await Assert.That(html).DoesNotContain(">Ada ");
        await Assert.That(html.IndexOf("Name:", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<input", StringComparison.Ordinal));
        await Assert.That(html.IndexOf("<input", StringComparison.Ordinal)).IsLessThan(html.LastIndexOf('.'));
    }

    [Test]
    public async Task ALegacyDropDown_IsADisabledSelect_WithItsChoiceChosen()
    {
        var html = Html(Package(LegacyDropDown("Medium")));

        await Assert.That(html).Contains("<select disabled><option>Small</option><option selected>Medium</option><option>Large</option></select>");
    }

    [Test]
    public async Task TurnedOff_LegacyFieldsAreTheirText()
    {
        var html = Html(Package([.. LegacyText("Ada"), .. LegacyDropDown("Medium")]), writeFormControls: false);

        await Assert.That(html).DoesNotContain("<input");
        await Assert.That(html).DoesNotContain("<select");
        await Assert.That(html).Contains("Ada");
        await Assert.That(html).Contains("Medium");
    }

    [Test]
    public async Task AnEmptyDropDown_IsASelect()
    {
        var empty = new W.SdtRun(
            new W.SdtProperties(
                new W.SdtContentDropDownList(
                    new W.ListItem
                    {
                        DisplayText = "Small",
                        Value = "S"
                    },
                    new W.ListItem
                    {
                        DisplayText = "Large",
                        Value = "L"
                    })),
            new W.SdtContentRun());

        var html = Html(Package(empty));

        await Assert.That(html).Contains("<select disabled>");
        await Assert.That(html).Contains("<option>Large</option>");
    }
}
