/// <summary>
/// Tests for the formatting of a list item's marker in the HTML export. A browser draws the
/// marker in the item's own font, size and colour, so the marker's formatting goes on the
/// <c>&lt;li&gt;</c> and the runs inside carry only what differs from it.
/// </summary>
public class HtmlListMarkerExportTests
{
    static string Export(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new()
        {
            EmitDocument = false
        });

    static ParagraphElement Item(string marker, NumberingInfo? numbering = null, params Run[] runs) =>
        new()
        {
            Runs = runs,
            Properties = new()
            {
                LeftIndentPoints = 36,
                Numbering = numbering ?? new()
                {
                    Text = marker
                }
            }
        };

    /// <summary>
    /// business-plans/08 numbers its 20pt bold green section headings. The number took the body's
    /// 11pt black beside them; it is set as the paragraph's first run is, and the run then repeats
    /// none of it.
    /// </summary>
    [Test]
    public async Task NumberedItem_TakesItsFirstRunsWeightColourAndSize()
    {
        var html = Export(Item("1.", null, TextRun("Summary", bold: true, color: "107D5F", fontSize: 20)));

        await Assert.That(html).Contains("<li style=\"font-weight: bold; color: #107d5f; font-size: 20pt\">Summary</li>");
    }

    /// <summary>A run that differs from its item's marker says so, black included.</summary>
    [Test]
    public async Task RunsThatDifferFromTheMarker_CarryTheirOwnFormatting()
    {
        var html = Export(Item(
            "1.",
            null,
            TextRun("Label: ", bold: true, color: "107D5F"),
            TextRun("plain black text")));

        await Assert.That(html).Contains("<li style=\"font-weight: bold; color: #107d5f\">Label: <span style=\"font-weight: normal; color: #000000;\">plain black text</span></li>");
    }

    /// <summary>
    /// The numbering level's own colour and size win over the first run's (resumes/10's accent
    /// bullets, business-plans/12's SWOT bullets), and the text keeps its own.
    /// </summary>
    [Test]
    public async Task LevelColourAndSize_WinOverTheFirstRuns()
    {
        var numbering = new NumberingInfo
        {
            Text = "•",
            FontFamily = "Symbol",
            ColorHex = "AB0F1B",
            FontSizePoints = 14
        };
        var html = Export(Item("•", numbering, TextRun("Project management", fontSize: 10)));

        await Assert.That(html).Contains("<li style=\"color: #ab0f1b; font-size: 14pt\"><span style=\"color: #000000; font-size: 10pt;\">Project management</span></li>");
    }

    /// <summary>
    /// A glyph bullet is drawn from the bullet face whatever the text's, so it takes neither the
    /// first run's weight nor its family; the run keeps its <c>&lt;strong&gt;</c>.
    /// </summary>
    [Test]
    public async Task GlyphBullet_TakesNeitherWeightNorFamily()
    {
        var numbering = new NumberingInfo
        {
            Text = "•",
            FontFamily = "Symbol"
        };
        var html = Export(Item("•", numbering, TextRun("Opportunity:", bold: true)));

        await Assert.That(html).Contains("<li><strong>Opportunity:</strong></li>");
    }

    /// <summary>An item in the body's own formatting stays a bare <c>&lt;li&gt;</c>.</summary>
    [Test]
    public async Task ItemInTheBodysFormatting_IsBare()
    {
        var html = Export(Item("1.", null, TextRun("plain")));

        await Assert.That(html).Contains("<li>plain</li>");
    }

    /// <summary>
    /// A nested list sits inside its parent's <c>&lt;li&gt;</c> and inherits what that set, so a
    /// child states its own formatting against the parent's, not the body's.
    /// </summary>
    [Test]
    public async Task NestedItem_StatesItsFormattingAgainstItsParents()
    {
        var html = Export(
            LevelItem(0, TextRun("Parent", color: "107D5F", fontSize: 20)),
            LevelItem(1, TextRun("Same as parent", color: "107D5F", fontSize: 20)),
            LevelItem(1, TextRun("Body text")));

        await Assert.That(html).Contains("<li style=\"color: #107d5f; font-size: 20pt\">Parent");
        await Assert.That(html).Contains("<li>Same as parent</li>");
        await Assert.That(html).Contains("<li style=\"color: #000000; font-size: 11pt\">Body text</li>");
    }

    static ParagraphElement LevelItem(int level, params Run[] runs) =>
        Item("1.", new()
        {
            Text = "1.",
            Level = level
        }, runs);

    static ParagraphElement Counted(string text, string counter, ListNumberFormat format = ListNumberFormat.Decimal) =>
        Item(text, new()
        {
            Text = text,
            LevelNumber = counter,
            Format = format
        }, TextRun("item"));

    /// <summary>
    /// An &lt;ol&gt; draws its counter and a period. A marker that reads any other way — a
    /// multilevel number, a word before it, a bracket after it, a leading zero — is written as
    /// it reads.
    /// </summary>
    [Test]
    [Arguments("2.1", "1")]
    [Arguments("Step 3", "3")]
    [Arguments("a)", "a")]
    [Arguments("07.", "07")]
    public async Task AMarkerTheCounterCannotDraw_IsWrittenAsItReads(string text, string counter)
    {
        var html = Export(Counted(text, counter));

        await Assert.That(html).Contains($"""<li style="list-style-type: '{text} '">item</li>""");
    }

    /// <summary>
    /// A list item is a paragraph: a centred, shaded, bordered one keeps all three, and the
    /// spacing Word leaves round it.
    /// </summary>
    [Test]
    public async Task AnItem_KeepsItsParagraphsFormatting()
    {
        var item = Item("•", null, TextRun("item"));
        var html = Export(new ParagraphElement
        {
            Runs = item.Runs,
            Properties = item.Properties with
            {
                Alignment = TextAlignment.Center,
                BackgroundColorHex = "FFFF00",
                SpacingAfterPoints = 6
            }
        });

        await Assert.That(html).Contains("""<li style="margin-bottom: 6pt; text-align: center; background-color: #ffff00">item</li>""");
    }

    /// <summary>
    /// Items with contextual spacing (Word's List Paragraph) leave none between them, as two
    /// paragraphs of one style do.
    /// </summary>
    [Test]
    public async Task ContextualSpacing_LeavesNoneBetweenItems()
    {
        static ParagraphElement Spaced(string text)
        {
            var item = Item("•", null, TextRun(text));
            return new()
            {
                Runs = item.Runs,
                Properties = item.Properties with
                {
                    StyleId = "ListParagraph",
                    SpacingAfterPoints = 8,
                    ContextualSpacing = true
                }
            };
        }

        var html = Export(Spaced("one"), Spaced("two"));

        await Assert.That(html).Contains("<li>one</li>");
        await Assert.That(html).Contains("""<li style="margin-bottom: 8pt">two</li>""");
    }

    [Test]
    public async Task AMarkerTheCounterDraws_IsTheCounters()
    {
        var html = Export(Counted("iv.", "iv", ListNumberFormat.LowerRoman), Counted("v.", "v", ListNumberFormat.LowerRoman));

        await Assert.That(html).Contains("""<ol style="list-style-type: lower-roman" start="4">""");
        await Assert.That(html).Contains("<li>item</li>");
    }

    /// <summary>
    /// CSS counts in letters as a spreadsheet names its columns, "ab" after "aa", where Word writes "bb",
    /// and its Roman numerals stop at 3,999. The list starts at the number all the same.
    /// </summary>
    [Test]
    [Arguments("bb", nameof(ListNumberFormat.LowerLetter), "lower-alpha", 28)]
    [Arguments("AAA", nameof(ListNumberFormat.UpperLetter), "upper-alpha", 53)]
    [Arguments("mmmm", nameof(ListNumberFormat.LowerRoman), "lower-roman", 4000)]
    [Arguments("MMMMI", nameof(ListNumberFormat.UpperRoman), "upper-roman", 4001)]
    public async Task ANumberCssWritesOtherwise_IsWrittenAsItReads(string counter, string format, string style, int start)
    {
        var html = Export(Counted($"{counter}.", counter, Enum.Parse<ListNumberFormat>(format)));

        await Assert.That(html).Contains($"""<ol style="list-style-type: {style}" start="{start}">""");
        await Assert.That(html).Contains($"""<li style="list-style-type: '{counter}. '">item</li>""");
    }

    [Test]
    [Arguments("z", nameof(ListNumberFormat.LowerLetter), 26)]
    [Arguments("aa", nameof(ListNumberFormat.LowerLetter), 27)]
    [Arguments("AA", nameof(ListNumberFormat.UpperLetter), 27)]
    [Arguments("MMMCMXCIX", nameof(ListNumberFormat.UpperRoman), 3999)]
    public async Task TheLastNumberCssWritesAlike_IsTheCounters(string counter, string format, int start)
    {
        var html = Export(Counted($"{counter}.", counter, Enum.Parse<ListNumberFormat>(format)));

        await Assert.That(html).Contains($"start=\"{start}\"");
        await Assert.That(html).Contains("<li>item</li>");
    }

    /// <summary>
    /// A list starts at its level's own counter. Read off the whole marker, the letters of the word
    /// before it were the number.
    /// </summary>
    [Test]
    [Arguments("Appendix C.", "C", nameof(ListNumberFormat.UpperLetter))]
    [Arguments("Article III.", "III", nameof(ListNumberFormat.UpperRoman))]
    [Arguments("A.1.c", "c", nameof(ListNumberFormat.LowerLetter))]
    public async Task AMarkerWithWordsBeforeItsCounter_StartsAtTheCounter(string text, string counter, string format)
    {
        var html = Export(Counted(text, counter, Enum.Parse<ListNumberFormat>(format)));

        await Assert.That(html).Contains("start=\"3\"");
        await Assert.That(html).Contains($"""<li style="list-style-type: '{text} '">item</li>""");
    }

    /// <summary>A source that keeps no counter apart from the marker has it read off the marker.</summary>
    [Test]
    [Arguments("cc.", 29)]
    [Arguments("Appendix C.", 3)]
    public async Task AMarkerAlone_StartsAtTheLettersInIt(string text, int start)
    {
        var html = Export(Item(text, new()
        {
            Text = text,
            Format = ListNumberFormat.LowerLetter
        }, TextRun("item")));

        await Assert.That(html).Contains($"start=\"{start}\"");
    }
}
