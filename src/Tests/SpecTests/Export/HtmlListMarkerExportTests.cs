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

    static ParagraphElement Counted(string text, string counter, int number, ListNumberFormat format = ListNumberFormat.Decimal) =>
        Item(text, new()
        {
            Text = text,
            LevelNumber = counter,
            Number = number,
            Format = format
        }, TextRun("item"));

    /// <summary>
    /// An &lt;ol&gt; draws its counter and a period. A marker that reads any other way — a
    /// multilevel number, a word before it, a bracket after it, a leading zero — is written as
    /// it reads.
    /// </summary>
    [Test]
    [Arguments("2.1", "1", 1)]
    [Arguments("Step 3", "3", 3)]
    [Arguments("a)", "a", 1)]
    [Arguments("07.", "07", 7)]
    public async Task AMarkerTheCounterCannotDraw_IsWrittenAsItReads(string text, string counter, int number)
    {
        var html = Export(Counted(text, counter, number));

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
        var html = Export(Counted("iv.", "iv", 4, ListNumberFormat.LowerRoman), Counted("v.", "v", 5, ListNumberFormat.LowerRoman));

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
    [Arguments("a", nameof(ListNumberFormat.LowerLetter), "lower-alpha", 781)]
    [Arguments("mmmm", nameof(ListNumberFormat.LowerRoman), "lower-roman", 4000)]
    [Arguments("MMMMI", nameof(ListNumberFormat.UpperRoman), "upper-roman", 4001)]
    public async Task ANumberCssWritesOtherwise_IsWrittenAsItReads(string counter, string format, string style, int number)
    {
        var html = Export(Counted($"{counter}.", counter, number, Enum.Parse<ListNumberFormat>(format)));

        await Assert.That(html).Contains($"""<ol style="list-style-type: {style}" start="{number}">""");
        await Assert.That(html).Contains($"""<li style="list-style-type: '{counter}. '">item</li>""");
    }

    [Test]
    [Arguments("z", nameof(ListNumberFormat.LowerLetter), 26)]
    [Arguments("aa", nameof(ListNumberFormat.LowerLetter), 27)]
    [Arguments("AA", nameof(ListNumberFormat.UpperLetter), 27)]
    [Arguments("MMMCMXCIX", nameof(ListNumberFormat.UpperRoman), 3999)]
    [Arguments("0", nameof(ListNumberFormat.LowerLetter), 0)]
    [Arguments("0", nameof(ListNumberFormat.Decimal), 0)]
    public async Task ANumberCssWritesAlike_IsTheCounters(string counter, string format, int number)
    {
        var html = Export(Counted($"{counter}.", counter, number, Enum.Parse<ListNumberFormat>(format)));

        await Assert.That(html).Contains($"start=\"{number}\"");
        await Assert.That(html).Contains("<li>item</li>");
    }

    /// <summary>
    /// A list starts at its item's number, whatever stands round it. Read off the marker, the letters
    /// of the word before it were the number.
    /// </summary>
    [Test]
    [Arguments("Appendix C.", "C", nameof(ListNumberFormat.UpperLetter))]
    [Arguments("Article III.", "III", nameof(ListNumberFormat.UpperRoman))]
    [Arguments("A.1.c", "c", nameof(ListNumberFormat.LowerLetter))]
    [Arguments("Third", "Third", nameof(ListNumberFormat.Decimal))]
    public async Task AMarkerWithMoreThanItsCounter_StartsAtItsNumber(string text, string counter, string format)
    {
        var html = Export(Counted(text, counter, 3, Enum.Parse<ListNumberFormat>(format)));

        await Assert.That(html).Contains("start=\"3\"");
        await Assert.That(html).Contains($"""<li style="list-style-type: '{text} '">item</li>""");
    }

    static ParagraphElement Numbered(int number, string text, ListNumberFormat format = ListNumberFormat.Decimal)
    {
        var counter = format == ListNumberFormat.LowerLetter ? Numerals.Letters(number).ToLowerInvariant() : $"{number}";
        return Item($"{counter}.", new()
        {
            Text = $"{counter}.",
            LevelNumber = counter,
            Number = number,
            Format = format
        }, TextRun(text));
    }

    static ParagraphElement Bulleted(string glyph, string text) =>
        Item(glyph, null, TextRun(text));

    /// <summary>
    /// A list that follows another with nothing between them is a list of its own, with its own
    /// numbers. The two were one, and the second's items were numbered on from the first's.
    /// </summary>
    [Test]
    public async Task AListThatStartsAgain_IsAListOfItsOwn()
    {
        var html = Export(Numbered(1, "one"), Numbered(2, "two"), Numbered(1, "again"));

        await Assert.That(html).IsEqualTo(
            """
            <ol style="margin-bottom: 0">
              <li>one</li>
              <li>two</li>
            </ol>
            <ol>
              <li>again</li>
            </ol>

            """);
    }

    /// <summary>One after another of a single item each, all of which are numbered alike.</summary>
    [Test]
    public async Task AListOfOneItem_IsNotJoinedToTheNext()
    {
        var html = Export(Numbered(1, "one"), Numbered(1, "another"));

        await Assert.That(html).IsEqualTo(
            """
            <ol style="margin-bottom: 0">
              <li>one</li>
            </ol>
            <ol>
              <li>another</li>
            </ol>

            """);
    }

    /// <summary>A list counted another way than the one before it was counted as that was.</summary>
    [Test]
    public async Task AListCountedAnotherWay_IsAListOfItsOwn()
    {
        var html = Export(Numbered(1, "one"), Numbered(1, "a", ListNumberFormat.LowerLetter), Numbered(2, "b", ListNumberFormat.LowerLetter), Numbered(3, "three"));

        await Assert.That(html).IsEqualTo(
            """
            <ol style="margin-bottom: 0">
              <li>one</li>
            </ol>
            <ol style="list-style-type: lower-alpha; margin-bottom: 0">
              <li>a</li>
              <li>b</li>
            </ol>
            <ol start="3">
              <li>three</li>
            </ol>

            """);
    }

    /// <summary>A number passed over leaves one list, whose item says what it is.</summary>
    [Test]
    public async Task ANumberPassedOver_IsTheItemsValue()
    {
        var html = Export(Numbered(1, "one"), Numbered(5, "five"), Numbered(6, "six"));

        await Assert.That(html).IsEqualTo(
            """
            <ol>
              <li>one</li>
              <li value="5">five</li>
              <li>six</li>
            </ol>

            """);
    }

    /// <summary>The bullets of one list were drawn as those of the list before it.</summary>
    [Test]
    public async Task AListWithAnotherBullet_IsAListOfItsOwn()
    {
        var html = Export(Bulleted("•", "dot"), Bulleted("•", "dot too"), Bulleted("▪", "square"));

        await Assert.That(html).IsEqualTo(
            """
            <ul style="list-style-type: disc; margin-bottom: 0">
              <li>dot</li>
              <li>dot too</li>
            </ul>
            <ul style="list-style-type: '▪ '">
              <li>square</li>
            </ul>

            """);
    }

    /// <summary>
    /// A number without a full stop or a bracket after it, and in no figures, was taken for a bullet, and
    /// every item had the first one's.
    /// </summary>
    [Test]
    public async Task ANumberWithNothingAfterIt_IsNoBullet()
    {
        var html = Export(Counted("I", "I", 1, ListNumberFormat.UpperRoman), Counted("II", "II", 2, ListNumberFormat.UpperRoman));

        await Assert.That(html).IsEqualTo(
            """
            <ol style="list-style-type: upper-roman">
              <li style="list-style-type: 'I '">item</li>
              <li style="list-style-type: 'II '">item</li>
            </ol>

            """);
    }

    /// <summary>Lists inside an item are kept apart as those outside one are.</summary>
    [Test]
    public async Task ListsInsideAnItem_AreKeptApart()
    {
        static ParagraphElement At(int level, int number, string text) =>
            Item($"{number}.", new()
            {
                Text = $"{number}.",
                LevelNumber = $"{number}",
                Number = number,
                Level = level
            }, TextRun(text));

        var html = Export(At(0, 1, "outer"), At(1, 1, "first"), At(1, 1, "second"), At(0, 2, "outer two"));

        await Assert.That(html).IsEqualTo(
            """
            <ol>
              <li>outer
                <ol style="margin-bottom: 0">
                  <li>first</li>
                </ol>
                <ol>
                  <li>second</li>
                </ol>
              </li>
              <li>outer two</li>
            </ol>

            """);
    }
}
