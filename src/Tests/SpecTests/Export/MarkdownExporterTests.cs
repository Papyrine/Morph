/// <summary>
/// Low-level tests for <see cref="MarkdownExporter"/>. Output is snapshotted.
/// </summary>
public class MarkdownExporterTests
{
    [Test]
    public Task Paragraph()
    {
        var export = MarkdownExporter.Export(Doc(Para(TextRun("Hello world"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                Hello world

                """);
    }

    [Test]
    public Task Headings()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Heading(1, "Title"),
                Heading(2, "Section"),
                Heading(3, "Subsection")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                # Title

                ## Section

                ### Subsection

                """);
    }

    [Test]
    public Task TitleAndSubtitleBecomeHeadings()
    {
        // Word's Title / Subtitle styles have no heading level of their own; they map to # / ##
        // so the document's own title outranks the section headings below it.
        var export = MarkdownExporter.Export(
            Doc(
                Styled("Title", "My Document"),
                Styled("Subtitle", "A subtitle"),
                Heading(1, "First Section")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                # My Document

                ## A subtitle

                # First Section

                """);
    }

    [Test]
    public Task QuoteBecomesBlockQuote()
    {
        // Consecutive Quote-styled paragraphs collapse into one "> " block quote, separated by a
        // bare ">" line; surrounding body paragraphs stay outside it.
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("Intro")),
                Styled("Quote", TextRun("First quoted line.", italic: true)),
                Styled("Quote", TextRun("Second quoted line.", italic: true)),
                Para(TextRun("Outro"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                Intro

                > *First quoted line.*
                >
                > *Second quoted line.*

                Outro

                """);
    }

    [Test]
    public Task InlineFormatting()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(
                    TextRun("normal "),
                    TextRun("bold", bold: true),
                    TextRun(" "),
                    TextRun("italic", italic: true),
                    TextRun(" "),
                    TextRun("under", underline: true),
                    TextRun(" "),
                    TextRun("struck", strike: true))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                normal **bold** *italic* <u>under</u> ~~struck~~

                """);
    }

    [Test]
    public Task BoldItalicCombined()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("both", bold: true, italic: true))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                ***both***

                """);
    }

    [Test]
    public Task SuperAndSubscript()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(
                    TextRun("E = mc"),
                    TextRun("2", vertical: VerticalRunAlignment.Superscript),
                    TextRun(" and H"),
                    TextRun("2", vertical: VerticalRunAlignment.Subscript),
                    TextRun("O"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                E = mc<sup>2</sup> and H<sub>2</sub>O

                """);
    }

    [Test]
    public Task EscapesMarkdownSpecials()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("a * b _ c [d] `code`"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                a \* b \_ c \[d\] \`code\`

                """);
    }

    [Test]
    public Task TrailingSpacesStayOutsideEmphasis()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(
                    TextRun("lead "),
                    TextRun("bold ", bold: true),
                    TextRun("tail"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                lead **bold** tail

                """);
    }

    [Test]
    public Task Hyperlink()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(
                    TextRun("see "),
                    TextRun("the docs", url: "https://example.com/docs"),
                    TextRun(" now"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                see [the docs](https://example.com/docs) now

                """);
    }

    [Test]
    public Task UnorderedList()
    {
        var export = MarkdownExporter.Export(
            Doc(
                ListItem("•", 18, "first"),
                ListItem("•", 18, "second")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                - first
                - second

                """);
    }

    [Test]
    public Task OrderedList()
    {
        var export = MarkdownExporter.Export(
            Doc(
                ListItem("1.", 18, "one"),
                ListItem("2.", 18, "two")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                1. one
                2. two

                """);
    }

    [Test]
    public Task NestedList()
    {
        var export = MarkdownExporter.Export(
            Doc(
                ListItem("1.", 18, "outer one"),
                ListItem("•", 54, "inner bullet"),
                ListItem("2.", 18, "outer two")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                1. outer one
                    - inner bullet
                2. outer two

                """);
    }

    [Test]
    public Task TableWithHeader()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Table(
                    Row(header: true, "Name", "Value"),
                    Row(header: false, "alpha", "1"),
                    Row(header: false, "beta", "2"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                | Name | Value |
                | --- | --- |
                | alpha | 1 |
                | beta | 2 |

                """);
    }

    [Test]
    public Task ListInTableCell()
    {
        // A pipe-table cell cannot hold a real Markdown list, so list paragraphs keep their
        // markers as literal text — "• item" / "1. item" — joined with <br> like any other
        // cell paragraphs.
        var cell = new TableCell
        {
            Content =
            [
                ListItem("•", 18, "first"),
                ListItem("•", 18, "second"),
                ListItem("1.", 18, "ordered")
            ]
        };
        var export = MarkdownExporter.Export(
            Doc(
                Table(
                    new TableRow
                    {
                        Cells = [cell]
                    })));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                | • first<br>• second<br>1. ordered |
                | --- |

                """);
    }

    [Test]
    public Task TableEscapesPipes()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Table(
                    Row(header: true, "a|b", "c"),
                    Row(header: false, "d", "e|f"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                | a\|b | c |
                | --- | --- |
                | d | e\|f |

                """);
    }

    [Test]
    public Task ImageAltText()
    {
        // wp:docPr/@descr becomes the ![alt]; brackets in the alt are escaped so they can't
        // unbalance the ![...] span.
        var export = MarkdownExporter.Export(
            Doc(new ImageElement
            {
                ImageData = [1, 2, 3],
                ContentType = "image/png",
                WidthPoints = 24,
                HeightPoints = 12,
                Description = "A logo [PNG]"
            }));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                ![A logo \[PNG\]](data:image/png;base64,AQID)

                """);
    }

    [Test]
    public Task FootnotesAndEndnotes()
    {
        // Footnote and endnote citations both become GFM "[^n]" markers, numbered together in
        // reference order (footnote id 1 -> 1, endnote id 1 -> 2 despite the id clash), with the
        // definitions collected after the body.
        var document = new ParsedDocument
        {
            PageSettings = new(),
            Elements =
            [
                Para(TextRun("See note "), FootnoteRef("1"), TextRun(" and "), EndnoteRef("1"), TextRun(".")),
                Para(TextRun("Reuse "), FootnoteRef("1"), TextRun(" here."))
            ],
            Footnotes =
            [
                new()
                {
                    Id = "1",
                    Text = "The footnote body."
                }
            ],
            Endnotes =
            [
                new()
                {
                    Id = "1",
                    Text = "The endnote body."
                }
            ]
        };
        return Verify(MarkdownExporter.Export(document), extension: "md")
            .Snapshot(
                """
                See note [^1] and [^2].

                Reuse [^1] here.

                [^1]: The footnote body.

                [^2]: The endnote body.

                """);
    }

    [Test]
    public Task HorizontalRule()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("above")),
                new HorizontalRuleElement(),
                Para(TextRun("below"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                above

                ---

                below

                """);
    }

    [Test]
    public Task HardLineBreak()
    {
        // w:br arrives as '\n' in run text — body paragraphs render it as a backslash hard break;
        // a break at the very end of the paragraph is dropped.
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("First line\nSecond line")),
                Para(TextRun("trailing break dropped\n"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                First line\
                Second line

                trailing break dropped

                """);
    }

    [Test]
    public Task HardLineBreakContinuationEscaped()
    {
        // The continuation line after a hard break starts a new source line, so text that would
        // re-parse as a block construct ("- x", "> y") gets its lead character escaped.
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("Shopping:\n- milk\n- eggs"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                Shopping:\
                \- milk\
                \- eggs

                """);
    }

    [Test]
    public Task LineBreakInTableCellBecomesBr()
    {
        // A pipe-table row is a single source line, so a w:br inside a cell becomes an inline
        // <br> (matching the HTML exporter) rather than degrading to a space.
        var export = MarkdownExporter.Export(
            Doc(
                Table(
                    Row(header: true, "a", "b"),
                    Row(header: false, "one\ntwo", "c"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                | a | b |
                | --- | --- |
                | one<br>two | c |

                """);
    }

    [Test]
    public Task MultiParagraphTableCellJoinsWithBr()
    {
        // A pipe-table cell cannot hold real block structure; consecutive paragraphs join with
        // <br> so the paragraph boundaries stay visible.
        var export = MarkdownExporter.Export(
            Doc(
                new TableElement
                {
                    Rows =
                    [
                        Row(header: true, "a"),
                        new()
                        {
                            IsHeader = false,
                            Cells =
                            [
                                new()
                                {
                                    Content =
                                    [
                                        Para(TextRun("first")),
                                        Para(TextRun("second"))
                                    ],
                                    Properties = new()
                                }
                            ]
                        }
                    ]
                }));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                | a |
                | --- |
                | first<br>second |

                """);
    }

    [Test]
    public Task BlankTables()
    {
        // A blank table with a visible border is a decorative divider → thematic break; a blank
        // undecorated table is dropped entirely instead of emitting an empty pipe table.
        static TableElement BlankTable(CellBorders? borders) =>
            new()
            {
                Rows =
                [
                    new()
                    {
                        IsHeader = false,
                        Cells =
                        [
                            new()
                            {
                                Content = [],
                                Properties = new()
                                {
                                    Borders = borders
                                }
                            }
                        ]
                    }
                ]
            };

        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("above")),
                BlankTable(
                    new()
                    {
                        Bottom = BorderEdge.Default
                    }),
                BlankTable(null),
                Para(TextRun("below"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                above

                ---

                below

                """);
    }

    [Test]
    public Task LineBreakInHeadingBecomesBr()
    {
        // w:br arrives as '\n'. An ATX heading is a single line, so the break becomes an inline
        // <br> (matching the HTML exporter) rather than a real newline, which would end the heading.
        var export = MarkdownExporter.Export(
            Doc(Heading(1, "SINCERELY,\nSHEETAL PARMAR")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                # SINCERELY,<br>SHEETAL PARMAR

                """);
    }

    [Test]
    public Task HiddenRunsDropped()
    {
        // Hidden (w:vanish) text is skipped everywhere — including inside a hyperlink, where the
        // two visible fragments merge into one link text.
        var hidden = new Run
        {
            Text = "secret",
            Properties = new()
            {
                Hidden = true
            }
        };
        var hiddenLinked = new Run
        {
            Text = "secret",
            HyperlinkUrl = "https://example.com",
            Properties = new()
            {
                Hidden = true
            }
        };
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("visible "), hidden, TextRun("tail")),
                Para(
                    TextRun("go", url: "https://example.com"),
                    hiddenLinked,
                    TextRun(" here", url: "https://example.com"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                visible tail

                [go here](https://example.com)

                """);
    }

    [Test]
    public Task EscapesBlockStarters()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("# not a heading")),
                Para(TextRun("> not a quote")),
                Para(TextRun("- not a bullet")),
                Para(TextRun("1998. was a year")),
                Para(TextRun("--- not a rule")),
                Para(TextRun("#hashtag stays"))));
        return Verify(export, extension: "md");
    }

    [Test]
    public Task EscapesHtmlAndEntities()
    {
        // '<' would inject raw HTML when the Markdown renders; "&copy;" would decode to ©.
        // A bare ampersand stays untouched.
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("use <b>tags</b> at AT&T for &copy; and &#169;"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                use \<b>tags\</b> at AT&T for \&copy; and \&#169;

                """);
    }

    [Test]
    public Task OrderedListStartNumber()
    {
        // A startOverride list renders markers "10." / "11."; the export keeps the real ordinals.
        var export = MarkdownExporter.Export(
            Doc(
                ListItem("10.", 18, "ten"),
                ListItem("11.", 18, "eleven")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                10. ten
                11. eleven

                """);
    }

    [Test]
    public Task NestedListFromLevels()
    {
        // ListParagraph-styled lists have one flat style indent for every level; nesting must
        // follow the w:ilvl levels, not the visual indent.
        var export = MarkdownExporter.Export(
            Doc(
                LevelListItem("•", 0, "level 0"),
                LevelListItem("o", 1, "level 1"),
                LevelListItem("▪", 2, "level 2"),
                LevelListItem("•", 0, "level 0 again")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                - level 0
                    - level 1
                        - level 2
                - level 0 again

                """);
    }

    /// <summary>
    /// Markdown numbers a list from its first item alone, so a list that starts again has to be a list of
    /// its own, which the other mark after the number makes it. The second list's items went on from the
    /// first's.
    /// </summary>
    [Test]
    public async Task ListsWithNothingBetween_AreKeptApart()
    {
        var export = MarkdownExporter.Export(
            Doc(
                ListItem("1.", 18, "one"),
                ListItem("2.", 18, "two"),
                ListItem("1.", 18, "again"),
                ListItem("2.", 18, "again too"),
                ListItem("5.", 18, "five"),
                ListItem("•", 18, "bullet"),
                ListItem("1.", 18, "after")));

        await Assert.That(export).IsEqualTo(
            """
            1. one
            2. two
            1) again
            2) again too
            5. five
            - bullet
            1. after

            """);
    }

    [Test]
    public async Task AListFromNothing_KeepsItsNumber()
    {
        var export = MarkdownExporter.Export(Doc(ListItem("0.", 18, "nought"), ListItem("1.", 18, "one")));

        await Assert.That(export).IsEqualTo(
            """
            0. nought
            1. one

            """);
    }

    [Test]
    public Task NestedListFromIndentsAtSameLevel()
    {
        // ListBullet / ListBullet2-style documents: every item is level 0 of its own one-level
        // list, so the nesting exists only in the visual indent.
        static ParagraphElement Item(int level, double indent, string text) =>
            new()
            {
                Runs = [TextRun(text)],
                Properties = new()
                {
                    LeftIndentPoints = indent,
                    Numbering = new()
                    {
                        Text = "•",
                        Level = level
                    }
                }
            };

        var export = MarkdownExporter.Export(
            Doc(
                Item(0, 18, "outer"),
                Item(0, 36, "inner"),
                Item(0, 18, "outer again")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                - outer
                    - inner
                - outer again

                """);
    }

    [Test]
    public Task NestedListFromParagraphIndents()
    {
        // Indents supplied by direct paragraph formatting only (numbering.xml defines none) —
        // nesting must key off the paragraph's resolved LeftIndentPoints.
        var export = MarkdownExporter.Export(
            Doc(
                DirectIndentListItem("•", 36, "level 1"),
                DirectIndentListItem("•", 72, "level 2"),
                DirectIndentListItem("•", 108, "level 3"),
                DirectIndentListItem("•", 36, "level 1 again")));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                - level 1
                    - level 2
                        - level 3
                - level 1 again

                """);
    }

    [Test]
    public Task NestedTableFlattenedIntoCell()
    {
        var inner = Table(Row(header: false, "inner a", "inner b"));
        var outer = Table(
            new TableRow
            {
                Cells =
                [
                    new()
                    {
                        Content = [Para(TextRun("outer text")), inner]
                    },
                    Cell("plain")
                ]
            });
        var export = MarkdownExporter.Export(Doc(outer));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                | outer text<br>inner a<br>inner b | plain |
                | --- | --- |

                """);
    }

    [Test]
    public Task UrlParenthesesEncoded()
    {
        var export = MarkdownExporter.Export(
            Doc(
                Para(TextRun("wiki", url: "https://en.wikipedia.org/wiki/Foo_(bar)"))));
        return Verify(export, extension: "md")
            .Snapshot(
                """
                [wiki](https://en.wikipedia.org/wiki/Foo_%28bar%29)

                """);
    }
}
