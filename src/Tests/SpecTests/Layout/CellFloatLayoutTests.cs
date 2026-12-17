/// <summary>
/// What a table cell holds besides its text and tables. The parser detaches a cell's floating pictures,
/// text boxes and WordArt into <see cref="TableCell.Floats"/> and leaves its charts in its content, and the
/// layout drew neither — only floating shapes — so each was dropped from the page. Where Word puts each was
/// probed (_probe_cellfloat, Word 16, 2026-12-17; <c>Fragmenter.ResolveCellFloats</c>): every anchor
/// resolves against the cell, a page anchor from its box, any other from its text, inside its padding and
/// its top border, and a paragraph anchor from the paragraph's top before its spacing. A
/// <see cref="HorizontalRuleElement"/> in a cell, which the exporters write, was dropped too (the HTML
/// parser makes a cell's blocks paragraphs, so none comes from a <c>&lt;td&gt;</c> yet).
/// </summary>
public class CellFloatLayoutTests
{
    static readonly PageSettings page = new()
    {
        WidthPoints = 612,
        HeightPoints = 792,
        MarginTop = 72,
        MarginBottom = 72,
        MarginLeft = 72,
        MarginRight = 72
    };

    static readonly ParagraphProperties plain = new()
    {
        SpacingAfterPoints = 0,
        LineSpacingMultiplier = 1
    };

    [Test]
    [Arguments("Page", "Page")]
    [Arguments("Margin", "Margin")]
    [Arguments("Column", "Paragraph")]
    [Arguments("Character", "Line")]
    public async Task APicture_StandsWhereItsAnchorIsInTheCell(string horizontalName, string verticalName)
    {
        var horizontal = Enum.Parse<HorizontalAnchor>(horizontalName);
        var vertical = Enum.Parse<VerticalAnchor>(verticalName);
        var picture = Picture(horizontal, vertical, behindText: false);
        var (cell, lines) = Layout(picture);

        var placed = cell.Content.OfType<PlacedImage>().Single();
        await Assert.That(placed.X).IsEqualTo(ExpectedX(horizontal, cell, lines)).Within(0.01f);
        await Assert.That(placed.Y).IsEqualTo(ExpectedY(vertical, lines)).Within(0.01f);
    }

    [Test]
    public async Task AShape_StandsWhereItsAnchorIsInTheCell()
    {
        // Shapes had stood at their offsets from the cell's top-left corner whatever the anchor.
        var (cell, lines) = Layout(new FloatingShapeElement
        {
            WidthPoints = 36,
            HeightPoints = 36,
            FillColorHex = "FF3007",
            BehindText = true,
            HorizontalAnchor = HorizontalAnchor.Column,
            HorizontalPositionPoints = 18,
            VerticalAnchor = VerticalAnchor.Paragraph,
            VerticalPositionPoints = 12
        });

        var shape = cell.Floats.OfType<PlacedShape>().Single();
        await Assert.That(shape.X).IsEqualTo(ExpectedX(HorizontalAnchor.Column, cell, lines)).Within(0.01f);
        await Assert.That(shape.Y).IsEqualTo(ExpectedY(VerticalAnchor.Paragraph, lines)).Within(0.01f);
    }

    [Test]
    public async Task APictureAnchoredAboveTheCell_StandsAboveIt()
    {
        // Nothing holds it inside the cell: menus/06's bar, 736pt above its paragraph, is off the page
        // in Word.
        var picture = Picture(HorizontalAnchor.Column, VerticalAnchor.Paragraph, behindText: false);
        var (cell, lines) = Layout(new FloatingImageElement
        {
            ImageData = picture.ImageData,
            ContentType = picture.ContentType,
            WidthPoints = picture.WidthPoints,
            HeightPoints = picture.HeightPoints,
            WrapType = WrapType.None,
            HorizontalAnchor = HorizontalAnchor.Column,
            VerticalAnchor = VerticalAnchor.Paragraph,
            VerticalPositionPoints = -260
        });

        await Assert.That(cell.Content.OfType<PlacedImage>().Single().Y).IsEqualTo(lines[0].Y + lines[0].Height - 260).Within(0.01f);
    }

    [Test]
    public async Task APictureBehindTheText_PaintsWithTheCellsFloats()
    {
        var (cell, lines) = Layout(Picture(HorizontalAnchor.Column, VerticalAnchor.Paragraph, behindText: true));

        var placed = cell.Floats.OfType<PlacedImage>().Single();
        await Assert.That(cell.Content.OfType<PlacedImage>()).IsEmpty();
        await Assert.That(placed.Y).IsEqualTo(ExpectedY(VerticalAnchor.Paragraph, lines)).Within(0.01f);
    }

    [Test]
    public async Task ATextBox_IsDrawnWithItsText()
    {
        var box = new FloatingTextBoxElement
        {
            Content = [Paragraph("boxed")],
            WidthPoints = 100,
            HeightPoints = 40,
            HorizontalAnchor = HorizontalAnchor.Column,
            HorizontalPositionPoints = 18,
            VerticalAnchor = VerticalAnchor.Paragraph,
            VerticalPositionPoints = 12,
            BackgroundColorHex = "FFCC00"
        };
        var (cell, lines) = Layout(box);

        var chrome = cell.Content.OfType<PlacedShape>().Single();
        await Assert.That(chrome.X).IsEqualTo(lines[0].X + 18).Within(0.01f);
        await Assert.That(chrome.Y).IsEqualTo(ExpectedY(VerticalAnchor.Paragraph, lines)).Within(0.01f);
        await Assert.That(cell.Content.OfType<PlacedLine>().Any(_ => _.Paragraph.Runs.Any(run => run.Text == "boxed"))).IsTrue();
    }

    [Test]
    public async Task FloatingWordArt_IsDrawn()
    {
        var wordArt = new FloatingWordArtElement
        {
            Text = "ARTED",
            WidthPoints = 120,
            HeightPoints = 40,
            FontFamily = "Aptos",
            FontSizePoints = 20,
            HorizontalAnchor = HorizontalAnchor.Column,
            VerticalAnchor = VerticalAnchor.Paragraph
        };
        var (cell, _) = Layout(wordArt);

        await Assert.That(cell.Content.OfType<PlacedLine>().Any(_ => _.Runs.Any(run => run.Text.Contains("ARTED")))).IsTrue();
    }

    [Test]
    public async Task AChart_IsDrawnWhereItIsAnchored()
    {
        var chart = new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + "word" + "chart_column_line" + "input.docx")
            .Elements
            .Paragraphs()
            .Runs()
            .First(_ => _.InlineChart != null)
            .InlineChart!;
        var table = Table(
            [
                Paragraph("First"),
                new FloatingChartElement
                {
                    Chart = chart,
                    WidthPoints = 200,
                    HeightPoints = 150,
                    HorizontalAnchor = HorizontalAnchor.Column,
                    HorizontalPositionPoints = 18,
                    VerticalAnchor = VerticalAnchor.Paragraph,
                    VerticalPositionPoints = 12
                },
                Paragraph("Second", plain with
                {
                    SpacingBeforePoints = 48
                })
            ],
            []);

        var cell = Row(table).Cells.Single();
        var lines = cell.Content.OfType<PlacedLine>().Where(_ => _.Paragraph.Runs.Any(run => run.Text is "First" or "Second")).ToList();
        var chartItems = cell.Content.Where(_ => _ is not PlacedLine line || !lines.Contains(line)).ToList();

        await Assert.That(chartItems).IsNotEmpty();
        await Assert.That(chartItems.Min(_ => _.Y)).IsGreaterThanOrEqualTo(lines[0].Y + lines[0].Height + 12 - 0.01f);
        await Assert.That(chartItems.Min(_ => _.Y)).IsLessThan(lines[0].Y + lines[0].Height + 12 + 150);
    }

    [Test]
    public async Task AHorizontalRule_StandsInItsSlot()
    {
        var after = plain with
        {
            SpacingAfterPoints = 10
        };
        var table = Table([Paragraph("Above", after), new HorizontalRuleElement(), Paragraph("Below")], []);

        var row = Row(table);
        var cell = row.Cells.Single();
        var lines = cell.Content.OfType<PlacedLine>().ToList();
        var rule = cell.Content.OfType<PlacedBorder>().Single();

        var above = lines[0].Y + lines[0].Height;
        await Assert.That(rule.Y).IsEqualTo(above + 10 + 3).Within(0.01f);
        await Assert.That(lines[1].Y).IsEqualTo(above + 10 + 6).Within(0.01f);

        // The row is measured with the rule's slot, so it holds the line under it.
        await Assert.That(row.Y + row.Height).IsGreaterThanOrEqualTo(lines[1].Y + lines[1].Height - 0.01f);
    }

    static float ExpectedX(HorizontalAnchor horizontal, PlacedCell cell, List<PlacedLine> lines)
    {
        if (horizontal == HorizontalAnchor.Page)
        {
            return cell.X + 18;
        }

        return lines[0].X + 18;
    }

    // Page and margin from the cell's text top, which the first line's top is (no padding above it);
    // paragraph and line from the foot of the first line, where the 48pt-before paragraph begins.
    static float ExpectedY(VerticalAnchor vertical, List<PlacedLine> lines)
    {
        if (vertical is VerticalAnchor.Page or VerticalAnchor.Margin)
        {
            return lines[0].Y + 12;
        }

        return lines[0].Y + lines[0].Height + 12;
    }

    static FloatingImageElement Picture(HorizontalAnchor horizontal, VerticalAnchor vertical, bool behindText) => new()
    {
        ImageData = [1, 2, 3],
        ContentType = "image/png",
        WidthPoints = 36,
        HeightPoints = 36,
        WrapType = WrapType.None,
        BehindText = behindText,
        HorizontalAnchor = horizontal,
        HorizontalPositionPoints = 18,
        VerticalAnchor = vertical,
        VerticalPositionPoints = 12
    };

    // A cell of three paragraphs, the second 48pt before, with the drawing anchored to the second.
    static (PlacedCell Cell, List<PlacedLine> Lines) Layout(DocumentElement drawing)
    {
        var table = Table(
            [
                Paragraph("First"),
                Paragraph("Second", plain with
                {
                    SpacingBeforePoints = 48
                }),
                Paragraph("Third")
            ],
            [drawing]);
        var cell = Row(table).Cells.Single();
        var lines = cell.Content.OfType<PlacedLine>().Where(_ => _.Paragraph.Runs.Any(run => run.Text is "First" or "Second" or "Third")).ToList();
        return (cell, lines);
    }

    static TableElement Table(List<DocumentElement> content, List<DocumentElement> floats) => new()
    {
        Properties = new()
        {
            GridColumnWidths = [300],
            IndentPoints = 72
        },
        Rows =
        [
            new()
            {
                Cells =
                [
                    new()
                    {
                        Content = content,
                        Floats = floats,
                        FloatAnchorParagraphOrdinals = [.. floats.Select(_ => 1)],
                        Properties = new()
                        {
                            Padding = new()
                            {
                                Left = 36
                            }
                        }
                    }
                ]
            }
        ]
    };

    static PlacedTableRow Row(TableElement table) =>
        new Fragmenter(LayoutTestFonts.Measurer)
            .Layout([Paragraph("Before the table"), table], page).Pages[0].Items
            .OfType<PlacedTableRow>().Single();

    static ParagraphElement Paragraph(string text, ParagraphProperties? properties = null) => new()
    {
        Runs =
        [
            new()
            {
                Text = text,
                Properties = new()
                {
                    FontFamily = "Aptos",
                    FontSizePoints = 12
                }
            }
        ],
        Properties = properties ?? plain
    };
}
