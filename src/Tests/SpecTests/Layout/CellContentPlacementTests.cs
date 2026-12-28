/// <summary>
/// What a table cell does to the things its flow placed, beyond lines of text.
///
/// <para>A picture wider than its cell, Word-probed on <c>_probe_widepic</c> (a 300pt picture in a
/// 150pt cell of a fixed-layout table, left, centred and right aligned): Word draws the picture at
/// its own size from the cell's left content edge whatever the alignment and cuts it at the cell's
/// right border. It is not scaled to the cell. In a body paragraph the same picture runs past the
/// margin to the page's edge.</para>
///
/// <para>Vertical alignment moves everything the flow placed, the frame of an inline text box
/// included: brochures/08's "Contoso Logo" stood 39pt below its frame in a bottom-aligned
/// cell.</para>
/// </summary>
public class CellContentPlacementTests
{
    static readonly byte[] pixel = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    static readonly PageSettings page = new()
    {
        WidthPoints = 400,
        HeightPoints = 400,
        MarginTop = 20,
        MarginBottom = 20,
        MarginLeft = 20,
        MarginRight = 20
    };

    [Test]
    public async Task A_picture_wider_than_its_cell_is_cut_at_the_cells_right_edge()
    {
        var (cell, clip, image) = Cut(Picture(300));

        await Assert.That(clip.X + clip.Width).IsEqualTo(cell.X + cell.Width).Within(0.01f);

        // What is left of it is drawn at the picture's own scale
        await Assert.That(image.Width).IsEqualTo(300f).Within(0.01f);
        await Assert.That(image.Height).IsEqualTo(40f).Within(0.01f);
        await Assert.That(image.Crop).IsNull();
    }

    // The picture in a cell too narrow for it, and the box the cell cuts it to
    static (PlacedCell Cell, PlacedClipGroup Clip, PlacedImage Image) Cut(ParagraphElement content)
    {
        var cell = Row(Table(content)).Cells[0];
        var clip = (PlacedClipGroup) cell.Content.OfType<PlacedLine>().Single().Images.Single().Composed!.Single();
        return (cell, clip, (PlacedImage) clip.Items.Single());
    }

    // 200pt of a shape, a text box and a group in a fixed cell of 120pt (Word 16's XPS, 2026-12-24): each is
    // drawn from the cell's left and cut at its right border, as a picture is.
    [Test]
    [Arguments("shape", 200)]
    [Arguments("box", 200)]
    [Arguments("group", 200)]
    [Arguments("shape", 100)]
    [Arguments("box", 100)]
    [Arguments("group", 100)]
    public async Task A_drawing_wider_than_its_cell_is_cut_at_the_cells_right_edge(string kind, double width)
    {
        var drawing = kind switch
        {
            "shape" => TextBoxProbe.Inline(null, width, 30, TextBoxProbe.Solid("CC0000")),
            "box" => TextBoxProbe.Inline(TextBoxProbe.Text("Hx"), width, 30, TextBoxProbe.Solid("CC0000")),
            _ => TextBoxProbe.InLine(TextBoxProbe.Group(TextBoxProbe.Shape(null, width, 30, TextBoxProbe.Solid("CC0000")), width, 30), width, 30)
        };
        var cells = string.Concat(
            new[] {TextBoxProbe.Paragraph(drawing), TextBoxProbe.Text("next")}
                .Select(_ => $"""<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>{_}</w:tc>"""));
        var document = TextBoxProbe.Parse(
            $"""<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr>{cells}</w:tr></w:tbl>{TextBoxProbe.Text("")}""");

        var cell = TextBoxProbe.Layout(document)[0].Items.OfType<PlacedTableRow>().Single().Cells[0];
        var clips = (cell.Content.OfType<PlacedLine>().Single().Images.Single().Composed ?? []).OfType<PlacedClipGroup>().ToList();
        await Assert.That(clips.Count).IsEqualTo(width > 120 ? 1 : 0);
        if (width > 120)
        {
            await Assert.That(clips[0].X + clips[0].Width).IsEqualTo(cell.X + cell.Width).Within(0.01f);
        }

        // The cell starts at 72 (66.6 where its margin hangs out) and is 120 wide
        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            await Assert.That((int) page.GetPixel(150, 95).Red).IsEqualTo(204).Because(painter);
            await Assert.That((int) page.GetPixel(230, 95).Green).IsEqualTo(255).Because(painter);
        }
    }

    [Test]
    public async Task A_cropped_picture_keeps_its_crop_where_it_is_cut()
    {
        // Half the source is already hidden on the left, and what shows of it is still 300pt wide
        var (cell, clip, image) = Cut(Picture(300, new()
        {
            Left = 0.5
        }));

        await Assert.That(clip.X + clip.Width).IsEqualTo(cell.X + cell.Width).Within(0.01f);
        await Assert.That(image.Width).IsEqualTo(300f).Within(0.01f);
        await Assert.That((image.Crop!.Left, image.Crop.Right)).IsEqualTo((0.5, 0d));
    }

    [Test]
    public async Task A_picture_that_fits_its_cell_is_left_whole()
    {
        var row = Row(Table(Picture(100)));
        var image = row.Cells[0].Content.OfType<PlacedLine>().Single().Images.Single();

        await Assert.That(image.Width).IsEqualTo(100f).Within(0.01f);
        await Assert.That(image.Crop).IsNull();
    }

    [Test]
    public async Task A_picture_wider_than_the_body_runs_past_the_margin()
    {
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout([Picture(500)], page);
        var image = laidOut.Pages[0].Items.OfType<PlacedLine>().Single().Images.Single();

        await Assert.That(image.Width).IsEqualTo(500f).Within(0.01f);
        await Assert.That(image.Crop).IsNull();
    }

    [Test]
    public async Task Bottom_alignment_moves_an_inline_text_boxs_frame_with_its_text()
    {
        static TableElement Boxed(CellVerticalAlignment alignment) => new()
        {
            Rows =
            [
                new()
                {
                    HeightPoints = 200,
                    Cells =
                    [
                        new()
                        {
                            Properties = new()
                            {
                                VerticalAlignment = alignment
                            },
                            Content =
                            [
                                Paragraph(
                                    new()
                                    {
                                        Text = "",
                                        Properties = new(),
                                        InlineImageWidthPoints = 100,
                                        InlineImageHeightPoints = 30,
                                        InlineShapeGroup = new()
                                        {
                                            ChildExtentX = 100,
                                            ChildExtentY = 30,
                                            Shapes = [],
                                            Members =
                                            [
                                                new(0, new FloatingTextBoxElement
                                                {
                                                    Content =
                                                    [
                                                        Paragraph(
                                                            new()
                                                            {
                                                                Text = "LOGO",
                                                                Properties = new()
                                                            })
                                                    ],
                                                    WidthPoints = 100,
                                                    HeightPoints = 30,
                                                    LineColorHex = "000000",
                                                    LineWidthPoints = 1
                                                })
                                            ],
                                            Box = (100, 30),
                                            Extent = (0, 0, 100, 30),
                                            IsLone = true
                                        }
                                    })
                            ]
                        }
                    ]
                }
            ],
            Properties = new()
            {
                GridColumnWidths = [200]
            }
        };

        var top = Drawn(CellVerticalAlignment.Top);
        var bottom = Drawn(CellVerticalAlignment.Bottom);

        var frameMove = bottom.OfType<PlacedShape>().Single().Y - top.OfType<PlacedShape>().Single().Y;
        var textMove = bottom.OfType<PlacedLine>().Single().Y - top.OfType<PlacedLine>().Single().Y;

        static IReadOnlyList<PlacedItem> Drawn(CellVerticalAlignment alignment) =>
            Row(Boxed(alignment)).Cells[0].Content.OfType<PlacedLine>().Single().Images.Single().Composed!;

        await Assert.That(textMove).IsGreaterThan(100f);
        await Assert.That(frameMove).IsEqualTo(textMove).Within(0.01f);
    }

    static ParagraphElement Paragraph(Run run) => new()
    {
        Runs = [run],
        Properties = new()
    };

    static PlacedTableRow Row(TableElement table) =>
        new Fragmenter(LayoutTestFonts.Measurer)
            .Layout([table], page)
            .Pages[0]
            .Items
            .OfType<PlacedTableRow>()
            .First();

    static TableElement Table(ParagraphElement content) => new()
    {
        Rows =
        [
            new()
            {
                Cells =
                [
                    new()
                    {
                        Properties = new()
                        {
                            WidthPoints = 150
                        },
                        Content = [content]
                    },
                    new()
                    {
                        Properties = new()
                        {
                            WidthPoints = 150
                        },
                        Content =
                        [
                            new ParagraphElement
                            {
                                Runs = [],
                                Properties = new()
                            }
                        ]
                    }
                ]
            }
        ],
        Properties = new()
        {
            GridColumnWidths = [150, 150],
            IsAutoFit = false
        }
    };

    static ParagraphElement Picture(double width, ImageCrop? crop = null) =>
        new()
        {
            Runs =
            [
                new()
                {
                    Text = "",
                    Properties = new()
                    {
                        FontFamily = "Aptos",
                        FontSizePoints = 12
                    },
                    InlineImageData = pixel,
                    InlineImageContentType = "image/png",
                    InlineImageWidthPoints = width,
                    InlineImageHeightPoints = 40,
                    InlineImageCrop = crop
                }
            ],
            Properties = new()
            {
                LineSpacingMultiplier = 1
            }
        };
}
