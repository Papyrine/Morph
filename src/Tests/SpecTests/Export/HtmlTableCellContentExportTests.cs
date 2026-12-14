/// <summary>
/// A table cell holds what the body holds, and the HTML export writes each kind of element in it:
/// content controls, form fields, rules, frames and charts fell off the cell's dispatch with no
/// output, as did a picture the cell's text wraps around. A kind it still cannot write is
/// reported, not dropped in silence.
/// </summary>
public class HtmlTableCellContentExportTests
{
    static string ExportCell(TableCell cell, List<ExportWarning>? warnings = null) =>
        HtmlExporter.Export(
            Doc(Table(new TableRow
            {
                Cells = [cell]
            })),
            new()
            {
                EmitDocument = false,
                OnWarning = warnings == null ? null : warnings.Add
            });

    static string ExportCell(params DocumentElement[] content) =>
        ExportCell(new TableCell
        {
            Content = content
        });

    // The <td> the content is written into.
    static async Task<string> CellOf(string html)
    {
        var document = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
        var cell = document.QuerySelector("td");
        await Assert.That(cell).IsNotNull();
        return cell!.InnerHtml;
    }

    [Test]
    public async Task AContentControl_IsWrittenAsTheCellsText()
    {
        var cell = await CellOf(ExportCell(
            Para(TextRun("Name:")),
            new ContentControlElement
            {
                Runs = [TextRun("Ada Lovelace", bold: true)]
            }));

        await Assert.That(cell).Contains("Name:</p><strong>Ada Lovelace</strong>");
    }

    [Test]
    public async Task AContentControlOfPlainText_IsWritten()
    {
        var cell = await CellOf(ExportCell(new ContentControlElement
        {
            Content = "Click to enter a date"
        }));

        await Assert.That(cell).Contains("Click to enter a date");
    }

    [Test]
    public async Task FormFields_AreWrittenAsTheirValues()
    {
        var cell = await CellOf(ExportCell(
            new TextFormFieldElement
            {
                Value = "Typed value"
            },
            new TextFormFieldElement
            {
                DefaultText = "Default value"
            },
            new DropDownFormFieldElement
            {
                Items = ["First", "Second"],
                SelectedIndex = 1
            },
            new CheckBoxFormFieldElement
            {
                Checked = true
            }));

        await Assert.That(cell).Contains("Typed value<br>Default value<br>Second<br>☑");
    }

    [Test]
    public async Task AHorizontalRule_IsWritten()
    {
        var cell = await CellOf(ExportCell(
            Para(TextRun("above")),
            new HorizontalRuleElement(),
            Para(TextRun("below"))));

        await Assert.That(cell).Contains("above</p><hr><p");
    }

    [Test]
    public async Task AFramesContent_IsWritten()
    {
        var cell = await CellOf(ExportCell(new PositionedFrameElement
        {
            Content = [Para(TextRun("framed text"))],
            HorizontalAnchor = HorizontalAnchor.Column,
            VerticalAnchor = VerticalAnchor.Paragraph
        }));

        await Assert.That(cell).Contains("framed text");
    }

    /// <summary>
    /// A chart anchored in a cell stays in the cell's content (the parser detaches pictures,
    /// shapes, text boxes and WordArt into <see cref="TableCell.Floats"/>, not charts), and is
    /// drawn there in its box.
    /// </summary>
    [Test]
    public async Task AChart_IsDrawnInTheCell()
    {
        var chart = new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + "word" + "chart_column_line" + "input.docx")
            .Elements
            .Paragraphs()
            .Runs()
            .First(_ => _.InlineChart != null)
            .InlineChart!;
        var cell = await CellOf(ExportCell(new FloatingChartElement
        {
            Chart = chart,
            WidthPoints = 300,
            HeightPoints = 200
        }));

        await Assert.That(cell).Contains("<svg style=\"width: 300pt; height: 200pt;");
        await Assert.That(cell).Contains("Quarterly Sales");
    }

    /// <summary>
    /// A floating picture in a cell keeps its recolour and its transparency, as one in the body
    /// does.
    /// </summary>
    [Test]
    public async Task AFloatingPictureInTheContent_KeepsItsOpacity()
    {
        var cell = await CellOf(ExportCell(new FloatingImageElement
        {
            ImageData = [0x89, 0x50, 0x4E, 0x47],
            ContentType = "image/png",
            WidthPoints = 50,
            HeightPoints = 50,
            Opacity = 0.5
        }));

        await Assert.That(cell).Contains("opacity: 0.5");
    }

    /// <summary>
    /// A picture the cell's text wraps around is detached into the cell's floats, where only a
    /// picture over or under the text (wrap none) was written: it floats to the side of the cell
    /// its centre is on.
    /// </summary>
    [Test]
    public async Task AWrappedPictureInTheCellsFloats_FloatsInTheCell()
    {
        var html = ExportCell(new TableCell
        {
            Content = [Para(TextRun("text beside the picture"))],
            Floats =
            [
                new FloatingImageElement
                {
                    ImageData = [0x89, 0x50, 0x4E, 0x47],
                    ContentType = "image/png",
                    WidthPoints = 50,
                    HeightPoints = 50,
                    WrapType = WrapType.Square,
                    HorizontalPositionPoints = 150
                }
            ],
            Properties = new()
            {
                WidthPoints = 200
            }
        });

        await Assert.That(await CellOf(html)).Contains("float: right");
    }

    [Test]
    public async Task AnElementTheCellCannotWrite_IsReported()
    {
        var warnings = new List<ExportWarning>();
        ExportCell(
            new TableCell
            {
                Content =
                [
                    new InkElement
                    {
                        WidthPoints = 100,
                        HeightPoints = 50,
                        Strokes = []
                    }
                ]
            },
            warnings);

        await Assert.That(warnings.Select(_ => _.Kind)).IsEquivalentTo([WarningKind.UnsupportedElement]);
    }
}
