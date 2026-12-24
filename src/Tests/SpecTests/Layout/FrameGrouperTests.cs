/// <summary>
/// Which paragraphs <c>FrameGrouper</c> puts in a frame together, and where the frame goes.
/// </summary>
public class FrameGrouperTests
{
    static readonly ParagraphFrame block = new()
    {
        VerticalAnchor = VerticalAnchor.Page,
        VerticalAlignment = FrameVerticalAlignment.Bottom
    };

    [Test]
    public async Task A_framed_paragraph_in_the_body_is_put_in_a_frame_where_it_was()
    {
        var grouped = FrameGrouper.Group([Text("before"), Framed("Location"), Text("after")]);

        await Assert.That(grouped.Select(_ => _.GetType())).IsEquivalentTo([typeof(ParagraphElement), typeof(PositionedFrameElement), typeof(ParagraphElement)]);
        await Assert.That(((PositionedFrameElement) grouped[1]).Frame).IsEqualTo(block);
    }

    // Word makes no frame of a framed paragraph in a table cell (probed over COM on agendas-minutes/14,
    // whose address block is framed paragraphs in a floating table nested in a cell: the document has no
    // frames).
    [Test]
    public async Task A_framed_paragraph_in_a_table_cell_stays_in_its_cell()
    {
        var paragraph = Framed("Location");
        var table = new TableElement
        {
            Rows =
            [
                new()
                {
                    Cells =
                    [
                        new()
                        {
                            Content = [paragraph]
                        }
                    ]
                }
            ]
        };

        var grouped = FrameGrouper.Group([table]);

        await Assert.That(grouped.OfType<PositionedFrameElement>().Count()).IsEqualTo(0);
        var cellContent = grouped.OfType<TableElement>().Single().Rows[0].Cells[0].Content;
        await Assert.That(cellContent.Single()).IsSameReferenceAs(paragraph);
    }

    [Test]
    public async Task A_drawing_of_a_framed_paragraph_parts_no_frame()
    {
        var first = Framed("one");
        var second = Framed("two");
        var picture = Picture();
        var trailing = Picture();
        var grouped = FrameGrouper.Group([first, picture, second, trailing, Text("after")]);

        await Assert.That(grouped.Count).IsEqualTo(4);
        await Assert.That(grouped[0]).IsSameReferenceAs(picture);
        await Assert.That(((PositionedFrameElement) grouped[1]).Content).IsEquivalentTo(new DocumentElement[] {first, second});
        await Assert.That(grouped[2]).IsSameReferenceAs(trailing);
    }

    static FloatingImageElement Picture() => new()
    {
        ImageData = [1],
        ContentType = "image/png",
        WidthPoints = 10,
        HeightPoints = 10
    };

    static ParagraphElement Framed(string text) =>
        Text(text, block);

    static ParagraphElement Text(string text, ParagraphFrame? frame = null) => new()
    {
        Runs =
        [
            new()
            {
                Text = text
            }
        ],
        Properties = new()
        {
            Frame = frame
        }
    };
}
