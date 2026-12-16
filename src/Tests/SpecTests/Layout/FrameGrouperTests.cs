/// <summary>
/// Which framed paragraphs <c>FrameGrouper</c> lifts into a frame. Word makes no frame of a framed
/// paragraph in a table cell (probed over COM on agendas-minutes/14, whose address block is framed
/// paragraphs in a floating table nested in a cell: the document has no frames).
/// </summary>
public class FrameGrouperTests
{
    static readonly ParagraphFrame footerBlock = new()
    {
        VerticalAnchor = VerticalAnchor.Page,
        VerticalAlignment = FrameVerticalAlignment.Bottom
    };

    [Test]
    public async Task A_framed_paragraph_in_the_body_is_lifted_into_a_frame()
    {
        var grouped = FrameGrouper.Group([Framed("Location")]);

        await Assert.That(grouped.OfType<PositionedFrameElement>().Count()).IsEqualTo(1);
        await Assert.That(grouped.OfType<ParagraphElement>().Count()).IsEqualTo(0);
    }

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

    static ParagraphElement Framed(string text) => new()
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
            Frame = footerBlock
        }
    };
}
