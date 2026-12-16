using TUnit.Assertions.Enums;

/// <summary>
/// Which border Word draws where two cells' edges meet, and where a dashed cell edge's pattern
/// runs. XPS-read on 2x2 fixed tables whose cells declare all four sides (2026-12-16):
/// <c>_probe_celldash</c> (five dashed styles at sz 48 and 24), <c>_probe_cellwin</c>,
/// <c>_probe_cellrank</c> and <c>_probe_cellrank2</c> (pairs of styles, widths and colours, the
/// rows or the columns differing). Morph drew both cells' edges on the shared line, one over the
/// other, and stroked each dashed edge from its outer corner.
/// </summary>
public class CellBorderConflictTests
{
    static BorderEdge Edge(string style, int size, string color = "000000") =>
        Edge(Enum.Parse<BorderLineStyle>(style), size, color);

    static BorderEdge Edge(BorderLineStyle style, int size, string color = "000000") =>
        new()
        {
            IsVisible = true,
            Style = style,
            WidthPoints = size / 8d,
            ColorHex = color
        };

    [Test]
    [Arguments("Single", 8, "Dotted", 48)]
    [Arguments("Single", 8, "Dashed", 48)]
    [Arguments("Triple", 8, "Dotted", 48)]
    [Arguments("Double", 12, "Single", 24)]
    [Arguments("Double", 6, "Single", 12)]
    [Arguments("Single", 48, "Single", 8)]
    [Arguments("Wave", 6, "Single", 24)]
    [Arguments("Dashed", 8, "Dotted", 48)]
    [Arguments("DotDash", 24, "Dashed", 48)]
    [Arguments("DotDash", 48, "DotDotDash", 8)]
    [Arguments("DotDotDash", 8, "Dashed", 48)]
    [Arguments("DashSmallGap", 8, "Dotted", 48)]
    [Arguments("DashSmallGap", 48, "Dashed", 8)]
    public async Task The_winner_wins_above_or_below(string winnerStyle, int winnerSize, string loserStyle, int loserSize)
    {
        var winner = Edge(winnerStyle, winnerSize);
        var loser = Edge(loserStyle, loserSize);

        await Assert.That(BorderStroke.Winner(winner, loser)).IsSameReferenceAs(winner);
        await Assert.That(BorderStroke.Winner(loser, winner)).IsSameReferenceAs(winner);
    }

    [Test]
    [Arguments("Dashed", 8, 48)]
    [Arguments("Dashed", 48, 8)]
    [Arguments("Dotted", 8, 48)]
    [Arguments("Dotted", 48, 8)]
    public async Task One_dashed_style_gives_the_upper_or_left_edge(string style, int firstSize, int secondSize)
    {
        var first = Edge(style, firstSize);

        await Assert.That(BorderStroke.Winner(first, Edge(style, secondSize))).IsSameReferenceAs(first);
    }

    [Test]
    public async Task At_equal_weight_the_darker_colour_wins()
    {
        var black = Edge(BorderLineStyle.Single, 24);
        var red = Edge(BorderLineStyle.Single, 24, "FF0000");

        await Assert.That(BorderStroke.Winner(red, black)).IsSameReferenceAs(black);
        await Assert.That(BorderStroke.Winner(black, red)).IsSameReferenceAs(black);
    }

    [Test]
    public async Task Both_cells_take_the_winner_on_their_shared_lines()
    {
        // _probe_cellwin's C: a 3pt dotDash row over a 6pt dashed one, and the columns alike.
        var dotDash = Edge(BorderLineStyle.DotDash, 24);
        var dashed = Edge(BorderLineStyle.Dashed, 48);
        var rows = new List<TableRow>
        {
            Row(Cell(dotDash), Cell(dashed)),
            Row(Cell(dashed), Cell(dashed))
        };
        var table = new TableProperties();

        var upperLeft = TableLayout.DrawnCellBorders(rows[0].Cells[0].Properties, table, 0, 0, 2, 2, rows[0], rows)!;
        var upperRight = TableLayout.DrawnCellBorders(rows[0].Cells[1].Properties, table, 0, 1, 2, 2, rows[0], rows)!;
        var lowerLeft = TableLayout.DrawnCellBorders(rows[1].Cells[0].Properties, table, 1, 0, 2, 2, rows[1], rows)!;

        await Assert.That(upperLeft.Right).IsSameReferenceAs(dotDash);
        await Assert.That(upperRight.Left).IsSameReferenceAs(dotDash);
        await Assert.That(upperLeft.Bottom).IsSameReferenceAs(dotDash);
        await Assert.That(lowerLeft.Top).IsSameReferenceAs(dotDash);
        // The outer edges are nobody else's.
        await Assert.That(upperRight.Right).IsSameReferenceAs(dashed);
        await Assert.That(lowerLeft.Left).IsSameReferenceAs(dashed);

        static TableRow Row(params TableCell[] cells) =>
            new()
            {
                Cells = cells
            };

        static TableCell Cell(BorderEdge edge) =>
            new()
            {
                Content = [],
                Properties = new()
                {
                    Borders = CellBorders.Uniform(edge)
                }
            };
    }

    [Test]
    public async Task A_dashed_cell_edge_dashes_between_the_inner_faces()
    {
        // _probe_celldash at sz 48: the top edge's pattern runs from the left vertical's inner
        // face to the right one's, the corners are solid 6pt pieces, and the verticals dash from
        // under the top band.
        var lines = BorderStroke.CellEdgeLines(105.1, 72.05, 130.33, 51.05, CellBorders.Uniform(Edge(BorderLineStyle.Dashed, 48)), 6);

        var top = lines.Where(_ => _.Horizontal && Math.Abs(_.At - 75.05) < 0.01).ToList();
        await Assert.That(top.Select(_ => (Math.Round(_.From, 2), Math.Round(_.To, 2), _.Solid))).IsEquivalentTo(
            [
                (102.1, 108.1, true),
                (108.1, 232.43, false),
                (232.43, 238.43, true)
            ],
            CollectionOrdering.Matching);
        await Assert.That(top[1].Pattern).IsNotNull();
        await Assert.That(top[0].Pattern).IsNull();

        var left = lines.Where(_ => !_.Horizontal && Math.Abs(_.At - 105.1) < 0.01).ToList();
        await Assert.That(left.Select(_ => (Math.Round(_.From, 2), Math.Round(_.To, 2), _.Solid))).IsEquivalentTo(
            [
                (72.05, 78.05, true),
                (78.05, 117.1, false),
                (117.1, 123.1, true)
            ],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_solid_cell_edge_stays_one_line()
    {
        var lines = BorderStroke.CellEdgeLines(105.1, 72.05, 130.33, 51.05, CellBorders.Uniform(Edge(BorderLineStyle.Single, 48)), 6);

        await Assert.That(lines.Count).IsEqualTo(4);
    }
}
