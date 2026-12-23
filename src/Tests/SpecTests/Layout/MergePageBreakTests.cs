/// <summary>
/// A vertically merged cell that a page break falls in, held to what Word printed for the probes of
/// 2026-12-23 (<c>_probe_merge1</c> to <c>_probe_merge5</c>, read off its PDFs; compatibility modes 12 and
/// 15 alike unless a test says otherwise). They all share one page: 200pt of text and lines of exactly
/// 20pt, so that ten lines fill it.
/// </summary>
public class MergePageBreakTests
{
    const int textTop = 50;

    static readonly PageSettings page = new()
    {
        WidthPoints = 400,
        HeightPoints = 300,
        MarginTop = textTop,
        MarginBottom = 50,
        MarginLeft = 50,
        MarginRight = 50
    };

    // Ten rows merged down the first column, one line beside each, with room for six under four lines. A
    // merge's rows used to stay with the row above whatever the page held, and ran off the paper.
    [Test]
    public async Task A_page_breaks_between_the_rows_of_a_merge()
    {
        var pages = Layout(4, Merged(10, 1));

        await Assert.That(Beside(pages[0])).IsEqualTo("r1@80 r2@100 r3@120 r4@140 r5@160 r6@180");
        await Assert.That(Beside(pages[1])).IsEqualTo("r7@0 r8@20 r9@40 r10@60");
        await Assert.That(After(pages[1])).IsEqualTo(80f);
        await Assert.That(pages.Count).IsEqualTo(2);
    }

    // A second row that overruns the margin by a point goes over, as any row does, and one that ends on it stays.
    [Test]
    [Arguments(20, 1)]
    [Arguments(21, 2)]
    public async Task A_row_of_a_merge_is_fitted_as_strictly_as_any(int height, int expectedPage)
    {
        var table = Merged(2, 1);
        table = With(table, 2, _ => Copy(_, height: height));

        var pages = Layout(8, table);

        await Assert.That(pages.Count).IsEqualTo(2);
        await Assert.That(Beside(pages[expectedPage - 1])).Contains("r2@");
    }

    // The merged text runs on through the cell's part of each page, and what is over grows the last row.
    [Test]
    [Arguments(8, "m1@80 m2@100 m3@120 m4@140 m5@160 m6@180", "m7@0 m8@20", 80)]
    [Arguments(14, "m1@80 m2@100 m3@120 m4@140 m5@160 m6@180", "m7@0 m8@20 m9@40 m10@60 m11@80 m12@100 m13@120 m14@140", 160)]
    public async Task The_merged_text_carries_on_overleaf(int lines, string first, string second, int after)
    {
        var pages = Layout(4, Merged(10, lines));

        await Assert.That(MergedText(pages[0])).IsEqualTo(first);
        await Assert.That(MergedText(pages[1])).IsEqualTo(second);
        await Assert.That(Beside(pages[1])).IsEqualTo("r7@0 r8@20 r9@40 r10@60");
        await Assert.That(After(pages[1])).IsEqualTo((float) after);
    }

    // Nine lines, 180pt, fill six 30pt rows exactly on one page. Broken after three of them, the first 90pt
    // hold four lines, and the last row grows by the 10pt the other five lack in the 90pt overleaf.
    [Test]
    public async Task The_last_row_grows_for_what_the_pages_before_did_not_hold()
    {
        var table = Merged(6, 9);
        for (var number = 1; number <= 6; number++)
        {
            table = With(table, number, _ => Copy(_, height: 30));
        }

        var whole = Layout(0, table);
        var broken = Layout(5, table);

        await Assert.That(After(whole[0])).IsEqualTo(180f);
        await Assert.That(MergedText(broken[0])).IsEqualTo("m1@100 m2@120 m3@140 m4@160");
        await Assert.That(MergedText(broken[1])).IsEqualTo("m5@0 m6@20 m7@40 m8@60 m9@80");
        await Assert.That(After(broken[1])).IsEqualTo(100f);
    }

    // Rows of 30pt again: text at the foot of the merge is at the foot of its first part, though it runs on,
    // and at the top of the next.
    [Test]
    [Arguments(nameof(CellVerticalAlignment.Top), "m1@100 m2@120 m3@140 m4@160")]
    [Arguments(nameof(CellVerticalAlignment.Center), "m1@105 m2@125 m3@145 m4@165")]
    [Arguments(nameof(CellVerticalAlignment.Bottom), "m1@110 m2@130 m3@150 m4@170")]
    public async Task Only_the_first_part_is_aligned(string alignment, string first)
    {
        var table = Merged(6, 9, properties: new()
        {
            VerticalMerge = VerticalMergeType.Restart,
            VerticalAlignment = Enum.Parse<CellVerticalAlignment>(alignment)
        });
        for (var number = 1; number <= 6; number++)
        {
            table = With(table, number, _ => Copy(_, height: 30));
        }

        var pages = Layout(5, table);

        await Assert.That(MergedText(pages[0])).IsEqualTo(first);
        await Assert.That(MergedText(pages[1])).IsEqualTo("m5@0 m6@20 m7@40 m8@60 m9@80");
    }

    // The sixth of nine rows is four lines tall and has two lines of the page left: it splits, and the merged
    // text with it.
    [Test]
    public async Task A_row_inside_a_merge_splits()
    {
        var pages = Layout(3, Merged(9, 9, beside: new() {[6] = 4}));

        await Assert.That(Beside(pages[0])).IsEqualTo("r1@60 r2@80 r3@100 r4@120 r5@140 r6@160 r6.2@180");
        await Assert.That(MergedText(pages[0])).IsEqualTo("m1@60 m2@80 m3@100 m4@120 m5@140 m6@160 m7@180");
        await Assert.That(Beside(pages[1])).IsEqualTo("r6.3@0 r6.4@20 r7@40 r8@60 r9@80");
        await Assert.That(MergedText(pages[1])).IsEqualTo("m8@0 m9@20");
        await Assert.That(After(pages[1])).IsEqualTo(100f);
    }

    // The row the merge starts in is the one that splits: the part overleaf still carries on from the first.
    [Test]
    public async Task A_merge_cut_inside_its_first_row_does_not_start_again()
    {
        var pages = Layout(8, Merged(3, 7, beside: new() {[1] = 4}, properties: new()
        {
            VerticalMerge = VerticalMergeType.Restart,
            VerticalAlignment = CellVerticalAlignment.Bottom
        }));

        await Assert.That(MergedText(pages[0])).IsEqualTo("m1@160 m2@180");
        await Assert.That(Beside(pages[1])).IsEqualTo("r1.3@0 r1.4@20 r2@40 r3@60");
        await Assert.That(MergedText(pages[1])).IsEqualTo("m3@0 m4@20 m5@40 m6@60 m7@80");
        await Assert.That(After(pages[1])).IsEqualTo(100f);
    }

    // The last row, grown for seven lines beside three rows, no longer fits: its own line stays, on the last
    // line of the page, and the text alone goes on.
    [Test]
    public async Task A_last_row_grown_past_the_page_is_split()
    {
        var pages = Layout(7, Merged(3, 7));

        await Assert.That(Beside(pages[0])).IsEqualTo("r1@140 r2@160 r3@180");
        await Assert.That(MergedText(pages[0])).IsEqualTo("m1@140 m2@160 m3@180");
        await Assert.That(Beside(pages[1])).IsEqualTo("");
        await Assert.That(MergedText(pages[1])).IsEqualTo("m4@0 m5@20 m6@40 m7@60");
        await Assert.That(After(pages[1])).IsEqualTo(80f);
    }

    // Thirty lines beside three rows take four pages, none of the text lost.
    [Test]
    public async Task Merged_text_longer_than_pages_runs_through_them()
    {
        var pages = Layout(4, Merged(3, 30));

        await Assert.That(pages.Count).IsEqualTo(4);
        await Assert.That(string.Join(' ', pages.Select(MergedText)).Split(' ').Length).IsEqualTo(30);
        await Assert.That(pages.SelectMany(_ => Lines(_, 'm')).All(_ => _.Y - textTop + 20 <= 200.01f)).IsTrue();
        await Assert.That(After(pages[3])).IsEqualTo(80f);
    }

    // The same last row kept whole by w:cantSplit moves, with the text it was grown for, and is cut there
    // only where no page holds it (mode 15; mode 12 lets that run off the paper).
    [Test]
    [Arguments(7, "m1@140 m2@160", "m3@0 m4@20 m5@40 m6@60 m7@80", 100)]
    [Arguments(13, "m1@140 m2@160", "m3@0 m4@20 m5@40 m6@60 m7@80 m8@100 m9@120 m10@140 m11@160 m12@180", 20)]
    public async Task A_last_row_that_may_not_split_moves_whole(int lines, string first, string second, int after)
    {
        var table = With(Merged(3, lines), 3, _ => Copy(_, cannotSplit: true));

        var pages = Layout(7, table);

        await Assert.That(MergedText(pages[0])).IsEqualTo(first);
        await Assert.That(Beside(pages[1])).IsEqualTo("r3@0");
        await Assert.That(MergedText(pages[1])).IsEqualTo(second);
        await Assert.That(After(pages[^1])).IsEqualTo((float) after);
    }

    // An exact row is its declared height whatever is in it. Six of 30pt, broken after the third, hold four of
    // the merge's eleven lines and then 90pt of the other seven, cut at the foot of the sixth.
    [Test]
    public async Task An_exact_last_row_does_not_grow()
    {
        var table = Merged(6, 11);
        for (var number = 1; number <= 6; number++)
        {
            table = With(table, number, _ => Copy(_, height: 30, isExact: true));
        }

        var pages = Layout(5, table);

        await Assert.That(MergedText(pages[0])).IsEqualTo("m1@100 m2@120 m3@140 m4@160");
        await Assert.That(MergedText(pages[1])).StartsWith("m5@0 m6@20");
        await Assert.That(After(pages[1])).IsEqualTo(90f);
        var cell = MergedCells(pages[1]).Single();
        await Assert.That(cell.Height).IsEqualTo(90f);
        await Assert.That(cell.ClipVertically).IsTrue();
    }

    // Two merges of different lengths side by side, the second starting in the third row: each runs on by
    // itself, and the row each ends in grows for its own text.
    [Test]
    public async Task Merges_that_end_in_different_rows_each_carry_on()
    {
        // Columns: rows 1-8 with nine lines, rows 3-9 with eight, and one line beside every row.
        var rows = Enumerable.Range(1, 9).Select(_ => new TableRow
        {
            Cells =
            [
                _ == 9 ? Cell(["x"]) : MergeCell(_ == 1, _ == 1 ? 9 : 0, "m"),
                _ < 3 ? Cell([$"x{_}"]) : MergeCell(_ == 3, _ == 3 ? 8 : 0, "n"),
                Cell([$"r{_}"])
            ]
        });
        var table = new TableElement
        {
            Rows = [.. rows],
            Properties = new()
            {
                GridColumnWidths = [90, 90, 90]
            }
        };

        var pages = Layout(4, table);

        await Assert.That(MergedText(pages[0])).IsEqualTo("m1@80 m2@100 m3@120 m4@140 m5@160 m6@180");
        await Assert.That(Text(pages[0], 'n')).IsEqualTo("n1@120 n2@140 n3@160 n4@180");
        await Assert.That(MergedText(pages[1])).IsEqualTo("m7@0 m8@20 m9@40");
        await Assert.That(Text(pages[1], 'n')).IsEqualTo("n5@0 n6@20 n7@40 n8@60");
        await Assert.That(Beside(pages[1])).IsEqualTo("r7@0 r8@20 r9@60");
        await Assert.That(After(pages[1])).IsEqualTo(80f);

        // Each part stands among its row's cells in the order of its columns.
        var opening = pages[1].Items.OfType<PlacedTableRow>().First();
        await Assert.That(opening.Cells.Select(_ => _.X).SequenceEqual(opening.Cells.Select(_ => _.X).Order())).IsTrue();
        await Assert.That(opening.Cells.Count).IsEqualTo(3);
    }

    // A part is closed at the page's foot by the edge of the row it is cut under and opens on the next
    // row's own, shaded throughout as the merged cell is: a continuation's own shading is not Word's.
    [Test]
    public async Task Each_part_is_shaded_and_takes_the_edges_of_its_own_rows()
    {
        var foot = new BorderEdge {WidthPoints = 6, ColorHex = "00AA00", IsVisible = true};
        var top = new BorderEdge {WidthPoints = 6, ColorHex = "0000FF", IsVisible = true};
        var table = Merged(8, 1, properties: new()
        {
            VerticalMerge = VerticalMergeType.Restart,
            BackgroundColorHex = "99CCFF"
        });
        table = With(table, 5, _ => Continuing(_, new() {Bottom = foot}));
        table = With(table, 6, _ => Continuing(_, new() {Top = top}));

        // Row 5 ends the page: 80 and 5 lines, and the edges.
        var pages = Layout(4, table);

        var first = MergedCells(pages[0]).Single();
        var second = MergedCells(pages[1]).Single();
        await Assert.That(first.Borders!.Bottom!.ColorHex).IsEqualTo("00AA00");
        await Assert.That(second.Borders!.Top!.ColorHex).IsEqualTo("0000FF");
        await Assert.That(first.BackgroundColorHex).IsEqualTo("99CCFF");
        await Assert.That(second.BackgroundColorHex).IsEqualTo("99CCFF");

        var last = pages[0].Items.OfType<PlacedTableRow>().Last();
        await Assert.That(first.Y + first.Height).IsEqualTo(last.Y + last.Height);
        await Assert.That(second.Y).IsEqualTo((float) textTop);
    }

    // Rotated text is set whole in the height the first page has, and the parts after it are empty.
    [Test]
    public async Task Rotated_text_stays_in_the_first_part()
    {
        var pages = Layout(4, Merged(10, 1, properties: new()
        {
            VerticalMerge = VerticalMergeType.Restart,
            TextDirection = CellTextDirection.BottomToTop
        }));

        await Assert.That(MergedCells(pages[0]).Single().Content.Count).IsGreaterThan(0);
        await Assert.That(MergedCells(pages[0]).Single().Height).IsEqualTo(120f);
        await Assert.That(MergedCells(pages[1]).Single().Content.Count).IsEqualTo(0);
        await Assert.That(MergedCells(pages[1]).Single().Height).IsEqualTo(80f);
    }

    // A table inside the merged cell goes over between its own rows.
    [Test]
    public async Task A_table_in_the_merged_cell_breaks_between_its_rows()
    {
        var nested = new TableElement
        {
            Rows = [.. Enumerable.Range(1, 8).Select(_ => new TableRow {Cells = [Cell([$"m{_}"])]})],
            Properties = new()
            {
                GridColumnWidths = [90]
            }
        };
        var table = With(Merged(10, 0), 1, _ => new()
        {
            Cells =
            [
                new()
                {
                    Content = [nested, Paragraph("")],
                    Properties = new()
                    {
                        VerticalMerge = VerticalMergeType.Restart
                    }
                },
                _.Cells[1]
            ]
        });

        var pages = Layout(4, table);

        await Assert.That(Text(pages[0], 'm')).IsEqualTo("m1@80 m2@100 m3@120 m4@140 m5@160 m6@180");
        await Assert.That(Text(pages[1], 'm')).IsEqualTo("m7@0 m8@20");
    }

    // The first row alone is flagged as a header and merged down three. Mode 15 repeats the three; mode 12
    // the one, with the rows after it straight below.
    [Test]
    [Arguments(15, "r1@0 r2@20 r3@40 r7@60 r8@80")]
    [Arguments(12, "r1@0 r7@20 r8@40")]
    public async Task The_rows_a_header_is_merged_into_repeat_with_it(int mode, string second)
    {
        var table = With(Merged(8, 1, last: 3), 1, _ => Copy(_, isHeader: true));

        var pages = Layout(4, table, mode);

        await Assert.That(Beside(pages[0])).IsEqualTo("r1@80 r2@100 r3@120 r4@140 r5@160 r6@180");
        await Assert.That(Beside(pages[1])).IsEqualTo(second);
        await Assert.That(MergedText(pages[1])).IsEqualTo("m1@0");
    }

    // Merged down eleven rows of twenty points, the header would leave the page no room for a row after it.
    [Test]
    public async Task A_header_merged_down_a_page_is_not_repeated()
    {
        var table = With(Merged(13, 1, last: 11), 1, _ => Copy(_, isHeader: true));

        var pages = Layout(4, table);

        await Assert.That(Beside(pages[1])).IsEqualTo("r7@0 r8@20 r9@40 r10@60 r11@80 r12@100 r13@120");
    }

    // The same without a merge: ten header rows fill the page and the rows after them follow from the top of the
    // next, where nine leave room for one row and are repeated over each. Ten were repeated over every row
    // after them, each of which then stood past the margin.
    [Test]
    [Arguments(9, 4, "r10@180", "r1@0 r2@20 r3@40 r4@60 r5@80 r6@100 r7@120 r8@140 r9@160 r11@180")]
    [Arguments(10, 2, "r10@180", "r11@0 r12@20 r13@40")]
    public async Task Header_rows_that_leave_no_room_for_a_row_are_not_repeated(int headers, int expectedPages, string last, string second)
    {
        var table = new TableElement
        {
            Rows =
            [
                .. Enumerable.Range(1, 13).Select(_ => new TableRow
                {
                    Cells = [Cell([$"r{_}"])],
                    IsHeader = _ <= headers
                })
            ],
            Properties = new()
            {
                GridColumnWidths = [250]
            }
        };

        var pages = Layout([table]);

        await Assert.That(pages.Count).IsEqualTo(expectedPages);
        await Assert.That(Beside(pages[0])).EndsWith(last);
        await Assert.That(Beside(pages[1])).IsEqualTo(second);
    }

    // In mode 12 the header stands down while its merged text is still coming over.
    [Test]
    public async Task A_header_is_not_repeated_over_its_own_text()
    {
        var table = With(Merged(12, 9, last: 11), 1, _ => Copy(_, isHeader: true));

        var pages = Layout(4, table, mode: 12);

        await Assert.That(MergedText(pages[1])).IsEqualTo("m7@0 m8@20 m9@40");
        await Assert.That(Beside(pages[1])).StartsWith("r7@0 r8@20");
    }

    // A merge holds nothing together by itself: a heading kept with the table asks for its first row only.
    [Test]
    public async Task A_heading_is_kept_with_the_first_row_of_a_merge()
    {
        var heading = Paragraph("heading", keepWithNext: true);
        var fits = Layout([.. Filler(8), heading, Merged(5, 3), Paragraph("after")]);
        var not = Layout([.. Filler(9), heading, Merged(5, 3), Paragraph("after")]);

        await Assert.That(Beside(fits[0])).IsEqualTo("r1@180");
        await Assert.That(MergedText(fits[1])).IsEqualTo("m2@0 m3@20");
        await Assert.That(Beside(not[0])).IsEqualTo("");
        await Assert.That(Beside(not[1])).IsEqualTo("r1@20 r2@40 r3@60 r4@80 r5@100");
    }

    // Every edge of every row looks for the cell its merge starts from. Found by walking up the rows, a merge
    // of 4,000 rows took 2.7 GB to lay out, eleven times one of 1,000.
    [Test]
    public async Task The_work_grows_as_the_merge_does()
    {
        Allocated(100);
        var shorter = Allocated(500);
        var longer = Allocated(2_000);

        await Assert.That((double) longer / shorter).IsLessThan(6);

        static long Allocated(int rows)
        {
            var merged = Merged(rows, 1);
            var edge = new BorderEdge
            {
                IsVisible = true,
                WidthPoints = 1
            };
            var table = new TableElement
            {
                Rows = merged.Rows,
                Properties = new()
                {
                    GridColumnWidths = [100, 150],
                    InsideHorizontalBorder = edge,
                    InsideVerticalBorder = edge
                }
            };
            var before = GC.GetAllocatedBytesForCurrentThread();
            Layout(0, table);
            return GC.GetAllocatedBytesForCurrentThread() - before;
        }
    }

    static IReadOnlyList<LaidOutPage> Layout(int filler, TableElement table, int mode = 15) =>
        Layout([.. Filler(filler), table, Paragraph("after")], mode);

    static IReadOnlyList<LaidOutPage> Layout(IReadOnlyList<DocumentElement> elements, int mode = 15) =>
        new Fragmenter(LayoutTestFonts.Measurer, new()
            {
                CompatibilityMode = mode
            })
            .Layout(elements, page)
            .Pages;

    static IEnumerable<DocumentElement> Filler(int count) =>
        Enumerable.Range(0, count).Select(DocumentElement (_) => Paragraph($"fill{_}"));

    static ParagraphElement Paragraph(string text, bool keepWithNext = false) => new()
    {
        Runs =
        [
            new()
            {
                Text = text,
                Properties = new()
                {
                    FontFamily = "Arial",
                    FontSizePoints = 10
                }
            }
        ],
        Properties = new()
        {
            KeepNext = keepWithNext,
            WidowControl = false,
            LineSpacingRule = LineSpacingRule.Exactly,
            LineSpacingPoints = 20
        }
    };

    static TableCell Cell(IEnumerable<string> lines, TableCellProperties? properties = null) => new()
    {
        Properties = properties ?? new(),
        Content = [.. lines.Select(DocumentElement (_) => Paragraph(_))]
    };

    // A merged cell's text is m1, m2 and on, and a cell continuing one holds an empty paragraph, as Word's do.
    static TableCell MergeCell(bool opens, int lines, string prefix, TableCellProperties? properties = null) =>
        opens
            ? Cell(Enumerable.Range(1, lines).Select(_ => $"{prefix}{_}"), properties ?? new() {VerticalMerge = VerticalMergeType.Restart})
            : Cell([""], new() {VerticalMerge = VerticalMergeType.Continue});

    // The first column merged from the first row to `last`, and r1, r2 and on beside it: r6, r6.2, r6.3 where
    // `beside` gives the sixth row three lines.
    static TableElement Merged(int rows, int lines, int? last = null, Dictionary<int, int>? beside = null, TableCellProperties? properties = null) => new()
    {
        Rows =
        [
            .. Enumerable.Range(1, rows).Select(_ => new TableRow
            {
                Cells =
                [
                    _ > (last ?? rows) ? Cell(["x"]) : MergeCell(_ == 1, lines, "m", properties),
                    Cell(Enumerable.Range(1, beside?.GetValueOrDefault(_, 1) ?? 1).Select(line => line == 1 ? $"r{_}" : $"r{_}.{line}"))
                ]
            })
        ],
        Properties = new()
        {
            GridColumnWidths = [100, 150]
        }
    };

    static TableElement With(TableElement table, int number, Func<TableRow, TableRow> change) => new()
    {
        Rows = [.. table.Rows.Select((row, index) => index == number - 1 ? change(row) : row)],
        Properties = table.Properties
    };

    static TableRow Copy(TableRow row, double? height = null, bool isExact = false, bool cannotSplit = false, bool isHeader = false) => new()
    {
        Cells = row.Cells,
        HeightPoints = height,
        IsExactHeight = isExact,
        CannotSplit = cannotSplit,
        IsHeader = isHeader
    };

    static TableRow Continuing(TableRow row, CellBorders borders) => new()
    {
        Cells =
        [
            Cell([""], new()
            {
                VerticalMerge = VerticalMergeType.Continue,
                BackgroundColorHex = "FF0000",
                Borders = borders
            }),
            row.Cells[1]
        ]
    };

    static List<PlacedLine> Lines(LaidOutPage page, char prefix)
    {
        var lines = new List<PlacedLine>();
        Collect(page.Items, lines);
        return [.. lines.Where(_ => Text(_).StartsWith(prefix)).OrderBy(_ => _.Y)];
    }

    static void Collect(IReadOnlyList<PlacedItem> items, List<PlacedLine> lines)
    {
        foreach (var item in items)
        {
            if (item is PlacedLine line)
            {
                lines.Add(line);
            }
            else if (item is PlacedTableRow row)
            {
                foreach (var cell in row.Cells)
                {
                    Collect(cell.Content, lines);
                }
            }
        }
    }

    static string Text(PlacedLine line) =>
        string.Concat(line.Runs.Select(_ => _.Text));

    // Every line starting with a letter, with how far under the top of the page's text it stands.
    static string Text(LaidOutPage page, char prefix) =>
        string.Join(' ', Lines(page, prefix).Select(_ => $"{Text(_)}@{MathF.Round(_.Y - textTop)}"));

    static string MergedText(LaidOutPage page) =>
        Text(page, 'm');

    static string Beside(LaidOutPage page) =>
        Text(page, 'r');

    static float After(LaidOutPage page) =>
        MathF.Round(Lines(page, 'a').Single().Y - textTop, 2);

    // The parts of the merge on a page: the first column's cells.
    static List<PlacedCell> MergedCells(LaidOutPage page) =>
        [.. page.Items.OfType<PlacedTableRow>().SelectMany(_ => _.Cells).Where(_ => _.X < 60)];
}
