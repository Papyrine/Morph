using TUnit.Assertions.Enums;

/// <summary>
/// Covers <see cref="BorderStroke"/>, the shared recipe the three painters stroke a
/// <c>w:pBdr</c>/<c>w:tcBorders</c> edge from. The paragraph-scope numbers are Word's own, read
/// from the border rectangles in its XPS output (<c>_probe_bands</c> / <c>_probe_bands2</c>,
/// 2026-09-04): every band is a whole number of 120-dpi pixels (0.6pt) and the declared width is
/// floored to that grid. The cell-scope numbers are from the earlier PNG-read probes.
/// </summary>
public class BorderStrokeTests
{
    // One pixel of Word's layout grid.
    const double px = 0.6;

    [Test]
    public async Task Single_styles_yield_one_band_on_the_edge_at_the_floored_grid_width()
    {
        // The whole corpus is `single`, so this is the case that matters most: one band at offset
        // 0, its width the declared w:sz floored to whole 120-dpi pixels — Word draws 1.5pt (2.5px)
        // as 2px, and a 1pt rule as one pixel.
        var bands = BorderStroke.Bands(BorderLineStyle.Single, 1.5);

        await Assert.That(bands.Length).IsEqualTo(1);
        await Assert.That(bands[0].Offset).IsEqualTo(0).Within(0.0001);
        await Assert.That(bands[0].Thickness).IsEqualTo(2 * px).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 1)[0].Thickness).IsEqualTo(px).Within(0.0001);
    }

    [Test]
    public async Task Declared_widths_floor_to_the_grid_with_a_one_pixel_minimum()
    {
        // _probe_bands2, `single` at odd sizes: sz=9 (1.875px) draws 1px, sz=13 (2.71px) 2px,
        // sz=20 (4.17px) 4px, sz=28 (5.83px) 5px — floor, not round. sz=4 (0.83px) still draws.
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 9 / 8.0)[0].Thickness).IsEqualTo(px).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 13 / 8.0)[0].Thickness).IsEqualTo(2 * px).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 20 / 8.0)[0].Thickness).IsEqualTo(4 * px).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 28 / 8.0)[0].Thickness).IsEqualTo(5 * px).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 0.5)[0].Thickness).IsEqualTo(px).Within(0.0001);
        // Exact multiples stay exact: 3pt is five pixels, 6pt ten.
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 3)[0].Thickness).IsEqualTo(3).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 6)[0].Thickness).IsEqualTo(6).Within(0.0001);
    }

    [Test]
    public async Task None_draws_nothing()
    {
        await Assert.That(BorderStroke.Bands(BorderLineStyle.None, 1.5)).IsEmpty();
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 0)).IsEmpty();
    }

    [Test]
    public async Task Double_draws_two_lines_each_at_the_declared_width()
    {
        // w:sz is the width of EACH line for this family, not of the stack: a 3pt double is two 3pt
        // lines with a 3pt gap, 9pt overall (_probe_bands sz=48: 6.0 / 6.0 / 6.0 at 6pt, and
        // 12.03 / 12.0 / 12.02 at 12pt). Reading sz as the total instead left the border 26px
        // short of Word's at sz=24.
        var bands = BorderStroke.Bands(BorderLineStyle.Double, 3);

        await Assert.That(bands.Length).IsEqualTo(2);
        await Assert.That(bands[0].Thickness).IsEqualTo(3).Within(0.0001);
        await Assert.That(bands[1].Thickness).IsEqualTo(3).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Double, 3)).IsEqualTo(9).Within(0.0001);
        // Stacked OUTWARD from the box, innermost first: the inner line sits where a single one
        // would (offset 0) and the outer one clears it by its own half, the gap and the other half.
        await Assert.That(bands[0].Offset).IsEqualTo(0).Within(0.0001);
        await Assert.That(bands[1].Offset).IsEqualTo(6).Within(0.0001);
    }

    [Test]
    public async Task Triple_draws_three_nested_lines_from_the_box_outward()
    {
        // 1pt floors to one pixel, so the stack is five pixels: 0.6 line, 0.6 gap, and so on.
        var bands = BorderStroke.Bands(BorderLineStyle.Triple, 1);

        await Assert.That(bands.Length).IsEqualTo(3);
        await Assert.That(bands[0].Offset).IsEqualTo(0).Within(0.0001);
        await Assert.That(bands[1].Offset).IsEqualTo(2 * px).Within(0.0001);
        await Assert.That(bands[2].Offset).IsEqualTo(4 * px).Within(0.0001);
        // The flow reserves the DECLARED stack — five 1pt units — even though it draws five pixels.
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Triple, 1)).IsEqualTo(5).Within(0.0001);
    }

    /// <summary>
    /// Word's rectangles for the thin/thick families, left edge, innermost band first, as
    /// (thickness, gap before the next band) in points. From <c>_probe_bands</c>; the gap is what
    /// separates the bands' faces.
    /// </summary>
    public static IEnumerable<(string Style, double SizePoints, string Bands, string Gaps)> WordThinThickGeometry() =>
    [
        // SmallGap: thin = 1px, gap = 1px, thick = W. The THIN line is innermost on the left edge.
        ("ThinThickSmallGap", 3, "0.6, 3.0", "0.6"),
        ("ThinThickSmallGap", 12, "0.6, 12.0", "0.6"),
        ("ThickThinSmallGap", 3, "3.0, 0.6", "0.6"),
        ("ThinThickThinSmallGap", 6, "0.6, 6.0, 0.6", "0.6, 0.6"),
        // MediumGap: thin = W/2, gap = W/2 (floored to the grid), thick = W.
        ("ThinThickMediumGap", 3, "1.2, 3.0", "1.2"),
        ("ThinThickMediumGap", 6, "3.0, 6.0", "3.0"),
        ("ThickThinMediumGap", 12, "12.0, 6.0", "6.0"),
        ("ThinThickThinMediumGap", 6, "3.0, 6.0, 3.0", "3.0, 3.0"),
        // LargeGap: thin = 1px, thick = 2px, gap = W — the declared width goes into the GAP.
        ("ThinThickLargeGap", 3, "0.6, 1.2", "3.0"),
        ("ThinThickLargeGap", 12, "0.6, 1.2", "12.0"),
        ("ThickThinLargeGap", 6, "1.2, 0.6", "6.0"),
        ("ThinThickThinLargeGap", 6, "0.6, 1.2, 0.6", "6.0, 6.0"),
        // At sz=12 (1.5pt) W is 2px, so the medium family's halves are one pixel.
        ("ThinThickMediumGap", 1.5, "0.6, 1.2", "0.6"),
        ("ThinThickLargeGap", 1.5, "0.6, 1.2", "1.2")
    ];

    [Test]
    [MethodDataSource(nameof(WordThinThickGeometry))]
    public async Task Thin_thick_families_reproduce_Words_rectangles(string styleName, double sizePoints, string bandList, string gapList)
    {
        var style = Enum.Parse<BorderLineStyle>(styleName);
        var expectedBands = bandList.Split(',').Select(_ => double.Parse(_, CultureInfo.InvariantCulture)).ToArray();
        var expectedGaps = gapList.Split(',').Select(_ => double.Parse(_, CultureInfo.InvariantCulture)).ToArray();
        var bands = BorderStroke.Bands(style, sizePoints);

        await Assert.That(bands.Length).IsEqualTo(expectedBands.Length);
        for (var i = 0; i < bands.Length; i++)
        {
            await Assert.That(bands[i].Thickness).IsEqualTo(expectedBands[i]).Within(0.0001);
            if (i > 0)
            {
                var gap = bands[i].Offset - bands[i - 1].Offset - bands[i].Thickness / 2 - bands[i - 1].Thickness / 2;
                await Assert.That(gap).IsEqualTo(expectedGaps[i - 1]).Within(0.0001);
            }
        }
    }

    [Test]
    public async Task Asymmetric_families_mirror_on_the_right_and_bottom_edges()
    {
        // _probe_bands2, a four-sided thinThickSmallGap box at 6pt: the thick line sits at the
        // smaller coordinate on EVERY edge — outer on the top and left, inner on the right and
        // bottom — so the trailing edges get the reversed layout.
        var leading = BorderStroke.Bands(BorderLineStyle.ThinThickSmallGap, 6);
        var trailing = BorderStroke.Bands(BorderLineStyle.ThinThickSmallGap, 6, trailingEdge: true);

        await Assert.That(leading[0].Thickness).IsEqualTo(0.6).Within(0.0001);
        await Assert.That(leading[1].Thickness).IsEqualTo(6).Within(0.0001);
        await Assert.That(trailing[0].Thickness).IsEqualTo(6).Within(0.0001);
        await Assert.That(trailing[1].Thickness).IsEqualTo(0.6).Within(0.0001);

        // Same drawn stack, whichever way round — measured from the inner face, which
        // OutwardShift puts on the box (half the innermost band), to the outer face: 6 + 0.6 + 0.6.
        static double Span(BorderStroke.Band[] bands) => bands[0].Thickness / 2 + bands[^1].Offset + bands[^1].Thickness / 2;
        await Assert.That(Span(trailing)).IsEqualTo(Span(leading)).Within(0.0001);
        await Assert.That(Span(leading)).IsEqualTo(7.2).Within(0.0001);

        // The symmetric families are unaffected.
        var doubleLeading = BorderStroke.Bands(BorderLineStyle.Double, 3);
        var doubleTrailing = BorderStroke.Bands(BorderLineStyle.Double, 3, trailingEdge: true);
        await Assert.That(doubleTrailing[1].Offset).IsEqualTo(doubleLeading[1].Offset).Within(0.0001);
    }

    [Test]
    public async Task Bevels_are_three_touching_bands_shaded_in_page_direction()
    {
        // _probe_bands at 6pt, 808080 declared: 1.2pt at 2A2A2A, 6.0pt at 353535, 1.2pt at 7F7F7F
        // for the groove, the ridge the other way round. Total drawn 8.4pt, not the 9.0 a 1.5x
        // model gave — while the RESERVE is 1.5 + 6 + 1.5 = 9.0 (_probe_reserve: 9.08).
        var groove = BorderStroke.Bands(BorderLineStyle.ThreeDEngrave, 6);

        await Assert.That(groove.Length).IsEqualTo(3);
        // Innermost first on a leading edge: the light flank is inner, the dark flank outer.
        await Assert.That(groove[0].Thickness).IsEqualTo(1.2).Within(0.0001);
        await Assert.That(groove[0].Shade).IsEqualTo(1).Within(0.0001);
        await Assert.That(groove[1].Thickness).IsEqualTo(6).Within(0.0001);
        await Assert.That(groove[1].Shade).IsEqualTo(0.41).Within(0.0001);
        await Assert.That(groove[2].Thickness).IsEqualTo(1.2).Within(0.0001);
        await Assert.That(groove[2].Shade).IsEqualTo(0.33).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.ThreeDEngrave, 6)).IsEqualTo(9).Within(0.0001);
        // Touching: no gap between the bands.
        await Assert.That(groove[1].Offset - groove[0].Offset).IsEqualTo(3.6).Within(0.0001);

        var ridge = BorderStroke.Bands(BorderLineStyle.ThreeDEmboss, 6);
        await Assert.That(ridge[0].Shade).IsEqualTo(0.33).Within(0.0001);
        await Assert.That(ridge[2].Shade).IsEqualTo(1).Within(0.0001);

        // The flank draws floor(W/2) pixels, one at least, two at most, and reserves 0.75pt under a
        // 3pt core, 1.5pt from 3pt up (_probe_3dbox): at sz=12 Word drew 0.6 / 1.2 / 0.6, and
        // border_style_variants' sz=6 groove draws three single pixels (1.8pt) inside a box that
        // reserves 2.25pt an edge.
        var narrow = BorderStroke.Bands(BorderLineStyle.ThreeDEngrave, 1.5);
        await Assert.That(narrow[0].Thickness).IsEqualTo(0.6).Within(0.0001);
        await Assert.That(narrow[1].Thickness).IsEqualTo(1.2).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.ThreeDEngrave, 1.5)).IsEqualTo(3).Within(0.0001);
        var hairline = BorderStroke.Bands(BorderLineStyle.ThreeDEngrave, 0.75);
        await Assert.That(hairline[0].Thickness + hairline[1].Thickness + hairline[2].Thickness).IsEqualTo(1.8).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.ThreeDEngrave, 0.75)).IsEqualTo(2.25).Within(0.0001);

        // inset / outset carry no shading at any width.
        var inset = BorderStroke.Bands(BorderLineStyle.Inset, 6);
        await Assert.That(inset.Length).IsEqualTo(1);
        await Assert.That(inset[0].Shade).IsEqualTo(1).Within(0.0001);
        await Assert.That(inset[0].Thickness).IsEqualTo(6).Within(0.0001);
    }

    [Test]
    public async Task Extent_is_the_declared_point_stack_not_the_floored_paint()
    {
        // _probe_reserve (XPS baselines, Calibri 12, a bordered paragraph between two plain ones):
        // Word reserves the DECLARED stack in points and draws the grid-floored one. A 1pt single
        // reserved 0.97pt while drawing 0.6; a 3.5pt single 3.37 while drawing 3.0; a 1.5pt
        // double 4.56 (three 1.5s) while drawing 3.6. Reserving the drawn stack drifted
        // html_css_borders' thirteen boxes 9px up the page.
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Single, 1)).IsEqualTo(1).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.Single, 1)[0].Thickness).IsEqualTo(0.6).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Single, 3.5)).IsEqualTo(3.5).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Single, 2)).IsEqualTo(2).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.None, 2)).IsEqualTo(0).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Double, 1.5)).IsEqualTo(4.5).Within(0.0001);
        // The thin/thick units are 0.75pt and 1.5pt: thinThickLargeGap at 3pt reserves 0.75 + 3 + 1.5
        // (measured 5.17) and thinThickSmallGap 3 + 0.75 + 0.75 (measured 4.58).
        await Assert.That(BorderStroke.Extent(BorderLineStyle.ThinThickLargeGap, 3)).IsEqualTo(5.25).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.ThinThickSmallGap, 3)).IsEqualTo(4.5).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.ThinThickMediumGap, 6)).IsEqualTo(12).Within(0.0001);
    }

    [Test]
    [Arguments(0.75)]
    [Arguments(3.0)]
    [Arguments(6.0)]
    public async Task Tiled_styles_reserve_a_fixed_band_whatever_the_width(double widthPoints)
    {
        // Word fills these edges with bitmap tiles, never scaled by w:sz. _probe_bdrslope (twelve
        // top-bordered paragraphs a page) charged 3.002pt an edge for `wave` at sz 6 and 48, 5.254 for
        // `doubleWave` and 3.002 for `dashDotStroked` at sz 6, 24 and 48; _probe_bdrcell grew a
        // cell row by the same. doubleWave's tile is 4.8pt, which the grid floor draws it at.
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Wave, widthPoints)).IsEqualTo(3).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.DoubleWave, widthPoints)).IsEqualTo(5.25).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.DashDotStroked, widthPoints)).IsEqualTo(3).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Wave, widthPoints, BorderStroke.Scope.Cell)).IsEqualTo(3).Within(0.0001);

        var wave = BorderStroke.Bands(BorderLineStyle.Wave, widthPoints);
        var doubleWave = BorderStroke.Bands(BorderLineStyle.DoubleWave, widthPoints);
        await Assert.That(wave.Length).IsEqualTo(1);
        await Assert.That(wave[0].Thickness).IsEqualTo(3).Within(0.0001);
        await Assert.That(doubleWave.Length).IsEqualTo(1);
        await Assert.That(doubleWave[0].Thickness).IsEqualTo(8 * px).Within(0.0001);
        await Assert.That(BorderStroke.Bands(BorderLineStyle.DashDotStroked, widthPoints)[0].Thickness).IsEqualTo(3).Within(0.0001);

        // The tile's period, not a multiple of the width: 4.8pt.
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.DashDotStroked, widthPoints)!.Sum()).IsEqualTo(4.8f).Within(0.0001f);
    }

    [Test]
    public async Task A_wave_box_draws_its_zigzags_in_the_band_outside_the_text()
    {
        // _probe_bdrwave: the wave tile's inner face sits on the box line and the band grows
        // outward, as a 3pt single would. The zigzags draw about the band's centre line, so a top
        // edge's squiggle reaches no more than 0.25pt past the box line (Word's own ink reaches
        // 0.36, from the tile's extra pixel row). Centred on the box line, it had reached 1.68.
        var bands = BorderStroke.Bands(BorderLineStyle.Wave, 3);
        var shift = BorderStroke.OutwardShift(bands, BorderStroke.Scope.Paragraph);
        var centre = bands[0].Offset + shift;
        var lowest = BorderStroke.Waves(BorderLineStyle.Wave).Max(_ => -_.Offset + _.Amplitude / 2 + _.Thickness / 2);

        await Assert.That(centre).IsEqualTo(1.5).Within(0.0001);
        await Assert.That(centre - lowest).IsGreaterThan(-0.25);
    }

    [Test]
    [Arguments(1.5)]
    [Arguments(6.0)]
    public async Task A_shadowed_paragraph_edge_reserves_its_width_again(double widthPoints)
    {
        // _probe_shadowslope, ten boxes a page against unshadowed ones: a box flagged on all four
        // edges stood 3.003 and 12.011pt taller at 1.5 and 6pt, one flagged on the top or the
        // bottom edge alone 1.503 and 6.005. w:frame moved nothing.
        var plain = new BorderEdge
        {
            IsVisible = true,
            Style = BorderLineStyle.Single,
            WidthPoints = widthPoints
        };

        await Assert.That(BorderStroke.ParagraphEdgeReserve(plain)).IsEqualTo(widthPoints).Within(0.0001);
        await Assert.That(BorderStroke.ParagraphEdgeReserve(plain with { Shadow = true })).IsEqualTo(2 * widthPoints).Within(0.0001);
        await Assert.That(BorderStroke.ParagraphEdgeReserve(plain with { Frame = true })).IsEqualTo(widthPoints).Within(0.0001);
        await Assert.That(BorderStroke.ParagraphEdgeReserve(plain with { Shadow = true, Style = BorderLineStyle.None })).IsEqualTo(0);
    }

    [Test]
    public async Task A_narrow_multi_line_border_is_floored_rather_than_collapsed()
    {
        // sz=6 is 0.75pt, which split three ways would be 0.25pt a line — invisible at any DPI a
        // document is read at. Word floors each unit to one grid pixel instead and lets the stack
        // exceed w:sz: its own render draws this double as two 1px lines with a 1px gap.
        var bands = BorderStroke.Bands(BorderLineStyle.Double, 0.75);

        await Assert.That(bands.Length).IsEqualTo(2);
        await Assert.That(bands[0].Thickness).IsEqualTo(px).Within(0.0001);
        var gap = bands[1].Offset - bands[0].Offset - bands[0].Thickness / 2 - bands[1].Thickness / 2;
        await Assert.That(gap).IsEqualTo(px).Within(0.0001);
    }

    [Test]
    public async Task Every_band_stacks_outward_so_none_intrudes_on_the_content()
    {
        // Bands that straddle the box put a wide stack's innermost line INSIDE the text, and bands
        // drawn across the original box extent leave the corners open. Offsets are outward-only and
        // the painters expand each band's span by the same amount, which closes them into concentric
        // rectangles.
        foreach (var style in new[]
                 {
                     BorderLineStyle.Double,
                     BorderLineStyle.Triple,
                     BorderLineStyle.ThinThickLargeGap,
                     BorderLineStyle.ThreeDEngrave,
                     BorderLineStyle.ThreeDEmboss,
                     BorderLineStyle.Single
                 })
        {
            foreach (var trailing in new[]
                     {
                         false,
                         true
                     })
            {
                var bands = BorderStroke.Bands(style, 3, trailingEdge: trailing);
                await Assert.That(bands[0].Offset).IsEqualTo(0).Within(0.0001);
                foreach (var band in bands)
                {
                    await Assert.That(band.Offset).IsGreaterThanOrEqualTo(0);
                }

                for (var i = 1; i < bands.Length; i++)
                {
                    // Strictly outward, and never overlapping the band it stacks on.
                    var clearance = bands[i].Offset - bands[i - 1].Offset
                                                    - bands[i].Thickness / 2 - bands[i - 1].Thickness / 2;
                    await Assert.That(clearance).IsGreaterThanOrEqualTo(-0.0001);
                }
            }
        }
    }

    [Test]
    public async Task A_cell_stack_is_the_paragraph_stack_on_the_grid_in_page_order()
    {
        // _probe_cellfam (XPS): a cell's families are the paragraph families band for band, floored
        // to the 120-dpi grid, and laid out in page order on every edge — nothing is mirrored.
        static BorderEdge Edge(BorderLineStyle style, double width) => new()
        {
            IsVisible = true,
            Style = style,
            WidthPoints = width
        };

        var single = BorderStroke.CellStack(Edge(BorderLineStyle.Single, 1.5));
        await Assert.That(single.Length).IsEqualTo(1);
        await Assert.That(single[0].Thickness).IsEqualTo(1.2).Within(0.0001);

        // A 1pt rule draws one pixel; a 0.5pt one is floored UP to the pixel minimum.
        await Assert.That(BorderStroke.CellStack(Edge(BorderLineStyle.Single, 1))[0].Thickness).IsEqualTo(0.6).Within(0.0001);
        await Assert.That(BorderStroke.CellStack(Edge(BorderLineStyle.Single, 0.5))[0].Thickness).IsEqualTo(0.6).Within(0.0001);

        // double at 3pt: 3 / gap 3 / 3, measured (0-3), (6-9) on every edge.
        var cellDouble = BorderStroke.CellStack(Edge(BorderLineStyle.Double, 3));
        await Assert.That(cellDouble.Select(_ => _.Thickness)).IsEquivalentTo([3.0, 3.0, 3.0]);
        await Assert.That(cellDouble[1].Shade).IsNull();

        // thinThickSmallGap at 3pt: thick 3, gap 1px, thin 1px — thick FIRST (top / left).
        var smallGap = BorderStroke.CellStack(Edge(BorderLineStyle.ThinThickSmallGap, 3));
        await Assert.That(smallGap.Select(_ => _.Thickness)).IsEquivalentTo([3.0, 0.6, 0.6]);

        // A groove at 6pt: 2px flank at 0.33, 6pt core at 0.41, 2px flank at 1.0, measured
        // (0.6-1.8) 2A2A2A, (1.8-7.8) 353535, (7.8-9.0) 7F7F7F.
        var groove = BorderStroke.CellStack(Edge(BorderLineStyle.ThreeDEngrave, 6));
        await Assert.That(groove.Select(_ => _.Thickness)).IsEquivalentTo([1.2, 6.0, 1.2]);
        await Assert.That(groove.Select(_ => _.Shade ?? 0)).IsEquivalentTo([0.33, 0.41, 1.0]);

        // The reserve is the DECLARED stack, as for a paragraph edge: a 1pt single reserves 1pt.
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Single, 1, BorderStroke.Scope.Cell)).IsEqualTo(1).Within(0.0001);
        await Assert.That(BorderStroke.Extent(BorderLineStyle.Double, 3, BorderStroke.Scope.Cell)).IsEqualTo(9).Within(0.0001);
    }

    [Test]
    public async Task Cell_edges_hang_down_from_their_grid_line_and_straddle_it_sideways()
    {
        // _probe_cellw (XPS, single at nine widths): the top edge's band starts ON the row's top
        // face; an interior row's bottom edge hangs below its bottom face (into the row under it,
        // which draws the same rectangle as its own top edge); the last row's bottom edge starts
        // the reserved stack above its bottom face; the verticals are centred on the grid line.
        var edge = new BorderEdge
        {
            IsVisible = true,
            Style = BorderLineStyle.Single,
            WidthPoints = 6
        };
        var borders = new CellBorders
        {
            Top = edge,
            Bottom = edge,
            Left = edge,
            Right = edge
        };

        var interior = BorderStroke.CellEdgeLines(x: 100, y: 200, width: 50, height: 30, borders, bottomInset: 0);
        var top = interior.Single(_ => _.Horizontal &&
                                       _.Edge == borders.Top && _.At < 215);
        var bottom = interior.Single(_ => _ is {Horizontal: true, At: > 215});
        var left = interior.Single(_ => _ is {Horizontal: false, At: < 125});
        var right = interior.Single(_ => _ is {Horizontal: false, At: > 125});

        await Assert.That(top.At).IsEqualTo(203).Within(0.0001);
        await Assert.That(top.Thickness).IsEqualTo(6).Within(0.0001);
        await Assert.That(bottom.At).IsEqualTo(233).Within(0.0001);
        await Assert.That(left.At).IsEqualTo(100).Within(0.0001);
        await Assert.That(right.At).IsEqualTo(150).Within(0.0001);

        // The horizontals reach the verticals' outer faces and the verticals the bottom band's bottom face.
        await Assert.That(top.From).IsEqualTo(97).Within(0.0001);
        await Assert.That(top.To).IsEqualTo(153).Within(0.0001);
        await Assert.That(left.From).IsEqualTo(200).Within(0.0001);
        await Assert.That(left.To).IsEqualTo(236).Within(0.0001);

        // The last row reserved its 6pt bottom edge inside the box: the band sits on the face.
        var last = BorderStroke.CellEdgeLines(100, 200, 50, 30, borders, bottomInset: 6);
        await Assert.That(last.Single(_ => _ is {Horizontal: true, At: > 215}).At).IsEqualTo(227).Within(0.0001);
        await Assert.That(last.Single(_ => _ is {Horizontal: false, At: < 125}).To).IsEqualTo(230).Within(0.0001);
    }

    [Test]
    public async Task Asymmetric_cell_families_keep_page_order_on_every_edge()
    {
        // _probe_cellfam: thinThickSmallGap draws its thick line at the smaller coordinate on all
        // four sides — outer on the top and left, INNER on the bottom and right — unlike a paragraph
        // box, where the painters mirror the trailing edges.
        var edge = new BorderEdge
        {
            IsVisible = true,
            Style = BorderLineStyle.ThinThickSmallGap,
            WidthPoints = 3
        };
        var borders = new CellBorders
        {
            Top = edge,
            Bottom = edge,
            Left = edge,
            Right = edge
        };
        var lines = BorderStroke.CellEdgeLines(100, 200, 50, 30, borders, bottomInset: 4.5);

        var bottomLines = lines.Where(_ => _ is {Horizontal: true, At: > 215}).OrderBy(_ => _.At).ToList();
        await Assert.That(bottomLines.Select(_ => _.Thickness)).IsEquivalentTo([3.0, 0.6]);
        await Assert.That(bottomLines[0].At).IsEqualTo(225.5 + 1.5).Within(0.0001);

        var rightLines = lines.Where(_ => _ is {Horizontal: false, At: > 125}).OrderBy(_ => _.At).ToList();
        await Assert.That(rightLines.Select(_ => _.Thickness)).IsEquivalentTo([3.0, 0.6]);
        // Stack 4.2 wide centred on x=150: thick from 147.9, thin ending at 152.1.
        await Assert.That(rightLines[0].At).IsEqualTo(147.9 + 1.5).Within(0.0001);
        await Assert.That(rightLines[1].At).IsEqualTo(152.1 - 0.3).Within(0.0001);
    }

    [Test]
    public async Task Dash_patterns_scale_with_the_drawn_width()
    {
        // Word's dashes grow with the border: a 3pt dashed edge has visibly longer dashes than a
        // 0.5pt one, so the pattern is expressed in multiples of the width rather than absolutely.
        // _probe_dashes' XPS gives the multiples, of the width the band is drawn at: dashed is 3 1
        // at 6pt and at 1pt, which Word strokes 0.6pt thick.
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.Dashed, 6)).IsEquivalentTo([18f, 6f], CollectionOrdering.Matching);
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.Dashed, px)![1]).IsEqualTo(0.6f).Within(0.0001f);

        // dashSmallGap's tile is 5 widths: a dash of 4 and a gap of 1.
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.DashSmallGap, 6)).IsEquivalentTo([24f, 6f], CollectionOrdering.Matching);

        // Dotted is on/off square; dotDotDash carries the two dots before its dash.
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.Dotted, 1)).IsEquivalentTo([1f, 1f]);
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.DotDotDash, 1)).IsEquivalentTo([3f, 1f, 1f, 1f, 1f, 1f], CollectionOrdering.Matching);
        // Solid styles opt out entirely.
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.Single, 1)).IsNull();
        await Assert.That(BorderStroke.DashPattern(BorderLineStyle.Double, 1)).IsNull();
    }

    [Test]
    public async Task Distinct_ooxml_styles_stay_distinct_so_border_groups_do_not_merge()
    {
        // The regression this whole model exists to prevent: these four collapsed to `Single`,
        // which made ParagraphProperties.SharesBorderGroupWith read four differently-bordered
        // paragraphs as one group and draw a single box around the lot.
        static BorderEdge Edge(BorderLineStyle style) => new()
        {
            IsVisible = true,
            WidthPoints = 0.75,
            ColorHex = "808080",
            Style = style
        };

        var styles = new[]
        {
            BorderLineStyle.ThreeDEngrave,
            BorderLineStyle.ThreeDEmboss,
            BorderLineStyle.Inset,
            BorderLineStyle.Outset
        };

        var edges = styles.Select(Edge).ToList();
        foreach (var edge in edges)
        {
            var matches = edges.Count(_ => _ == edge);
            await Assert.That(matches).IsEqualTo(1);
        }
    }

    [Test]
    public async Task Paragraph_stack_shifts_outward_by_half_its_innermost_line()
    {
        // Word strokes a paragraph border outward from the box: probed at 3pt, 6pt and 12pt
        // (_probe_pbdr), a left-only border's INNER edge stays put while its outer edge moves.
        // Half the innermost thickness is what puts that face on the box.
        var single = BorderStroke.Bands(BorderLineStyle.Single, 3);

        await Assert.That(BorderStroke.OutwardShift(single, BorderStroke.Scope.Paragraph)).IsEqualTo(1.5).Within(0.0001);
    }

    [Test]
    public async Task Shift_uses_the_innermost_line_so_the_stack_keeps_its_gaps()
    {
        // A double's three units are all the declared width, so the shift is half of ONE line and
        // every band moves by the same amount — the gaps Bands measured are untouched.
        var bands = BorderStroke.Bands(BorderLineStyle.Double, 3);
        var shift = BorderStroke.OutwardShift(bands, BorderStroke.Scope.Paragraph);

        await Assert.That(shift).IsEqualTo(1.5).Within(0.0001);
        // Inner face on the box, outer face at the full Extent — which is what the flow reserves.
        await Assert.That(bands[0].Offset + shift - bands[0].Thickness / 2).IsEqualTo(0).Within(0.0001);
        await Assert.That(bands[^1].Offset + shift + bands[^1].Thickness / 2)
            .IsEqualTo(BorderStroke.Extent(BorderLineStyle.Double, 3)).Within(0.0001);
    }

    [Test]
    public async Task Page_edges_are_paragraph_edges_on_the_grid_from_their_inner_face()
    {
        // _probe_pgbdr: a 1.5pt double draws 1.2/1.2/1.2 and the thin/thick family keeps page order —
        // the thick line innermost on the bottom edge — stacking outward from the inner face.
        var page = BorderStroke.Bands(BorderLineStyle.Double, 1.5, BorderStroke.Scope.Page);
        var paragraph = BorderStroke.Bands(BorderLineStyle.Double, 1.5);

        await Assert.That(page.Select(_ => (_.Offset, _.Thickness))).IsEquivalentTo(paragraph.Select(_ => (_.Offset, _.Thickness)));
        await Assert.That(page[0].Thickness).IsEqualTo(1.2).Within(0.0001);
        await Assert.That(BorderStroke.OutwardShift(page, BorderStroke.Scope.Page)).IsEqualTo(0.6).Within(0.0001);
        await Assert.That(BorderStroke.OutwardShift([], BorderStroke.Scope.Paragraph)).IsEqualTo(0);

        var bottom = BorderStroke.Bands(BorderLineStyle.ThinThickSmallGap, 3, BorderStroke.Scope.Page, trailingEdge: true);
        var top = BorderStroke.Bands(BorderLineStyle.ThinThickSmallGap, 3, BorderStroke.Scope.Page);
        await Assert.That(bottom[0].Thickness).IsEqualTo(3).Within(0.0001);
        await Assert.That(top[0].Thickness).IsEqualTo(0.6).Within(0.0001);

        // Text-offset frame: the inner face sits the space outside the margin; page-offset: the
        // outer face sits the space from the edge, so the inner face is one drawn stack further in.
        var edge = new BorderEdge
        {
            IsVisible = true,
            WidthPoints = 3
        };
        var settings = new PageSettings
        {
            WidthPoints = 612,
            HeightPoints = 792,
            MarginTop = 72,
            MarginBottom = 72,
            MarginLeft = 72,
            MarginRight = 72
        };
        var text = new PageBorders
        {
            Top = edge,
            Bottom = edge,
            Left = edge,
            Right = edge,
            TopSpacePoints = 24,
            BottomSpacePoints = 24,
            LeftSpacePoints = 24,
            RightSpacePoints = 24,
            MeasureFromText = true
        };
        var (textX, textY, textWidth, textHeight) = text.EdgeRect(settings);
        await Assert.That(textX).IsEqualTo(48).Within(0.001);
        await Assert.That(textY).IsEqualTo(48).Within(0.001);
        await Assert.That(textX + textWidth).IsEqualTo(564).Within(0.001);
        await Assert.That(textY + textHeight).IsEqualTo(744).Within(0.001);

        var fromPage = text with
        {
            MeasureFromText = false
        };
        var (pageX, _, pageWidth, _) = fromPage.EdgeRect(settings);
        await Assert.That(pageX).IsEqualTo(27).Within(0.001);
        await Assert.That(pageX + pageWidth).IsEqualTo(585).Within(0.001);
    }

    [Test]
    public async Task On_a_word_page_vertical_cell_edges_snap_to_the_grid_from_the_rounded_table_edge()
    {
        // _probe_colsweep (XPS, 2026-12-17): the table's left edge is rounded to a whole 120-dpi pixel
        // first (72.15pt is 120.25px, so 120), each grid line is that plus its offset rounded half up,
        // and an n-pixel stack starts ceil(n/2) pixels before it.
        static BorderEdge Edge(double width) => new()
        {
            IsVisible = true,
            Style = BorderLineStyle.Single,
            WidthPoints = width
        };

        static double RightRule(double width, double cellWidth) =>
            BorderStroke.CellEdgeLines(72.15, 100, cellWidth, 20, CellBorders.Uniform(Edge(width)), 0, gridOrigin: 72.15)
                .Single(_ => _ is {Horizontal: false, At: > 150}).At;

        // 2009 twips on: 287.42px rounds to 287, and the one-pixel rule is 286 to 287.
        await Assert.That(RightRule(0.5, 100.45)).IsEqualTo(286.5 * 0.6).Within(0.0001);
        // 2010 twips on: 287.5px rounds up to 288.
        await Assert.That(RightRule(0.5, 100.5)).IsEqualTo(287.5 * 0.6).Within(0.0001);
        // A 3pt rule is five pixels, 285 to 290.
        await Assert.That(RightRule(3, 100.5)).IsEqualTo(287.5 * 0.6).Within(0.0001);
        // A 1.5pt rule is two, 287 to 289.
        await Assert.That(RightRule(1.5, 100.5)).IsEqualTo(288 * 0.6).Within(0.0001);

        // Off a Word page the edge is centred where the layout put it.
        var unsnapped = BorderStroke.CellEdgeLines(72.15, 100, 100.45, 20, CellBorders.Uniform(Edge(0.5)), 0)
            .Single(_ => _ is {Horizontal: false, At: > 150});
        await Assert.That(unsnapped.At).IsEqualTo(172.6).Within(0.0001);
    }
}
