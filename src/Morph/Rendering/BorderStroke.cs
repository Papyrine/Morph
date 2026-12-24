/// <summary>
/// Turns a <see cref="BorderEdge"/> into the concrete lines a painter strokes, so Skia, ImageSharp
/// and PDF cannot drift apart on what "double" or "dotDash" means.
///
/// <para><b>Bands.</b> A PARAGRAPH border is built on Word's 120-dpi layout grid, one 0.6pt pixel
/// at a time, with the declared <c>w:sz</c> floored to that grid — see <see cref="ParagraphBands"/>
/// for the per-family rules, all XPS-read. A CELL border is the same stack on the same grid, placed
/// by Word's cell geometry instead of outward from a box — see <see cref="CellEdgeLines(PlacedTableRow, PlacedCell, CellBorders, bool)"/>. A PAGE
/// border is the paragraph stack again, grown outward from the inner face
/// <see cref="PageBorders.EdgeRect"/> returns (XPS-read on <c>_probe_pgbdr</c>, 2026-09-05). Offsets
/// come back relative to the edge's box line, innermost band first, so a plain <c>single</c> draws
/// one band at offset 0.</para>
///
/// <para><b>Dashes.</b> Patterns are multiples of the width a band is DRAWN at, which is how Word
/// scales them: a 3pt dashed border has visibly longer dashes than a 0.5pt one, and a 1pt one,
/// drawn as one 0.6pt pixel, has the dashes of 0.6pt. Word strokes each edge between its inner
/// corners with the pattern starting at the first of them, and draws the corners solid — see
/// <see cref="DashSpans"/>.</para>
///
/// <para><b>Bevels.</b> <c>threeDEngrave</c> and <c>threeDEmboss</c> are NOT a line/gap layout —
/// Word draws one contiguous block of three shades (a paragraph's exact rectangles are in
/// <see cref="ParagraphBands"/>), in opposite order for the two. <c>inset</c> and <c>outset</c>
/// carry no shading at all: at <c>sz=48</c> both are solid at the declared grey. First measured at
/// 6pt (<c>_probe_bevel</c>), because at the 0.75pt the fixture used originally every one of these
/// collapses to 1-2px and antialiasing is indistinguishable from a light line — reading `outset` at
/// that size suggested a highlight that does not exist.</para>
///
/// <para><b>Waves.</b> <c>wave</c> and <c>doubleWave</c> are a triangular zigzag of FIXED geometry —
/// Word ignores <c>w:sz</c> for them entirely, which is only visible if the probe sweeps widths. Each
/// is ONE band of a fixed reserve (<see cref="ParagraphLayout"/>), placed like any band, with the
/// zigzag drawn along it in place of a solid line. <see cref="Waves"/> carries the measurements and
/// <see cref="WavePoints"/> generates the shared vertex list, so the painters cannot draw different
/// squiggles.</para>
/// </summary>
static class BorderStroke
{
    /// <summary>
    /// One stroked line within a border edge. <paramref name="Offset"/> is how far OUTWARD the
    /// line's centre sits from the border box, in points — always zero or positive, with the
    /// innermost band at zero so a plain <c>single</c> border draws exactly where it always did.
    /// <paramref name="Shade"/> multiplies the declared colour (1 = as declared, below 1 darker)
    /// for the bevel styles.
    ///
    /// <para>A painter must expand the line's SPAN by the same offset as well as displacing it, so
    /// the four edges' bands close into concentric rectangles. Drawing each band across the
    /// original box extent instead leaves the corners open — the verticals come out as stubs
    /// beside full-width horizontals — and stacking inward puts the innermost line through the
    /// text (a `triple` box rendered its label as "riple").</para>
    /// </summary>
    internal readonly record struct Band(double Offset, double Thickness, double Shade = 1);

    static readonly Band[] singleBand = [new(0, 1)];

    /// <summary>
    /// One zigzag within a <c>wave</c>/<c>doubleWave</c> edge. <paramref name="Offset"/> is how far
    /// its centre line sits from the centre line of the band it is drawn in (<see cref="Bands"/>,
    /// <see cref="CellEdgeLines(PlacedTableRow, PlacedCell, CellBorders, bool)"/>), in points across the edge.
    /// </summary>
    internal readonly record struct WaveBand(double Offset, double Amplitude, double Period, double Thickness);

    // Word draws the wave styles as a triangular zigzag of FIXED size — the geometry ignores w:sz
    // entirely. Measured off _probe_wave, which declares both styles at sz=6, 12, 24 and 48 (0.75pt
    // to 6pt): every width renders the identical squiggle, 7px tall for `wave` and 11px for
    // `doubleWave` at 150 DPI. Peak-to-peak spacing averaged over 67 and 84 cycles is 12.51px
    // (6.00pt) and 10.01px (4.81pt). Each zigzag runs peak-to-trough about 5px (2.4pt) for `wave`
    // and 4px (1.92pt) for the two in `doubleWave`, which sit 5px (2.4pt) apart, and both stroke at
    // roughly a hairline. The XPS says why (_probe_bdrwave, 2026-12-16): Word fills each edge with
    // bitmap tiles of 0.75pt pixels — 6 x 3pt for `wave` and 4.8 x 4.8pt for `doubleWave` — so the
    // period is the tile's and the zigzags fill the band the tile occupies (ParagraphLayout).
    const double waveStrokePoints = 0.5;

    static readonly WaveBand[] singleWave = [new(0, 2.86, 6.0, waveStrokePoints)];

    static readonly WaveBand[] doubleWave =
    [
        new(-1.2, 1.92, 4.8, waveStrokePoints),
        new(1.2, 1.92, 4.8, waveStrokePoints)
    ];

    /// <summary>
    /// The zigzags making up a wave edge, or empty for every other style. A painter that gets a
    /// non-empty result strokes these along the edge's band, in place of a solid line.
    /// </summary>
    internal static WaveBand[] Waves(BorderLineStyle style) => style switch
    {
        BorderLineStyle.Wave => singleWave,
        BorderLineStyle.DoubleWave => doubleWave,
        _ => []
    };

    /// <summary>
    /// Vertices of one zigzag, as (distance along the edge, displacement across it). The across
    /// value alternates between the two extremes every half period, so a painter maps them onto
    /// its own axes and strokes the polyline. Shared so the three backends cannot draw different
    /// squiggles.
    /// </summary>
    internal static List<(double Along, double Across)> WavePoints(double from, double to, double period, double amplitude)
    {
        var points = new List<(double, double)>();
        if (period <= 0 || to <= from)
        {
            return points;
        }

        var half = period / 2;
        var peak = amplitude / 2;
        var up = true;
        for (var along = from; along < to + half; along += half)
        {
            points.Add((Math.Min(along, to), up ? -peak : peak));
            up = !up;
        }

        return points;
    }

    /// <summary>
    /// Which border a stroke belongs to. Word does not scale the two the same way — see the
    /// <c>perLine</c> comment in <see cref="Bands"/> — so the caller has to say.
    /// </summary>
    internal enum Scope
    {
        Paragraph,
        Cell,

        /// <summary>
        /// A <c>w:pgBorders</c> page frame: the same grid-floored, page-ordered stack as a
        /// paragraph edge, stacked outward from the inner face <see cref="PageBorders.EdgeRect"/>
        /// returns (2026-09-05, <c>_probe_pgbdr</c>). Kept distinct so the reserve helpers can still
        /// tell the two apart.
        /// </summary>
        Page
    }

    /// <summary>
    /// The lines making up this edge, innermost first, thicknesses already scaled from
    /// <paramref name="totalWidth"/>. Returns empty for a style that draws nothing.
    /// <paramref name="trailingEdge"/> is true for the right and bottom edges: the asymmetric
    /// paragraph families are laid out in PAGE direction, not inside-out, so those two edges get
    /// the mirror image of the top and left ones (see <see cref="ParagraphBands"/>). A cell edge is
    /// not stacked outward from a box at all — its painters take <see cref="CellEdgeLines(PlacedTableRow, PlacedCell, CellBorders, bool)"/>.
    /// </summary>
    internal static Band[] Bands(BorderLineStyle style, double totalWidth, Scope scope = Scope.Paragraph, bool trailingEdge = false)
    {
        if (totalWidth <= 0 || style == BorderLineStyle.None)
        {
            return [];
        }

        // A page frame is built exactly like a paragraph edge — the grid-floored stack in page
        // order, growing outward from the inner face (PageBorders.EdgeRect gives that face).
        // XPS-read on _probe_pgbdr (single at 0.75/3/6pt, double 1.5pt, thinThickSmallGap 3pt,
        // text and page offsets): a 0.75pt single draws 0.6, a 1.5pt double 1.2/1.2/1.2, and the
        // thin/thick family keeps page order on every edge — the thick line outermost on the top and
        // left, INNERMOST on the bottom and right — not the declared width unfloored with the thin
        // line outside.
        return ParagraphBands(style, totalWidth, trailingEdge);
    }

    // One pixel of Word's 120-dpi layout grid, the unit every paragraph border is built from.
    const double gridPoints = WordPixel.Points;

    // The two bevel shades, from an 808080 declaration drawing 2A2A2A (42/128) and 353535 (53/128).
    const double bevelFlankShade = 0.33;
    const double bevelCoreShade = 0.41;

    /// <summary>
    /// A paragraph border on Word's own grid. XPS-read (<c>_probe_bands</c>: fifteen styles at
    /// <c>w:sz</c> 12/24/48/96 as left-only borders; <c>_probe_bands2</c>: four-sided boxes and
    /// odd widths), every band is a whole number of 120-dpi pixels (0.6pt), and the declared width
    /// itself is FLOORED to that grid with a one-pixel minimum — <c>sz=9</c> (1.875px) draws 1px,
    /// <c>sz=13</c> (2.71px) 2px, <c>sz=28</c> (5.83px) 5px, so a 1pt rule is 0.6pt and a 1.5pt
    /// rule 1.2pt. The families, in page order (top-to-bottom / left-to-right), W being the declared
    /// width — every unit is a POINT quantity (<see cref="ParagraphLayout"/>) that the paint floors
    /// to the grid, and the flow reserves unfloored:
    /// <list type="bullet">
    /// <item><c>double</c> / <c>triple</c>: lines of W with gaps of W — the per-line rule.</item>
    /// <item>SmallGap: the thin line and the gap are 0.75pt each (one pixel drawn), the thick line is W.</item>
    /// <item>MediumGap: the thin line and the gap are W/2 each, the thick W.</item>
    /// <item>LargeGap: the thin line is 0.75pt, the thick line 1.5pt (two pixels drawn), and the gap
    /// is W — which is why this family looked as if it "divided" the declared width.</item>
    /// <item><c>threeDEngrave</c> / <c>threeDEmboss</c>: three touching bands — a flank, a core of
    /// W, a second flank — shaded 0.33 / 0.41 / 1.0 of the declared colour for the groove and
    /// 1.0 / 0.41 / 0.33 for the ridge. The flank RESERVES 1.5pt whatever W is (the 0.75pt groove
    /// in border_style_variants reserves 3.75pt an edge while drawing 1.8) and DRAWS half of W
    /// floored, between one and two pixels: 1px at 0.75 and 1.5pt, 2px from 3pt up.</item>
    /// <item><c>inset</c> / <c>outset</c> and every single-line style: one band of W.</item>
    /// </list>
    /// The asymmetric families are NOT inside-out symmetric: a four-sided <c>thinThickSmallGap</c>
    /// box draws its thick line at the smaller coordinate on every edge (outer on the top and left,
    /// INNER on the right and bottom), and the bevels shade in the same page direction. Hence
    /// <paramref name="trailingEdge"/>: the layout is built in page order and reversed for the
    /// right and bottom edges before stacking outward from the box.
    /// </summary>
    static Band[] ParagraphBands(BorderLineStyle style, double totalWidth, bool trailingEdge)
    {
        var layout = FlooredLayout(style, totalWidth);

        // Page order is outermost-first on the top and left edges; the right and bottom edges read
        // the same page order from the inside out.
        if (trailingEdge)
        {
            Array.Reverse(layout);
        }

        // Walk from the innermost band outward: it sits on the box at offset 0, and each further
        // band clears its predecessor by half of each plus any gap between them.
        var bands = new List<Band>();
        var offset = 0d;
        var previousThickness = 0d;
        var pendingGap = 0d;
        for (var i = layout.Length - 1; i >= 0; i--)
        {
            var (thickness, shade) = layout[i];
            if (shade == null)
            {
                pendingGap += thickness;
                continue;
            }

            if (bands.Count > 0)
            {
                offset += previousThickness / 2 + pendingGap + thickness / 2;
            }

            bands.Add(new(offset, thickness, shade.Value));
            previousThickness = thickness;
            pendingGap = 0;
        }

        return [.. bands];
    }

    // Word's thin unit and its "two-pixel" unit are POINT quantities — 0.75pt (sz=6) and 1.5pt
    // (sz=12) — that happen to floor to one and two grid pixels when drawn.
    const double hairPoints = 0.75;
    const double twoPoints = 1.5;

    // What the tiled styles reserve an edge, whatever w:sz declares. _probe_bdrslope (2026-12-16):
    // twelve top-bordered paragraphs a page, the per-edge charge read off the page's last baseline —
    // 3.002 for `wave` at sz 6 and 48, 5.254 for `doubleWave` at both, 3.002 for `dashDotStroked`
    // at sz 6, 24 and 48, against 0.752 and 6.007 for `single` at sz 6 and 48. _probe_bdrcell: a
    // cell row grows by the same, and the bitmap tile Word draws hugs the box or grid line — 3pt
    // for `wave` and `dashDotStroked`, 4.8pt for `doubleWave`, its other 0.45 left clear.
    const double waveReserve = 3.0;
    const double doubleWaveReserve = 5.25;
    const double dashDotStrokedReserve = 3.0;

    /// <summary>
    /// A paragraph family's stack in POINTS and in page order, before the grid floor — (thickness,
    /// shade), a null shade being a gap. This is what the flow reserves (<see cref="Extent"/>):
    /// <c>_probe_reserve</c> (XPS baselines of a bordered paragraph between two plain ones, Calibri
    /// 12) measured the per-edge reserve at the DECLARED stack, not the drawn one — a 1pt single
    /// reserves 0.97pt while drawing 0.6, a 3.5pt single 3.37 while drawing 3.0, `double` at 1.5pt
    /// 4.56 (three 1.5s) while drawing 3.6, `triple` at 1.5pt 7.56, `thinThickSmallGap` at 3pt
    /// 4.58 (3 + 0.75 + 0.75) while drawing 4.2, `thinThickLargeGap` at 3pt 5.17 (0.75 + 3 + 1.5)
    /// while drawing 4.8, and the 6pt groove 9.08 (1.5 + 6 + 1.5) while drawing 8.4. Reserving the
    /// drawn stack instead drifted html_css_borders' thirteen boxes 9px up the page.
    /// </summary>
    static (double Points, double? Shade, double? Drawn)[] ParagraphLayout(BorderLineStyle style, double w)
    {
        var half = w / 2;
        // A bevel flank draws floor(W/2) pixels, capped at two, and reserves Word's thin unit below a
        // 3pt core and its two-pixel unit from 3pt up. _probe_3dbox (2026-10-28, boxed 12pt Arial
        // paragraphs at w:sz 4 to 96, pitch off the XPS against single boxes of the same w:sz): both
        // bevels stood 1.1 to 1.9pt taller than single from sz 4 to 22 and 3.0 to 3.1pt from sz 24 to
        // 48, the step falling between 22 and 24. A flat 1.5pt set border_style_variants' 0.75pt
        // groove and ridge boxes 3.8 and 5.1pt taller than Word's.
        var flank = twoPoints;
        if (w < 3)
        {
            flank = hairPoints;
        }

        var flankDrawn = Math.Min(2 * gridPoints, GridFloor(half));
        return style switch
        {
            // Fixed whatever w:sz says: the tile Word fills the edge with. Each reserves its whole band,
            // and the grid floor takes doubleWave's 5.25 to the 4.8 its tile draws.
            BorderLineStyle.Wave => [(waveReserve, 1, null)],
            BorderLineStyle.DoubleWave => [(doubleWaveReserve, 1, null)],
            BorderLineStyle.DashDotStroked => [(dashDotStrokedReserve, 1, null)],
            BorderLineStyle.Double => [(w, 1, null), (w, null, null), (w, 1, null)],
            BorderLineStyle.Triple => [(w, 1, null), (w, null, null), (w, 1, null), (w, null, null), (w, 1, null)],
            BorderLineStyle.ThinThickSmallGap => [(w, 1, null), (hairPoints, null, null), (hairPoints, 1, null)],
            BorderLineStyle.ThickThinSmallGap => [(hairPoints, 1, null), (hairPoints, null, null), (w, 1, null)],
            BorderLineStyle.ThinThickThinSmallGap => [(hairPoints, 1, null), (hairPoints, null, null), (w, 1, null), (hairPoints, null, null), (hairPoints, 1, null)],
            BorderLineStyle.ThinThickMediumGap => [(w, 1, null), (half, null, null), (half, 1, null)],
            BorderLineStyle.ThickThinMediumGap => [(half, 1, null), (half, null, null), (w, 1, null)],
            BorderLineStyle.ThinThickThinMediumGap => [(half, 1, null), (half, null, null), (w, 1, null), (half, null, null), (half, 1, null)],
            BorderLineStyle.ThinThickLargeGap => [(twoPoints, 1, null), (w, null, null), (hairPoints, 1, null)],
            BorderLineStyle.ThickThinLargeGap => [(hairPoints, 1, null), (w, null, null), (twoPoints, 1, null)],
            BorderLineStyle.ThinThickThinLargeGap => [(hairPoints, 1, null), (w, null, null), (twoPoints, 1, null), (w, null, null), (hairPoints, 1, null)],
            BorderLineStyle.ThreeDEngrave => [(flank, bevelFlankShade, flankDrawn), (w, bevelCoreShade, null), (flank, 1, flankDrawn)],
            BorderLineStyle.ThreeDEmboss => [(flank, 1, flankDrawn), (w, bevelCoreShade, null), (flank, bevelFlankShade, flankDrawn)],
            _ => [(w, 1, null)]
        };
    }

    // What a point quantity DRAWS as: floored to whole 120-dpi pixels, one pixel at least.
    static double GridFloor(double points) =>
        Math.Max(1, Math.Floor(points / gridPoints + 1e-6)) * gridPoints;

    // A family's stack as drawn, in page order: every point quantity floored to the grid, a null
    // shade being a gap.
    static (double Thickness, double? Shade)[] FlooredLayout(BorderLineStyle style, double totalWidth)
    {
        var layout = ParagraphLayout(style, totalWidth);
        var result = new (double, double?)[layout.Length];
        for (var i = 0; i < layout.Length; i++)
        {
            var (points, shade, drawn) = layout[i];
            result[i] = (drawn ?? GridFloor(points), shade);
        }

        return result;
    }

    /// <summary>
    /// A cell edge's drawn stack in page order — top-to-bottom for a horizontal edge, left-to-right
    /// for a vertical one — every band floored to the grid, a null shade being a gap. The SAME
    /// families as a paragraph edge (<see cref="ParagraphLayout"/>): XPS-read on <c>_probe_cellfam</c>
    /// (fifteen styles at 3pt and 6pt) the stacks match band for band, the bevels shade 2A/35/7F from
    /// an 808080 declaration the same way, and the asymmetric families keep page order on every
    /// edge — a cell's thick line sits at the smaller coordinate on all four sides, so unlike the
    /// paragraph painters nothing is mirrored for the right and bottom. A wave is one band, along
    /// which the painter draws its zigzags (<see cref="Waves"/>). Empty for an edge that draws
    /// nothing.
    /// </summary>
    internal static (double Thickness, double? Shade)[] CellStack(BorderEdge edge)
    {
        if (Draws(edge))
        {
            return FlooredLayout(edge.Style, edge.WidthPoints);
        }

        return [];
    }

    /// <summary>
    /// The whole drawn stack of an edge on the grid — every band and gap of <see cref="CellStack"/>
    /// summed, so a `single` is its floored width and a 3pt `double` is 9pt. Zero for an edge that
    /// draws nothing.
    /// </summary>
    internal static double DrawnStack(BorderEdge edge)
    {
        var total = 0d;
        foreach (var (thickness, _) in CellStack(edge))
        {
            total += thickness;
        }

        return total;
    }

    /// <summary>
    /// A diagonal cell rule's stroke width: its single band floored to the grid, like any other cell
    /// edge (Word draws <c>table_diagonal_borders/01</c>'s 0.5pt diagonals as one-pixel hairlines).
    /// </summary>
    internal static double DiagonalThickness(BorderEdge edge) =>
        DrawnStack(edge);

    /// <summary>
    /// One line of a cell border to stroke, in points on the page: its centre runs from
    /// <paramref name="From"/> to <paramref name="To"/> along the edge, at <paramref name="At"/>
    /// across it, <paramref name="Thickness"/> wide and shaded like a <see cref="Band"/>.
    /// </summary>
    internal readonly record struct EdgeLine(BorderEdge Edge, bool Horizontal, double At, double From, double To, double Thickness, double Shade, bool Solid = false)
    {
        /// <summary>The dash pattern to stroke this line with, from its <see cref="From"/> end; null for a solid stroke.</summary>
        internal float[]? Pattern
        {
            get
            {
                if (Solid)
                {
                    return null;
                }

                return DashPattern(Edge.Style, Thickness);
            }
        }
    }

    /// <summary>
    /// The lines that stroke a placed cell's edges, on the grid of a stretched page
    /// (<paramref name="onGrid"/>) or off it.
    /// </summary>
    internal static List<EdgeLine> CellEdgeLines(PlacedTableRow row, PlacedCell cell, CellBorders borders, bool onGrid) =>
        CellEdgeLines(
            cell.X,
            cell.Y,
            cell.Width,
            cell.Height,
            borders,
            cell.BottomEdgeInset,
            onGrid ? row.GridOrigin : null,
            row.Table.Properties.IsSlideTable,
            row.InCell && cell.X <= row.X + 0.01);

    /// <summary>
    /// Where a placed cell's shading runs across, on a page drawn on Word's grid (<paramref name="onGrid"/>):
    /// from the inner face of its left rule to the inner face of its right one, at their declared widths,
    /// each put on the nearest whole pixel by itself, where the rules go by their distance from the table's
    /// edge (<see cref="CellEdgeLines(PlacedTableRow, PlacedCell, CellBorders, bool)"/>). So the two can part
    /// by a pixel, and the paper shows between them: the white hairlines beside about half the column rules
    /// of business-plans/12's black rows. XPS-read on <c>_probe_cells2</c> and <c>_probe_cells3</c>
    /// (2026-12-24, no rules, 0.5pt and 3pt ones, the table and the page margin stepped a twip at a time).
    /// Cells standing apart (<see cref="TableProperties.CellSpacingPoints"/>) were not probed.
    /// </summary>
    internal static (float X, float Width) CellShadingSpan(PlacedTableRow row, PlacedCell cell, bool onGrid)
    {
        if (!onGrid ||
            row.Table.Properties.CellSpacingPoints > 0)
        {
            return (cell.X, cell.Width);
        }

        var left = WordPixel.Nearest(cell.X + TableLayout.HalfBorder(cell.Borders?.Left));
        var right = WordPixel.Nearest(cell.X + cell.Width - TableLayout.HalfBorder(cell.Borders?.Right));
        return ((float) left, (float) Math.Max(0, right - left));
    }

    /// <summary>
    /// The lines that stroke a cell's four edges around its box, in Word's cell geometry — XPS-read
    /// on <c>_probe_cellw</c> (a `single` at nine widths from 0.75pt to 12pt), <c>_probe_cellfam</c>
    /// (fifteen families at two widths) and <c>_probe_cellmix</c> (margins, one-sided and
    /// conflicting edges):
    /// <list type="bullet">
    /// <item>A HORIZONTAL edge hangs DOWN from its grid line. The top edge's first band starts on the
    /// box's top face and the row's content sits under the whole declared stack; the bottom edge's
    /// starts <paramref name="bottomInset"/> above the bottom face — the stack the row reserved for
    /// it when it is the table's last row or a split fragment, and zero for an interior row, whose
    /// bottom edge hangs into the row below's reserve where that row draws the same rectangle as its
    /// own top edge.</item>
    /// <item>A VERTICAL edge is CENTRED on its grid line, outer and inner alike. On a Word page
    /// (<paramref name="gridOrigin"/>, what the table was placed against: <see cref="PlacedTableRow.GridOrigin"/>)
    /// the grid line is a whole 120-dpi pixel, rounded half up, and an odd stack stands half a pixel left of
    /// it (an outer 5px rule sits 3px outside and 2px inside): a column boundary 0.4 of a pixel off moved its
    /// rule a whole pixel in business-plans/12. The first rule of a table in a cell
    /// (<paramref name="innerTable"/>) is drawn a pixel further in, at 0.5pt and at 3pt alike.</item>
    /// <item>The horizontals run out to the vertical stacks' outer faces, and the verticals from the
    /// top face down to the bottom band's bottom face, so the corners fill. A wave's vertical runs
    /// only between the horizontal bands, as Word's tiles do (<c>_probe_bdrcell</c>), so two zigzags
    /// do not cross in the corner.</item>
    /// </list>
    /// A slide's table (<paramref name="slide"/>) has every edge centred on its line instead, at the
    /// width it declares rather than in whole pixels of Word's.
    /// </summary>
    internal static List<EdgeLine> CellEdgeLines(double x, double y, double width, double height, CellBorders borders, double bottomInset, double? gridOrigin = null, bool slide = false, bool innerTable = false)
    {
        var top = Stack(borders.Top);
        var bottom = Stack(borders.Bottom);
        var left = Stack(borders.Left);
        var right = Stack(borders.Right);
        var leftExtent = Sum(left);
        var rightExtent = Sum(right);
        var bottomExtent = Sum(bottom);

        var leftAnchor = VerticalAnchor(x, leftExtent, gridOrigin) + (innerTable && gridOrigin != null && leftExtent > 0 ? gridPoints : 0);
        var rightAnchor = VerticalAnchor(x + width, rightExtent, gridOrigin);
        var topAnchor = slide ? y - Sum(top) / 2 : y;
        var bottomAnchor = y + height - (slide ? bottomExtent / 2 : bottomInset);

        var horizontalFrom = leftExtent > 0 ? leftAnchor : x;
        var horizontalTo = rightExtent > 0 ? rightAnchor + rightExtent : x + width;
        var verticalTo = bottomExtent > 0 ? bottomAnchor + bottomExtent : y + height;

        // Where a dashed edge's pattern runs: between the perpendicular edges' inner faces.
        var horizontalInnerFrom = leftExtent > 0 ? leftAnchor + leftExtent : x;
        var horizontalInnerTo = rightExtent > 0 ? rightAnchor : x + width;
        var verticalInnerFrom = topAnchor + Sum(top);
        var verticalInnerTo = bottomExtent > 0 ? bottomAnchor : y + height;

        var lines = new List<EdgeLine>();
        Add(lines, borders.Top, top, horizontal: true, topAnchor, horizontalFrom, horizontalTo, horizontalInnerFrom, horizontalInnerTo);
        Add(lines, borders.Bottom, bottom, horizontal: true, bottomAnchor, horizontalFrom, horizontalTo, horizontalInnerFrom, horizontalInnerTo);
        Add(lines, borders.Left, left, horizontal: false, leftAnchor, VerticalFrom(borders.Left), VerticalTo(borders.Left), verticalInnerFrom, verticalInnerTo);
        Add(lines, borders.Right, right, horizontal: false, rightAnchor, VerticalFrom(borders.Right), VerticalTo(borders.Right), verticalInnerFrom, verticalInnerTo);
        return lines;

        (double Thickness, double? Shade)[] Stack(BorderEdge edge)
        {
            if (slide && Draws(edge))
            {
                return [.. ParagraphLayout(edge.Style, edge.WidthPoints).Select(_ => (_.Points, _.Shade))];
            }

            return CellStack(edge);
        }

        double VerticalFrom(BorderEdge edge)
        {
            if (Waves(edge.Style).Length > 0)
            {
                return topAnchor + Sum(top);
            }

            return topAnchor;
        }

        double VerticalTo(BorderEdge edge)
        {
            if (Waves(edge.Style).Length > 0 && bottomExtent > 0)
            {
                return bottomAnchor;
            }

            return verticalTo;
        }

        // Where a vertical stack starts. On a Word page what the table was placed against (gridOrigin: the
        // margin, for most) is put on a whole pixel of the 120-dpi grid, each grid line is that plus its
        // distance from it rounded half up, and a stack of n pixels starts ceil(n/2) before it: an odd one
        // stands half a pixel left of centre (_probe_colsweep, _probe_colsweep2, 2026-12-17, read off the
        // XPS: a column boundary stepped a twelfth of a pixel at a time across two, under rules of 0.5 to
        // 3pt, the 1, 2, 3 and 5px stacks spanning R-1..R, R-1..R+1, R-2..R+1 and R-3..R+2; with the
        // margin a quarter pixel further in, not one rule moved. _probe_cells to _probe_cells3, 2026-12-24:
        // the table's own w:tblInd stepped the same way moves each rule at a different step, and the page
        // margin moves them all at once, so the table's edge is not itself rounded first).
        static double VerticalAnchor(double line, double extent, double? gridOrigin)
        {
            if (gridOrigin is not { } origin || extent <= 0)
            {
                return line - extent / 2;
            }

            var pixels = Math.Round(extent / gridPoints);
            return WordPixel.Nearest(origin) + WordPixel.HalfUp(line - origin) - Math.Ceiling(pixels / 2) * gridPoints;
        }

        static double Sum((double Thickness, double? Shade)[] stack)
        {
            var total = 0d;
            foreach (var (thickness, _) in stack)
            {
                total += thickness;
            }

            return total;
        }

        // A dashed edge is stroked in up to three pieces, as Word's are (_probe_celldash, 2026-12-16,
        // five dashed styles at sz 48 and 24 on 2x2 tables): solid across the perpendicular edges'
        // bands at either end, a corner or a junction, and the pattern between their inner faces,
        // starting at the left or top one — paragraph borders' rule (DashSpans).
        static void Add(List<EdgeLine> lines, BorderEdge edge, (double Thickness, double? Shade)[] stack, bool horizontal, double anchor, double from, double to, double innerFrom, double innerTo)
        {
            var dashed = DashPattern(edge.Style, 1) != null &&
                         innerFrom >= from &&
                         innerTo <= to &&
                         innerTo > innerFrom;
            var at = anchor;
            foreach (var (thickness, shade) in stack)
            {
                if (shade is { } visible)
                {
                    var centre = at + thickness / 2;
                    if (dashed)
                    {
                        if (innerFrom > from)
                        {
                            lines.Add(new(edge, horizontal, centre, from, innerFrom, thickness, visible, Solid: true));
                        }

                        lines.Add(new(edge, horizontal, centre, innerFrom, innerTo, thickness, visible));
                        if (to > innerTo)
                        {
                            lines.Add(new(edge, horizontal, centre, innerTo, to, thickness, visible, Solid: true));
                        }
                    }
                    else
                    {
                        lines.Add(new(edge, horizontal, centre, from, to, thickness, visible));
                    }
                }

                at += thickness;
            }
        }
    }

    /// <summary>
    /// Which of two visible borders Word draws on a line two cells share; <paramref name="first"/>
    /// is the upper or left cell's. XPS-read on 2x2 tables whose cells declare all four sides
    /// (<c>_probe_cellwin</c>, <c>_probe_cellrank</c>, <c>_probe_cellrank2</c>, 2026-12-16), which
    /// is not ECMA-376's weight rule (17.4.66), width times style number for every style:
    /// <list type="bullet">
    /// <item>A solid style beats a dashed one whatever their widths: a 1pt `single`, and a 1pt
    /// `triple`, over a 6pt `dotted`, a 1pt `single` over a 6pt `dashed`.</item>
    /// <item>Among the dashed styles the style decides and the width does not: `dotted` under
    /// `dashed` under `dotDotDash` under `dotDash`, with `dashSmallGap` over `dashed` and `dotted`
    /// (a 1pt `dashed` over a 6pt `dotted`, a 3pt `dotDash` over a 6pt `dashed`, a 6pt `dotDash`
    /// over a 1pt `dotDotDash`). Two edges of one dashed style give the upper or left one, the
    /// thin or the thick.</item>
    /// <item>Between solid styles the spec's weight holds: a 1.5pt `double` (36) over a 3pt
    /// `single` (24), a 0.75pt `double` (18) over a 1.5pt `single` (12), a 6pt `single` over a 1pt,
    /// a 0.75pt `wave` (108) over a 3pt `single`. At equal weight the darker colour wins (black
    /// over red, above or below it), and then the first.</item>
    /// </list>
    /// </summary>
    internal static BorderEdge Winner(BorderEdge first, BorderEdge second)
    {
        var firstRank = DashedRank(first.Style);
        var secondRank = DashedRank(second.Style);
        if (firstRank > 0 || secondRank > 0)
        {
            if (firstRank == 0)
            {
                return first;
            }

            if (secondRank == 0)
            {
                return second;
            }

            if (secondRank > firstRank)
            {
                return second;
            }

            return first;
        }

        var firstWeight = first.WidthPoints * StyleNumber(first.Style);
        var secondWeight = second.WidthPoints * StyleNumber(second.Style);
        if (Math.Abs(firstWeight - secondWeight) > 0.001)
        {
            if (secondWeight > firstWeight)
            {
                return second;
            }

            return first;
        }

        if (Brightness(second.ColorHex) < Brightness(first.ColorHex))
        {
            return second;
        }

        return first;

        static int DashedRank(BorderLineStyle style) => style switch
        {
            BorderLineStyle.Dotted => 1,
            BorderLineStyle.Dashed => 2,
            BorderLineStyle.DotDotDash => 3,
            BorderLineStyle.DotDash => 4,
            BorderLineStyle.DashSmallGap => 5,
            _ => 0
        };

        // ST_Border's own numbering (single 1, thick 2, double 3 ... inset 25), which the enum keeps
        // but for None in second place.
        static int StyleNumber(BorderLineStyle style)
        {
            if (style == BorderLineStyle.Single)
            {
                return 1;
            }

            return (int) style;
        }

        // ECMA-376 17.4.66's brightness, R + B + 2G; auto reads as black.
        static int Brightness(string? hex)
        {
            if (hex is not {Length: 6} ||
                !int.TryParse(hex, NumberStyles.HexNumber, null, out var value))
            {
                return 0;
            }

            return (value >> 16 & 0xFF) + (value & 0xFF) + 2 * (value >> 8 & 0xFF);
        }
    }

    // dashDotStroked is a tile too (_probe_bdrwave): 4.8 x 3pt of 0.75pt pixels, a slanted solid dash
    // across about half the period and a 50% hatch across the rest, 74% ink over the band in Word's
    // reference. Drawn straight here — a dash, a gap, a dot and a gap, at the same period and ink.
    static readonly float[] dashDotStrokedPattern = [2.4f, 0.6f, 1.2f, 0.6f];

    /// <summary>
    /// The dash pattern for this style as alternating on/off lengths in points, or null for a
    /// solid stroke. <paramref name="thickness"/> is the width the band is drawn at (a
    /// <see cref="Band"/>'s, a <see cref="EdgeLine"/>'s), not the declared <c>w:sz</c>: Word's
    /// XPS strokes these with a <c>StrokeDashArray</c>, which counts in the stroke's own thickness,
    /// and a 1pt border is stroked 0.6pt thick (<c>_probe_dashes</c>, 2026-12-16: five styles as
    /// paragraph boxes at sz 8 and 48). <c>dotted</c> is 1 1, <c>dashed</c> 3 1, <c>dotDash</c>
    /// 3 1 1 1 and <c>dotDotDash</c> 3 1 1 1 1 1 at both. <c>dashSmallGap</c> is a tile, not a
    /// stroke: 5 widths long, a dash of 4 and a gap of 1 (<see cref="DashSpans"/> has its phase).
    /// </summary>
    internal static float[]? DashPattern(BorderLineStyle style, double thickness)
    {
        if (thickness <= 0)
        {
            return null;
        }

        var w = (float) thickness;
        return style switch
        {
            BorderLineStyle.Dotted => [w, w],
            BorderLineStyle.Dashed => [w * 3, w],
            BorderLineStyle.DashSmallGap => [w * 4, w],
            BorderLineStyle.DashDotStroked => dashDotStrokedPattern,
            BorderLineStyle.DotDash => [w * 3, w, w, w],
            BorderLineStyle.DotDotDash => [w * 3, w, w, w, w, w],
            _ => null
        };
    }

    /// <summary>
    /// One stretch of a dashed band, in the painter's own units: drawn solid, or stroked with the
    /// style's <see cref="DashPattern"/> starting afresh at <paramref name="From"/>.
    /// </summary>
    internal readonly record struct DashSpan(double From, double To, bool Solid);

    /// <summary>
    /// Where a dashed band of a box edge is drawn solid and where its pattern runs.
    /// <paramref name="start"/> and <paramref name="end"/> are the band's span as the painter
    /// strokes it, already grown over a corner where the perpendicular edge draws too
    /// (<paramref name="cornerAtStart"/>, <paramref name="cornerAtEnd"/>), and
    /// <paramref name="thickness"/> is the band's, in the same units.
    ///
    /// <para>Word's XPS (<c>_probe_dashes</c>) draws each corner as its own solid square, a width
    /// on a side, and strokes each edge between the inner corners with the pattern starting at the
    /// left or top one, unshifted, and cut off wherever it ends at the other. A dot or a dash
    /// therefore always opens an edge, right beside the corner. Morph had started the pattern at
    /// the outer corner, so at 3pt every dotted edge sat half a period off Word's. The horizontals
    /// draw the corners here and the verticals run between them, as Word's do.</para>
    ///
    /// <para><c>dashSmallGap</c> is tiled from the inner corner, and on the horizontals its tile
    /// is a dash of 2, the gap and a dash of 2 (<c>##.##</c> at 1pt, 18/10/22 pixels at 6pt), so
    /// the first dash is half of one. Its verticals' phase did not follow that rule in the probe
    /// (<c>###.#</c> at 1pt, a 41-pixel run opening with 2 of dash at 6pt), and they are drawn as the
    /// horizontals are. <c>dashDotStroked</c>, a tile of its own (<c>_probe_bdrwave</c>), keeps one
    /// stretch across the whole span.</para>
    /// </summary>
    internal static List<DashSpan> DashSpans(BorderLineStyle style, double start, double end, double thickness, bool horizontal, bool cornerAtStart, bool cornerAtEnd)
    {
        if (style == BorderLineStyle.DashDotStroked)
        {
            return [new(start, end, false)];
        }

        var spans = new List<DashSpan>(4);
        var from = cornerAtStart ? start + thickness : start;
        var to = cornerAtEnd ? end - thickness : end;
        if (horizontal && cornerAtStart)
        {
            spans.Add(new(start, Math.Min(from, end), true));
        }

        if (horizontal && cornerAtEnd)
        {
            spans.Add(new(Math.Max(to, start), end, true));
        }

        if (style == BorderLineStyle.DashSmallGap && to > from)
        {
            var lead = Math.Min(from + thickness * 2, to);
            spans.Add(new(from, lead, true));
            from = lead + thickness;
        }

        if (to > from)
        {
            spans.Add(new(from, to, false));
        }

        return spans;
    }

    /// <summary>
    /// What this edge reserves in the flow. For a PARAGRAPH or CELL border that is the declared
    /// stack in points (<see cref="ParagraphLayout"/>) — Word charges a 1pt single its full point
    /// while drawing it as one 0.6pt pixel, and a `double` at sz=6 three 0.75s; a cell row reserves
    /// the same stack under its top edge (<c>_probe_cellfam</c>: a 3pt `double` opens 9pt above the
    /// row's text, a 3pt `thinThickSmallGap` 4.5) and insets its content by half of it on the sides.
    /// For a page edge it is what the edge draws.
    /// </summary>
    internal static double Extent(BorderLineStyle style, double totalWidth, Scope scope = Scope.Paragraph)
    {
        if (totalWidth <= 0 || style == BorderLineStyle.None)
        {
            return 0;
        }

        if (scope != Scope.Page)
        {
            var total = 0d;
            foreach (var (points, _, _) in ParagraphLayout(style, totalWidth))
            {
                total += points;
            }

            return total;
        }

        // The full thickness the stack occupies, from its innermost face to its outermost. Written
        // from the band offsets rather than assuming a direction, because a cell stack is centred
        // on its edge and so has bands on both sides of it.
        var bands = Bands(style, totalWidth, scope);
        if (bands.Length == 0)
        {
            return 0;
        }

        var inward = 0d;
        var outward = 0d;
        foreach (var band in bands)
        {
            inward = Math.Max(inward, band.Thickness / 2 - band.Offset);
            outward = Math.Max(outward, band.Offset + band.Thickness / 2);
        }

        return inward + outward;
    }

    /// <summary>
    /// What a drawn paragraph edge takes from the flow, its <c>w:space</c> aside: its
    /// <see cref="Extent"/>, and that again when the edge carries <c>w:shadow</c>. _probe_shadowslope
    /// (2026-12-16, ten boxes a page against unshadowed ones, 1.5pt and 6pt single rules): a box with
    /// the flag on all four edges stood 3.003 and 12.011pt taller, one with it on the top edge alone
    /// or the bottom alone 1.503 and 6.005. The top edge's share opens above the rule, though only the
    /// right and bottom draw a band; the bottom's is the band. The left and right flags, and
    /// <c>w:frame</c>, move nothing.
    /// </summary>
    internal static double ParagraphEdgeReserve(BorderEdge edge)
    {
        if (!Draws(edge))
        {
            return 0;
        }

        var extent = Extent(edge.Style, edge.WidthPoints);
        if (edge.Shadow)
        {
            return 2 * extent;
        }

        return extent;
    }

    /// <summary>
    /// How far OUTWARD the whole stack shifts so its inner face sits on the border box rather than
    /// straddling it, in points. Word strokes a paragraph border outward from the box edge:
    /// Word-probed at 3pt, 6pt and 12pt (<c>_probe_pbdr</c>), a left-only border's INNER edge stays
    /// at the same x across all three while its outer edge moves left, where a centred stack would
    /// have moved both. Shifting by half the INNERMOST band's thickness puts that face on the box
    /// without disturbing the gaps inside the stack, so the multi-line families keep the geometry
    /// <see cref="Bands"/> measured for them.
    ///
    /// <para>It also makes the paint agree with what the flow already reserves: the fragmenter
    /// charges the full <see cref="Extent"/> from the box, which a centred stack only half used.</para>
    ///
    /// <para>Zero for a CELL edge, which straddles its shared grid line by design (see
    /// <see cref="Bands"/>), and zero when nothing draws.</para>
    /// </summary>
    internal static double OutwardShift(Band[] bands, Scope scope)
    {
        if (scope == Scope.Cell || bands.Length == 0)
        {
            return 0;
        }

        return bands[0].Thickness / 2;
    }

    /// <summary>
    /// What a RUN border (<c>w:bdr</c>) reserves on each side of the font's line box: the declared
    /// stack plus <c>w:space</c>, in points, unfloored — the same reserve law as a paragraph edge.
    /// XPS-read (<c>_probe_runbdr</c>, Calibri 12 single-spaced, four styles): a `single` at 0.75pt
    /// with 1pt space grows the line pitch from 14.65 to 18.3 (2 × 1.75), 3pt / 4pt to 28.5
    /// (2 × 7), 6pt / 0 to 26.7 (2 × 6), and a 1.5pt `double` with 2pt space to 27.6
    /// (2 × (4.5 + 2)). The line box itself — the vertical rules' extent — stays the font box.
    /// That is the reserve ABOVE the line; below it Word keeps <see cref="RunBorderBelowScale"/> of it.
    /// </summary>
    internal static double RunBorderReserve(BorderEdge edge)
    {
        if (Draws(edge))
        {
            return Extent(edge.Style, edge.WidthPoints) + edge.SpacePoints;
        }

        return 0;
    }

    /// <summary>
    /// What a run-bordered line keeps under its font box, as a share of <see cref="RunBorderReserve"/>
    /// — the share above being one. XPS-read on <c>_probe_bdrlaw</c>, <c>_probe_bdrmix</c> and
    /// <c>_probe_bdrrun</c> (2026-10-31, Calibri 10 and 24): a plain line steps onto a bordered one by
    /// the reserve, but off it by 0.3 × (width + space) more than the reserve, over a `single` at
    /// 1, 3, 6 and 12pt with 0, 4 and 10pt space (rms 0.19pt, the grid's noise; width and space weigh
    /// alike), for the 3-D and inset/outset styles too, and between two bordered lines of a paragraph
    /// or of two paragraphs (+2.2 at a 7pt reserve, +6.9 at 22pt). The box stays on the font box, so
    /// the extra is blank under it. Read as a symmetric reserve, it had set each line after a
    /// bordered one high: border_style_variants' section 2 by 3.4pt.
    /// </summary>
    internal const double RunBorderBelowScale = 1.3;

    /// <summary>
    /// How far outside the font's line box a run border's INNER face sits: <c>w:space</c> floored to
    /// the grid, zero allowed. The same probe put the rules' outer faces at the line box plus the
    /// drawn stack plus this — 1.2pt for 0.75pt / 1pt (0.6 + 0.6), 6.6pt for 3pt / 4pt (3 + 3.6),
    /// 6.0pt for 6pt / 0, 5.4pt for the 1.5pt double with 2pt (3.6 + 1.8) — and pushed the run's
    /// first glyph right by exactly the same amount.
    /// </summary>
    internal static double RunBorderInset(BorderEdge edge) =>
        Math.Floor(edge.SpacePoints / gridPoints + 1e-6) * gridPoints;

    /// <summary>
    /// How far a run border pushes the run's first glyph right of where the run would otherwise
    /// start, and holds its last glyph short of where the next run starts: the drawn stack plus the
    /// floored <c>w:space</c> — the outer-face offset of <see cref="RunBorderInset"/>. XPS-read on
    /// <c>_probe_runbdr</c>: 1.2pt for a 0.75pt `single` with 1pt space (73.28 against the
    /// paragraph's 72.08), 6.6pt for 3pt / 4pt (78.67). The measurer reserves it on both sides of
    /// a bordered run (<c>CanonicalParagraphMeasurer.Flatten</c>), so the box the painters stroke
    /// from the glyph run outward lands with its outer faces on the reserve.
    /// </summary>
    internal static double RunBorderGlyphInset(BorderEdge edge)
    {
        if (Draws(edge))
        {
            return DrawnStack(edge) + RunBorderInset(edge);
        }

        return 0;
    }

    /// <summary>
    /// Whether a bordered run grows its line and draws its rules outside the font's line box, or
    /// draws them INSIDE it with no reserve. XPS-read on <c>_probe_runbdr4</c> (2026-09-05, Calibri 10
    /// lines, `single` at 0.75/2.25/3/4.5pt with 0/1/8pt space, boxes mid-line, first and last): the
    /// one thing that separates the two is the run's first character. " boxed " draws inside — top band
    /// on the line top, bottom band ending on the line bottom, a 10pt line staying 12.6 — at every size
    /// and position, while "boxed" reserves (16.2 at 2.25pt/1pt, 18.0 at 4.5pt/1pt, 22.8 at 2.25pt/8pt).
    /// This is the case <c>_probe_runbdr2</c> found and <c>_probe_runbdr3</c> could not separate: its
    /// mid-line runs all began with a space. The horizontal glyph inset applies either way.
    ///
    /// <para>The character is the RUN's first, not that of the piece of it on a given line. When
    /// " boxed " wraps, its leading space hangs at the end of the line above and the next line starts
    /// with the letter, yet Word gives that line no extra height: border_style_variants' fourth box,
    /// wrapped to a line of its own, sits one plain 22.1pt row under the row above it (read off Word's
    /// page, 2026-10-11). So the measurer asks this of the run's whole text and carries the answer on
    /// every piece (<c>PlacedRun.BorderInside</c>); asking it of the fragment grew that line by 15.5pt
    /// and pushed the paragraph to the next page.</para>
    /// </summary>
    internal static bool RunBorderReserves(string text) =>
        text.Length == 0 || text[0] != ' ';

    /// <summary>How much a line grows for a run-border reserve: the reserve above it and <see cref="RunBorderBelowScale"/> of it below.</summary>
    internal static double LineGrowth(double pad) => pad * (1 + RunBorderBelowScale);

    /// <summary>The tallest <see cref="RunBorderReserve"/> among a line's reserving runs — what the measurer grew the line by above it (<see cref="LineGrowth"/>).</summary>
    internal static double LinePad(IReadOnlyList<PlacedRun> runs)
    {
        var pad = 0d;
        foreach (var run in runs)
        {
            if (run.Properties.Border is { } border &&
                !run.BorderInside)
            {
                pad = Math.Max(pad, RunBorderReserve(border));
            }
        }

        return pad;
    }

    /// <summary>
    /// The rectangle a painter strokes a run border from (inner faces), so that with the outward
    /// stroke the rules' OUTER faces land the drawn stack plus the floored space outside the font's
    /// line box — the line box being the placed line shrunk by <paramref name="linePad"/> above and by
    /// <see cref="RunBorderBelowScale"/> of it below. Horizontally the box grows outward from the glyph run by the same inset, into the
    /// reserve the measurer holds open on each side of a bordered run
    /// (<see cref="RunBorderGlyphInset"/>) — Word pushes the glyphs right by it, and so does the
    /// engine.
    /// </summary>
    internal static (double X, double Y, double Width, double Height) RunBorderBox(BorderEdge edge, double runX, double runWidth, double lineY, double lineHeight, double linePad, bool reserves = true)
    {
        var inset = RunBorderInset(edge);
        if (!reserves)
        {
            // Drawn inside the font's line box (RunBorderReserves): the rules' OUTER faces sit on the
            // line box, so the inner rect the painter strokes outward from is the box shrunk by the
            // drawn stack.
            var drawn = DrawnStack(edge);
            return (runX - inset, lineY + linePad + drawn, runWidth + 2 * inset, lineHeight - LineGrowth(linePad) - 2 * drawn);
        }

        return (runX - inset, lineY + linePad - inset, runWidth + 2 * inset, lineHeight - LineGrowth(linePad) + 2 * inset);
    }

    /// <summary>
    /// The stretch of a line a run's border goes around, asked at each placed run in turn. A run with
    /// characters its font lacks is placed as a piece for each font it is in (<see cref="GlyphBorrower"/>),
    /// and Word draws one box around it: the last piece answers for them all, and those before it with null.
    /// </summary>
    internal static (float X, float Width)? RunBorderSpan(IReadOnlyList<PlacedRun> runs, int index)
    {
        var run = runs[index];
        if (index + 1 < runs.Count &&
            GoesOn(run, runs[index + 1]))
        {
            return null;
        }

        var start = index;
        while (start > 0 &&
               GoesOn(runs[start - 1], runs[start]))
        {
            start--;
        }

        if (start == index)
        {
            return (run.X, run.Width);
        }

        return (runs[start].X, run.X + run.Width - runs[start].X);

        static bool GoesOn(PlacedRun run, PlacedRun next) =>
            (run.Properties.Borrower != null || next.Properties.Borrower != null) &&
            Math.Abs(run.X + run.Width - next.X) < 0.01 &&
            (run.Properties.Borrower ?? run.Properties) == (next.Properties.Borrower ?? next.Properties);
    }

    /// <summary>Whether this edge draws anything at all.</summary>
    internal static bool Draws(BorderEdge edge) =>
        edge.IsVisible &&
        edge.Style != BorderLineStyle.None &&
        edge.WidthPoints > 0;

    internal static Band[] SingleBand => singleBand;
}
