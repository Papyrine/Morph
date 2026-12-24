using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;
using OoxmlRunProperties = DocumentFormat.OpenXml.Wordprocessing.RunProperties;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// DrawingML shapes: text boxes, filled shapes, lines and WordArt.
/// </summary>
sealed partial class DocumentParser
{
    /// <summary>
    /// A pie or doughnut chart as an inline group of its slices: each slice a filled outline in the plot
    /// circle's box, coloured and stroked as its <c>c:dPt</c> says (or from the theme's accents in turn
    /// when the chart varies its colours and the point names none). Slices run clockwise from
    /// <c>c:firstSliceAng</c> degrees past twelve o'clock, each a share of the circle proportional to its
    /// cached value; the plot circle is the largest that fits the plot area's manual layout (the whole
    /// chart when there is none), and a doughnut's hole is <c>c:holeSize</c> percent of its diameter.
    /// business-plans/12's SWOT ring is the case: four quarters around a half-width hole. Null for any
    /// other chart kind.
    /// </summary>
    Run? PieSliceRun(OpenXmlPartRootElement? chartSpace, long extentWidth, long extentHeight, RunProperties runProps)
    {
        var plotArea = chartSpace?.Descendants().FirstOrDefault(_ => _.LocalName == "plotArea");
        var chart = plotArea?.Elements().FirstOrDefault(_ => _.LocalName is "doughnutChart" or "pieChart");
        var series = chart?.Elements().FirstOrDefault(_ => _.LocalName == "ser");
        if (plotArea == null ||
            chart == null ||
            series == null)
        {
            return null;
        }

        static OpenXmlElement? Child(OpenXmlElement? parent, string localName) =>
            parent?.Elements().FirstOrDefault(_ => _.LocalName == localName);

        static double? Value(OpenXmlElement? element)
        {
            if (element?.GetAttributes().FirstOrDefault(_ => _.LocalName == "val").Value is { } text &&
                double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            {
                return number;
            }

            return null;
        }

        // The cached values, by point index.
        var values = new SortedDictionary<int, double>();
        foreach (var point in Child(series, "val")?.Descendants().Where(_ => _.LocalName == "pt") ?? [])
        {
            if (int.TryParse(point.GetAttributes().FirstOrDefault(_ => _.LocalName == "idx").Value, out var pointIndex) &&
                double.TryParse(Child(point, "v")?.InnerText, NumberStyles.Float, CultureInfo.InvariantCulture, out var pointValue) &&
                pointValue is > 0 and < 1e300)
            {
                values[pointIndex] = pointValue;
            }
        }

        var total = values.Values.Sum();
        if (total <= 0)
        {
            return null;
        }

        var pointProperties = new Dictionary<int, OpenXmlElement>();
        var pointExplosions = new Dictionary<int, double>();
        foreach (var dataPoint in series.Elements().Where(_ => _.LocalName == "dPt"))
        {
            if (Value(Child(dataPoint, "idx")) is not { } dataPointIndex)
            {
                continue;
            }

            if (Child(dataPoint, "spPr") is { } properties)
            {
                pointProperties[(int) dataPointIndex] = properties;
            }

            if (Value(Child(dataPoint, "explosion")) is { } explosion)
            {
                pointExplosions[(int) dataPointIndex] = PieExplosion.Percent(explosion);
            }
        }

        // The plot area's manual layout, as fractions of the chart; the whole chart without one.
        var layout = Child(Child(plotArea, "layout"), "manualLayout");
        var plotX = (Value(Child(layout, "x")) ?? 0) * extentWidth;
        var plotY = (Value(Child(layout, "y")) ?? 0) * extentHeight;
        var plotWidth = (Value(Child(layout, "w")) ?? 1) * extentWidth;
        var plotHeight = (Value(Child(layout, "h")) ?? 1) * extentHeight;
        var diameter = Math.Min(plotWidth, plotHeight);
        if (diameter <= 0)
        {
            return null;
        }

        var seriesExplosion = PieExplosion.Percent(Value(Child(series, "explosion")));
        diameter = PieExplosion.Shrink(diameter, seriesExplosion);
        var circleX = plotX + (plotWidth - diameter) / 2;
        var circleY = plotY + (plotHeight - diameter) / 2;
        var hole = chart.LocalName == "doughnutChart" ? Math.Clamp((Value(Child(chart, "holeSize")) ?? 10) / 100, 0, 0.9) : 0;
        var varyColors = Value(Child(chart, "varyColors")) != 0;
        var seriesProperties = Child(series, "spPr");

        var shapes = new List<GroupShape>();
        var angle = Value(Child(chart, "firstSliceAng")) ?? 0;
        foreach (var (pointIndex, pointValue) in values)
        {
            var sweep = pointValue / total * 360;
            var properties = pointProperties.GetValueOrDefault(pointIndex) ?? seriesProperties;
            var fill = Child(properties, "noFill") != null
                ? null
                : ExtractFirstFillColor(Child(properties, "solidFill"))
                  ?? (varyColors ? currentThemeColors?.ResolveColor($"accent{pointIndex % 6 + 1}") : null)
                  ?? currentThemeColors?.ResolveColor("accent1")
                  ?? "4472C4";
            var outline = Child(properties, "ln");
            var stroked = outline != null &&
                          Child(outline, "noFill") == null;
            var contour = SliceContour(angle, sweep, hole);
            var pulled = PieExplosion.Offset(
                pointExplosions.GetValueOrDefault(pointIndex, seriesExplosion),
                angle + sweep / 2,
                contour,
                (circleX, circleY, diameter),
                (0, 0, extentWidth, extentHeight));
            shapes.Add(
                new()
                {
                    X = circleX + pulled.X,
                    Y = circleY + pulled.Y,
                    Width = diameter,
                    Height = diameter,
                    Geometry = GroupShapeGeometry.Rectangle,
                    Subpaths = [contour],
                    FillColorHex = fill,
                    ColorHex = stroked ? ExtractFirstFillColor(Child(outline, "solidFill")) ?? "FFFFFF" : "FFFFFF",
                    LineWidthEmu = stroked &&
                                   long.TryParse(outline!.GetAttributes().FirstOrDefault(_ => _.LocalName == "w").Value, out var lineWidth)
                        ? lineWidth
                        : 0
                });
            angle += sweep;
        }

        return new()
        {
            Text = "",
            Properties = runProps,
            InlineImageWidthPoints = extentWidth / OoxmlUnits.EmusPerPoint,
            InlineImageHeightPoints = extentHeight / OoxmlUnits.EmusPerPoint,
            InlineShapeGroup = new()
            {
                ChildExtentX = extentWidth,
                ChildExtentY = extentHeight,
                Shapes = shapes
            }
        };
    }

    // One slice's outline in the unit square of the plot circle: the outer arc clockwise from
    // startDegrees past twelve o'clock, then back along the hole's arc (or to the centre for a pie).
    static IReadOnlyList<(double X, double Y)> SliceContour(double startDegrees, double sweepDegrees, double hole)
    {
        var steps = Math.Max(2, (int) Math.Ceiling(sweepDegrees / 2));
        var points = new List<(double X, double Y)>(steps * 2 + 2);

        static (double X, double Y) At(double degrees, double radius)
        {
            var radians = degrees * Math.PI / 180;
            return (0.5 + radius * Math.Sin(radians), 0.5 - radius * Math.Cos(radians));
        }

        for (var step = 0; step <= steps; step++)
        {
            points.Add(At(startDegrees + sweepDegrees * step / steps, 0.5));
        }

        if (hole <= 0)
        {
            points.Add((0.5, 0.5));
            return points;
        }

        for (var step = steps; step >= 0; step--)
        {
            points.Add(At(startDegrees + sweepDegrees * step / steps, 0.5 * hole));
        }

        return points;
    }

    /// <summary>
    /// Where a member of an inline group stands in the group's own child space, and what its outline
    /// is there. A member inside nested <c>wpg:grpSp</c> groups is declared in the innermost one's
    /// child space, and each group on the way out scales that into its own box and turns it about
    /// its centre — newsletters/03's banner hexagons sit in a nested group drawn at 65% (one of them
    /// turned half way round). A turn — the groups', or
    /// the member's own <c>a:xfrm/@rot</c> — is baked into the outline, so the painters need know
    /// nothing of it: the box becomes the turned outline's bounds, and the outline is restated
    /// inside that. A picture cannot be turned this way and keeps its upright box at the place the
    /// groups put its centre.
    /// </summary>
    static (double X, double Y, double Width, double Height, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Subpaths, bool FlipHorizontal, bool FlipVertical)
        PlaceGroupMember(OpenXmlElement element, A.Transform2D xfrm, GroupShapeGeometry geometry, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths, bool turnable)
    {
        var flipHorizontal = xfrm.HorizontalFlip?.Value == true;
        var flipVertical = xfrm.VerticalFlip?.Value == true;
        var (x, y, width, height, groupDegrees, mirrored) = AccumulatedTransform.Of(element, 0, 0, 1, 1, composeFlips: true)
            .MapRectangle(xfrm.Offset?.X ?? 0, xfrm.Offset?.Y ?? 0, xfrm.Extents?.Cx ?? 0, xfrm.Extents?.Cy ?? 0);
        var ownDegrees = (xfrm.Rotation?.Value ?? 0) / 60000.0;

        static bool IsTurn(double degrees) => Math.Abs(Math.IEEERemainder(degrees, 360)) > 0.01;

        if (!turnable ||
            (!mirrored &&
             !IsTurn(groupDegrees) &&
             !IsTurn(ownDegrees)))
        {
            return (x, y, width, height, subpaths, flipHorizontal, flipVertical);
        }

        // A point of the member, measured from its centre: its own flips, its own turn, then the
        // groups' mirror and turn.
        var ownRadians = ownDegrees * Math.PI / 180;
        var groupRadians = groupDegrees * Math.PI / 180;

        (double X, double Y) Turn(double pointX, double pointY)
        {
            if (flipHorizontal)
            {
                pointX = -pointX;
            }

            if (flipVertical)
            {
                pointY = -pointY;
            }

            (pointX, pointY) = (pointX * Math.Cos(ownRadians) - pointY * Math.Sin(ownRadians), pointX * Math.Sin(ownRadians) + pointY * Math.Cos(ownRadians));
            if (mirrored)
            {
                pointY = -pointY;
            }

            return (pointX * Math.Cos(groupRadians) - pointY * Math.Sin(groupRadians), pointX * Math.Sin(groupRadians) + pointY * Math.Cos(groupRadians));
        }

        var centerX = x + width / 2;
        var centerY = y + height / 2;

        // A line is its two ends, and stays a line: the flips say which way it now runs.
        if (subpaths == null &&
            geometry == GroupShapeGeometry.Line)
        {
            var start = Turn(-width / 2, -height / 2);
            var end = Turn(width / 2, height / 2);
            return (
                centerX + Math.Min(start.X, end.X),
                centerY + Math.Min(start.Y, end.Y),
                Math.Abs(end.X - start.X),
                Math.Abs(end.Y - start.Y),
                null,
                end.X < start.X,
                end.Y < start.Y);
        }

        var turned = (subpaths ?? [PrimitiveContour(geometry)])
            .Select(_ => _.Select(point => Turn((point.X - 0.5) * width, (point.Y - 0.5) * height)).ToList())
            .ToList();
        var points = turned.SelectMany(_ => _).ToList();
        if (points.Count == 0)
        {
            return (x, y, width, height, subpaths, flipHorizontal, flipVertical);
        }

        var left = points.Min(_ => _.X);
        var top = points.Min(_ => _.Y);
        var turnedWidth = points.Max(_ => _.X) - left;
        var turnedHeight = points.Max(_ => _.Y) - top;
        if (turnedWidth <= 0 || turnedHeight <= 0)
        {
            return (x, y, width, height, subpaths, flipHorizontal, flipVertical);
        }

        return (
            centerX + left,
            centerY + top,
            turnedWidth,
            turnedHeight,
            [.. turned.Select(_ => (IReadOnlyList<(double X, double Y)>) [.. _.Select(point => ((point.X - left) / turnedWidth, (point.Y - top) / turnedHeight))])],
            false,
            false);
    }

    // A rect's or an ellipse's outline in the unit square, for a primitive that has to be turned.
    static IReadOnlyList<(double X, double Y)> PrimitiveContour(GroupShapeGeometry geometry)
    {
        if (geometry != GroupShapeGeometry.Ellipse)
        {
            return [(0, 0), (1, 0), (1, 1), (0, 1)];
        }

        const int segments = 72;
        var points = new List<(double X, double Y)>(segments);
        for (var index = 0; index < segments; index++)
        {
            var angle = 2 * Math.PI * index / segments;
            points.Add((0.5 + 0.5 * Math.Cos(angle), 0.5 + 0.5 * Math.Sin(angle)));
        }

        return points;
    }

    /// <summary>
    /// Resolves the stroke of a shape in a line of text, alone or a group's — colour, width (EMU) and opacity.
    /// DrawingML layers the shape's own <c>a:ln</c> over the theme line style that
    /// <c>wps:style/a:lnRef/@idx</c> names, so an <c>a:ln</c> carrying only a colour still strokes, at the
    /// theme's width, and 0.75pt wide without a style. The width is 0 for a shape that strokes nothing: one
    /// whose outline is an explicit <c>a:noFill</c>, or for which neither it nor its style says what to
    /// stroke with, whatever width it names.
    /// </summary>
    /// <remarks>
    /// Word-probed (2026-12-24) on lines, flat and slanting, alone and in a group: the style's line 1 and 2 drew
    /// 0.5pt and 1pt in its colour, 5pt where the shape named that width, blue at 0.75pt for one that named the
    /// colour alone (a rectangle's and a picture's outline too), and nothing for a line of index 0, for a 5pt
    /// width with no style, and for no outline at all.
    /// </remarks>
    (string ColorHex, double WidthEmu, double Alpha, IReadOnlyList<double>? DashPattern) ReadGroupStroke(OpenXmlElement shapeProperties, A.LineReference? lineReference)
    {
        var outline = shapeProperties.GetFirstChild<A.Outline>();
        var fill = outline?.ChildElements.FirstOrDefault(_ => _ is A.NoFill or A.SolidFill or A.GradientFill or A.PatternFill);
        if (fill is A.NoFill ||
            (fill == null &&
             lineReference?.Index?.Value is not > 0))
        {
            return ("000000", 0, 1, null);
        }

        var styled = ResolveLineReferenceWidthEmu(lineReference);
        return (
            // The lnRef's own colour child overrides the theme line style's phClr placeholder, so it
            // is the colour to fall back on when the shape doesn't name one itself.
            ExtractFirstFillColor(fill ?? lineReference) ?? "000000",
            outline?.Width?.Value ?? (styled > 0 ? styled : 0.75 * OoxmlUnits.EmusPerPoint),
            fill is A.SolidFill solid ? ShapeParser.ExtractSolidFillAlpha(solid) : 1,
            MapPresetDashPattern(outline?.GetFirstChild<A.PresetDash>()?.Val));
    }

    /// <summary>
    /// Reads a group member's <c>a:effectLst/a:outerShdw</c>. <c>@dist</c> is the offset length in
    /// EMU and <c>@dir</c> its angle in 60,000ths of a degree, measured clockwise from the +x axis
    /// in screen space (y grows downward), so the two resolve straight into an x/y offset. A shadow
    /// with no distance is a blur halo rather than a drop shadow, and we have nothing to offset.
    /// </summary>
    GroupShadow? ReadOuterShadow(OpenXmlElement shapeProperties)
    {
        var shadow = shapeProperties.GetFirstChild<A.EffectList>()?.GetFirstChild<A.OuterShadow>();
        if (shadow?.Distance?.Value is not ({ } distance and > 0))
        {
            return null;
        }

        var radians = (shadow.Direction?.Value ?? 0) / 60000.0 * Math.PI / 180.0;

        // Word writes shadow colours as <a:prstClr val="black">. Only the monochrome presets show
        // up in practice, so the rest fall back to black rather than carrying a 140-name table.
        var colorHex = ExtractFirstFillColor(shadow);
        if (colorHex == null &&
            shadow.GetFirstChild<A.PresetColor>()?.Val?.Value is { } preset)
        {
            colorHex = preset == A.PresetColorValues.White ? "FFFFFF" : "000000";
        }

        var alpha = shadow.Descendants<A.Alpha>().FirstOrDefault()?.Val?.Value is { } opacity
            ? opacity / 100000.0
            : 1.0;

        return new()
        {
            OffsetX = distance * Math.Cos(radians),
            OffsetY = distance * Math.Sin(radians),
            ColorHex = colorHex ?? "000000",
            Alpha = alpha
        };
    }

    /// <summary>Stroke width an <c>a:lnRef/@idx</c> selects from the theme's 1-based <c>lnStyleLst</c>.</summary>
    long ResolveLineReferenceWidthEmu(A.LineReference? lineReference)
    {
        if (lineReference?.Index?.Value is not { } index || index == 0)
        {
            return 0;
        }

        var widths = (currentThemeColors ?? new()).LineStyleWidthsEmu;
        if (index < widths.Count)
        {
            return widths[(int) index];
        }

        return 0;
    }

    /// <summary>
    /// Reads the <c>a:prstGeom</c> of a group member's shape properties. Line, rect and ellipse
    /// cover icon-style groups; anything fancier (curves, arcs, custGeom) collapses to a rectangle
    /// so we render at least the bounding box.
    /// </summary>
    static GroupShapeGeometry MapGroupGeometry(OpenXmlElement shapeProperties)
    {
        var preset = shapeProperties.GetFirstChild<A.PresetGeometry>()?.Preset?.Value;
        if (ShapeParser.IsLineShape(shapeProperties))
        {
            return GroupShapeGeometry.Line;
        }

        if (preset == A.ShapeTypeValues.Ellipse)
        {
            return GroupShapeGeometry.Ellipse;
        }

        return GroupShapeGeometry.Rectangle;
    }

    /// <summary>
    /// True when <paramref name="shape"/> shares a <c>wpg:wgp</c> with other shapes or pictures.
    /// Parsers that read the drawing-level <c>wp:extent</c> and treat the first <c>wps:wsp</c> as
    /// the whole drawing (WordArt, text boxes) must decline those: the extent describes the group,
    /// and claiming the drawing would drop the shape's siblings. Word's icon groups are exactly
    /// this — an oval carrying a hidden descriptive text box, with the icon picture on top.
    /// </summary>
    static bool HasGroupSiblings(OpenXmlElement shape) =>
        shape.Ancestors<WPG.WordprocessingGroup>().FirstOrDefault() is { } group &&
        GroupDrawables(group).Skip(1).Any();

    /// <summary>
    /// True when any nested <c>wpg:grpSp</c> in the drawing remaps its child space — offset,
    /// scale (chOff/chExt differing from off/ext) or rotation. ShapeParser's flat scaling is
    /// only valid without such remapping.
    /// </summary>
    static bool HasNonIdentityNestedGroup(Drawing drawing)
    {
        foreach (var nested in drawing.OutsideText())
        {
            if (nested.LocalName != "grpSp")
            {
                continue;
            }

            var xfrm = nested.Elements().FirstOrDefault(_ => _.LocalName == "grpSpPr")
                ?.Elements().FirstOrDefault(_ => _.LocalName == "xfrm");
            if (xfrm == null)
            {
                continue;
            }

            if (xfrm.GetAttributes().AttributeValue("rot") is {Length: > 0})
            {
                return true;
            }

            var off = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "off");
            var ext = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "ext");
            var chOff = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "chOff");
            var chExt = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "chExt");
            if (off == null || ext == null || chOff == null || chExt == null)
            {
                continue;
            }

            var offAttributes = off.GetAttributes();
            var chOffAttributes = chOff.GetAttributes();
            var extAttributes = ext.GetAttributes();
            var chExtAttributes = chExt.GetAttributes();
            if (offAttributes.AttributeValue("x") != chOffAttributes.AttributeValue("x") ||
                offAttributes.AttributeValue("y") != chOffAttributes.AttributeValue("y") ||
                extAttributes.AttributeValue("cx") != chExtAttributes.AttributeValue("cx") ||
                extAttributes.AttributeValue("cy") != chExtAttributes.AttributeValue("cy"))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// The shapes and pictures a <c>wpg:wgp</c> paints, in document (back-to-front) order,
    /// flattening nested <c>wpg:grpSp</c> groups. Deliberately does not use <c>Descendants</c>:
    /// a shape's <c>wps:txbx</c> can hold its own drawings, which belong to the text box rather
    /// than to this group's coordinate space.
    /// </summary>
    static IEnumerable<OpenXmlElement> GroupDrawables(OpenXmlElement group)
    {
        foreach (var child in group.ChildElements)
        {
            switch (child)
            {
                case WPS.WordprocessingShape:
                case PIC.Picture:
                    yield return child;
                    break;
                case WPG.GroupShape nested:
                    foreach (var descendant in GroupDrawables(nested))
                    {
                        yield return descendant;
                    }

                    break;
            }
        }
    }

    /// <summary>
    /// A text box standing alone in a line of text (<c>wp:inline</c>), as the run that holds it; null for a shape
    /// that holds no text, or none but WordArt.
    /// </summary>
    /// <remarks>
    /// Word-probed (Word 16's XPS, 2026-12-24): the box stands in the line as an inline picture does, its bottom on
    /// the baseline, the line growing to hold it and an exact one not; its effect edges widen the room it takes and
    /// its <c>dist*</c> do nothing; it is raised with its run, wraps to a line of its own where it does not fit, and
    /// a table's columns fit it. Its text is set from its top inset as a floating one's is. Its size is its
    /// <c>wp:extent</c>, whatever its own <c>a:xfrm</c> says.
    /// </remarks>
    Run? ParseInlineTextBoxRun(Drawing drawing, WPS.WordprocessingShape shape, MainDocumentPart mainPart, RunProperties runProperties)
    {
        if (drawing.GetDimensions() is not var (width, height))
        {
            return null;
        }

        if (ParseTextBoxFromShape(shape, default, AtOrigin(shape), behindText: false, mainPart, width, height) is not { } textBox)
        {
            return null;
        }

        return LoneShapeRun(drawing, width, height, textBox.RotationDegrees, runProperties, Alone(textBox, width, height));
    }

    // What puts the top left of a shape's own box at the origin.
    static AccumulatedTransform AtOrigin(WPS.WordprocessingShape shape)
    {
        var offset = shape.GetFirstChild<WPS.ShapeProperties>()?.GetFirstChild<A.Transform2D>()?.Offset;
        return AccumulatedTransform.Identity with
        {
            OffsetX = -(offset?.X ?? 0),
            OffsetY = -(offset?.Y ?? 0)
        };
    }

    // The drawing one shape alone makes in a line, placed as one that floats is.
    static InlineShapeGroup Alone(DocumentElement shape, double width, double height) =>
        new()
        {
            ChildExtentX = width,
            ChildExtentY = height,
            Shapes = [],
            Members = [new(0, shape)],
            Box = (width, height),
            Extent = (0, 0, width, height),
            IsLone = true
        };

    /// <summary>
    /// The run of a shape alone in a line. The line keeps its extent and its effect edges for it, as for a
    /// picture: the room Word keeps for the 5pt round-capped stroke of brochures/04's chevrons, spilling past the
    /// extent. In compatibility mode 12 it is drawn its left and top edges further in, as a group is (see
    /// <see cref="ParseInlineShapeGroupRun"/>).
    /// </summary>
    /// <remarks>
    /// Word-probed (Word 16's XPS, 2026-12-24, edges of 12pt and 18pt): a rectangle, a gradient one and a rule
    /// stood at 97.9, 101.5 in mode 15 and 109.9, 119.5 in mode 12, a turned one as far again, and the text after
    /// each at 203.6 in both.
    /// </remarks>
    Run LoneShapeRun(Drawing drawing, double width, double height, double rotationDegrees, RunProperties runProperties, InlineShapeGroup shape)
    {
        var effectExtent = ReadEffectExtent(drawing);
        return new()
        {
            Text = "",
            Properties = runProperties,
            InlineImageWidthPoints = width,
            InlineImageHeightPoints = height,
            InlineImageEffectExtent = QuarterTurned(effectExtent, width, height, rotationDegrees),
            InlineShapeGroup = shape with
            {
                DrawOffsetXPoints = compatibilityMode <= 12 ? effectExtent?.Left ?? 0 : 0,
                DrawOffsetYPoints = compatibilityMode <= 12 ? effectExtent?.Top ?? 0 : 0
            }
        };
    }

    /// <summary>
    /// A shape standing alone in a line of text (<c>wp:inline</c>) that holds no text, as the run that holds it:
    /// a logo or an accent (cover-letters/10's custGeom moons), a photo in a shape (cover-letters/09's round
    /// one), or a rule between sections. One that draws nothing takes its room in the line all the same.
    /// </summary>
    /// <remarks>
    /// Word-probed (Word 16's XPS, 2026-12-24): a 100pt shape with neither fill nor line, and an empty text box
    /// with neither, put the text after them where a filled one did, at 185.6. A rule takes its extent and no
    /// more: one 5pt thick and 0 tall lay on the baseline of a line no taller for it, 0.2pt over it, as one of
    /// 0.75pt did.
    /// </remarks>
    Run? ParseInlineShapeRun(Drawing drawing, WPS.WordprocessingShape shape, MainDocumentPart mainPart, RunProperties runProperties)
    {
        var extent = drawing.Descendants<DW.Extent>().FirstOrDefault();
        if (extent?.Cx?.Value is not { } extentX ||
            extent.Cy?.Value is not { } extentY ||
            shape.GetFirstChild<WPS.ShapeProperties>() is not { } properties)
        {
            return null;
        }

        var width = extentX / OoxmlUnits.EmusPerPoint;
        var height = extentY / OoxmlUnits.EmusPerPoint;
        var geometry = MapGroupGeometry(properties);
        var isRule = geometry == GroupShapeGeometry.Line;
        if (width < 0 ||
            height < 0 ||
            (isRule ? width + height <= 0 : width <= 0 || height <= 0))
        {
            return null;
        }

        var transform = properties.GetFirstChild<A.Transform2D>();
        var rotationDegrees = transform == null ? 0 : ReadRotationDegrees(transform);
        if (ParseRichShape(shape, default, AtOrigin(shape), mainPart, width, height) is { } rich)
        {
            return LoneShapeRun(drawing, width, height, rotationDegrees, runProperties, Alone(rich, width, height));
        }

        // A rule is no higher than nothing, or no wider, and its group's space has to be
        var childExtentX = Math.Max(1.0, transform?.Extents?.Cx ?? extentX);
        var childExtentY = Math.Max(1.0, transform?.Extents?.Cy ?? extentY);
        var fill = WordShapeFill.Read(shape, themePart, currentThemeColors);
        var stroke = ReadGroupStroke(properties, shape.GetFirstChild<WPS.ShapeStyle>()?.LineReference);
        var blipFill = properties.GetFirstChild<A.BlipFill>();
        var image = blipFill != null ? ReadBlipImage(blipFill, ResolveHostPart(shape, mainPart)) : null;
        List<GroupShape> shapes = [];
        if (image != null ||
            stroke.WidthEmu > 0 ||
            (fill.ColorHex != null && !isRule))
        {
            if (image == null &&
                ShapeParser.Layers(properties, width, height) is { } layers)
            {
                shapes.AddRange(layers.Select(_ => Member(_.Subpaths, _)));
            }
            else
            {
                // Contours drive the SOLID fill's silhouette (custGeom logo art). Picture
                // fills keep them null so the ellipse clip stays the smooth geometric path.
                shapes.Add(Member(
                    image == null
                        ? ShapeParser.ExtractSubpaths(properties, width, height)
                          ?? PresetShapeGeometry.TryBuild(properties.GetFirstChild<A.PresetGeometry>(), width, height)
                        : null,
                    null));
            }
        }

        return LoneShapeRun(
            drawing,
            width,
            height,
            rotationDegrees,
            runProperties,
            new()
            {
                ChildExtentX = childExtentX,
                ChildExtentY = childExtentY,
                // Turned about the centre of its extent, as a group is: menus/07's mint waves are
                // custGeom rules at rot -4.55°, whose spill is the effectExtent the line reserves.
                RotationDegrees = rotationDegrees,
                Shapes = shapes
            });

        GroupShape Member(IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths, ShapeLayer? layer) =>
            new()
            {
                X = 0,
                Y = 0,
                Width = transform?.Extents?.Cx ?? extentX,
                Height = transform?.Extents?.Cy ?? extentY,
                ColorHex = stroke.ColorHex,
                LineWidthEmu = layer is {Stroked: false} ? 0 : stroke.WidthEmu,
                LineAlpha = stroke.Alpha,
                LineDashPattern = stroke.DashPattern,
                OpenOutline = layer is {Open: true},
                RoundCap = properties.GetFirstChild<A.Outline>()?.CapType?.Value == A.LineCapValues.Round,
                SquareCap = properties.GetFirstChild<A.Outline>()?.CapType?.Value == A.LineCapValues.Square,
                Geometry = geometry,
                Subpaths = subpaths,
                FlipHorizontal = transform?.HorizontalFlip?.Value == true,
                FlipVertical = transform?.VerticalFlip?.Value == true,
                FillColorHex = image != null || layer is {Filled: false} ? null : fill.ColorHex?.Shaded(layer?.Shade ?? 0),
                FillAlpha = fill.Alpha,
                Shadow = ReadOuterShadow(properties),
                ImageData = image?.Data,
                ImageContentType = image?.ContentType,
                ImageRasterFallbackData = image?.RasterFallbackData,
                ImageCrop = blipFill != null &&
                            image != null
                    ? BlipReader.ReadCrop(blipFill)
                    : null
            };
    }

    /// <summary>
    /// A shape in a line of text, alone or in a group, as one that floats, where a <see cref="GroupShape"/> has
    /// no room for its fill: a gradient, a pattern, or a picture that is tiled, faint, flipped, turned, or cut to
    /// more than a rectangle or an ellipse. Null for any other. Word draws each as it does on a floating shape
    /// (Word 16's XPS, 2026-12-24).
    /// </summary>
    FloatingShapeElement? ParseRichShape(
        WPS.WordprocessingShape shape,
        AnchorPositioning positioning,
        AccumulatedTransform transform,
        MainDocumentPart mainPart,
        double? width = null,
        double? height = null)
    {
        if (shape.GetFirstChild<WPS.ShapeProperties>() is not { } properties ||
            ShapeParser.IsLineShape(properties))
        {
            return null;
        }

        var fill = WordShapeFill.Read(shape, themePart, currentThemeColors);
        if (fill.Gradient == null &&
            fill.Pattern == null &&
            properties.GetFirstChild<A.BlipFill>() == null)
        {
            return null;
        }

        return ParseSolidFillShape(shape, positioning, transform, behindText: false, mainPart, width, height) is { } rich &&
               rich is not
               {
                   Gradient: null,
                   Pattern: null,
                   ImageTile: null,
                   ImageOpacity: 1,
                   Subpaths: null,
                   RotationDegrees: 0,
                   FlipHorizontal: false,
                   FlipVertical: false
               }
            ? rich
            : null;
    }

    /// <summary>
    /// Walks an <c>a:ln</c> / <c>a:solidFill</c> for the first solid colour we can resolve, in
    /// document order — an outline carries exactly one. Each colour flavour applies its own
    /// <c>lumMod</c>/<c>lumOff</c>/<c>tint</c>/<c>shade</c> children: ignoring them turns Word's
    /// "Lighter 80%" tints back into the saturated base colour.
    /// </summary>
    string? ExtractFirstFillColor(OpenXmlElement? element)
    {
        if (element == null)
        {
            return null;
        }

        foreach (var color in element.Descendants())
        {
            switch (color)
            {
                case A.RgbColorModelHex {Val.HasValue: true} rgb:
                    return ShapeParser.ApplyLiteralColorTransforms(rgb.Val.Value!, rgb);

                // Word caches the resolved value of a system colour in @lastClr; @val ("window",
                // "windowText") names a host UI colour a document renderer must not look up.
                case A.SystemColor {LastColor.HasValue: true} system:
                    return ShapeParser.ApplyLiteralColorTransforms(system.LastColor.Value!, system);

                case A.SchemeColor {Val.HasValue: true} scheme when currentThemeColors != null:
                    var schemeValue = ((IEnumValue) scheme.Val.Value).Value;
                    return currentThemeColors.ResolveColor(schemeValue, ShapeParser.ExtractColorTransforms(scheme));
            }
        }

        return null;
    }

    /// <summary>
    /// Parses a floating Drawing element to extract a text box (shape with text content, without WordArt
    /// transform). One in a line of text is a run (<see cref="ParseInlineTextBoxRun"/>).
    /// </summary>
    FloatingTextBoxElement? ParseTextBox(Drawing drawing, MainDocumentPart mainPart)
    {
        var anchor = AnchorOf(drawing);
        if (drawing.GetDimensions() is not var (widthPoints, heightPoints))
        {
            return null;
        }

        var wsp = drawing.OutsideText().OfType<WPS.WordprocessingShape>().FirstOrDefault();
        if (wsp == null)
        {
            return null;
        }

        var txbx = wsp.GetFirstChild<WPS.TextBoxInfo2>();
        if (txbx == null)
        {
            return null;
        }

        var txbxContent = txbx.GetFirstChild<TextBoxContent>();
        if (txbxContent == null)
        {
            return null;
        }

        if (HasGroupSiblings(wsp))
        {
            return null;
        }

        // Warped text is WordArt, which ParseWordArt reads
        if (IsWarped(wsp.GetFirstChild<WPS.TextBodyProperties>()))
        {
            return null;
        }

        var content = ParseBoxContent(txbxContent, wsp, WordShapeFill.Ground(wsp, currentThemeColors), mainPart);
        if (content.Count == 0)
        {
            return null;
        }

        var transform = wsp.GetFirstChild<WPS.ShapeProperties>()?.GetFirstChild<A.Transform2D>();
        return TextBoxOf(
            wsp,
            content,
            (0, 0, widthPoints, heightPoints, ShapeParser.ExtractTransform(transform).RotationDegrees),
            anchor?.ParsePositioning(page: anchorAlignmentPage) ?? default,
            anchor?.BehindDoc?.Value ?? false,
            mainPart,
            inGroup: false,
            anchor);
    }

    /// <summary>
    /// A shape's text box: its text in the rectangle its geometry sets aside for text, less the body's insets
    /// (<see cref="TextInsets"/>), over its fill and its frame.
    /// </summary>
    /// <param name="shape">The shape.</param>
    /// <param name="content">Its text.</param>
    /// <param name="box">Its box, from where its drawing is positioned, and how far it is turned.</param>
    /// <param name="positioning">Where its drawing stands.</param>
    /// <param name="behindText">Whether its drawing is behind the text.</param>
    /// <param name="mainPart">The document.</param>
    /// <param name="inGroup">Whether the drawing is a group, which the box is one shape of.</param>
    /// <param name="wrapped">The anchor that says how text goes round the box, where text does.</param>
    FloatingTextBoxElement TextBoxOf(
        WPS.WordprocessingShape shape,
        IReadOnlyList<DocumentElement> content,
        (double X, double Y, double Width, double Height, double RotationDegrees) box,
        AnchorPositioning positioning,
        bool behindText,
        MainDocumentPart mainPart,
        bool inGroup,
        DW.Anchor? wrapped = null)
    {
        // The side and clearances, read as a picture's are; which wrap it is is read here.
        var wrap = wrapped != null ? ParseWrap(wrapped) : default;
        var wrapType = WrapType.None;
        if (wrapped?.GetFirstChild<DW.WrapSquare>() != null)
        {
            wrapType = WrapType.Square;
        }
        else if (wrapped?.GetFirstChild<DW.WrapTight>() != null)
        {
            wrapType = WrapType.Tight;
        }
        else if (wrapped?.GetFirstChild<DW.WrapTopBottom>() != null)
        {
            wrapType = WrapType.TopAndBottom;
        }

        var properties = shape.GetFirstChild<WPS.ShapeProperties>();
        var body = shape.GetFirstChild<WPS.TextBodyProperties>();
        var (_, flipHorizontal, flipVertical) = ShapeParser.ExtractTransform(properties?.GetFirstChild<A.Transform2D>());
        var fill = WordShapeFill.Read(shape, themePart, currentThemeColors);

        // The box's frame, as any shape's: its own a:ln, else its style's line reference. Until
        // 2026-11-11 a box standing alone was read without one, and a text box Word inserted (a black
        // 0.5pt frame) drew bare.
        var (lineColor, lineWidth, lineAlpha) = properties == null
            ? (null, null, 1)
            : ShapeParser.ExtractLineStyle(shape, properties, currentThemeColors);
        var outline = ShapeParser.TextBoxOutline(properties, box.Width, box.Height);

        var hidesOverflow = HidesOverflow(shape);
        var noWrap = body?.Wrap?.Value == A.TextWrappingValues.None;
        var written = ReadTextInsets(body);
        return new()
        {
            Content = content,
            HidesOverflow = hidesOverflow,
            SideRoom = (written.Left, written.Right),
            FitsText = !hidesOverflow,
            Geometry = hidesOverflow && !noWrap ? null : TextBoxGeometry.Of(properties),
            InGroup = inGroup,
            AlignedAcross = inGroup ? null : positioning.AlignedAcross,
            AlignedDown = inGroup ? null : positioning.AlignedDown,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            RelativeHeight = positioning.RelativeHeight,
            LayoutInCell = positioning.LayoutInCell,
            HorizontalPositionPoints = positioning.HorizontalPositionPoints + box.X,
            VerticalPositionPoints = positioning.VerticalPositionPoints + box.Y,
            HorizontalAnchor = positioning.HorizontalAnchor,
            VerticalAnchor = positioning.VerticalAnchor,
            HorizontalPositionPercent = positioning.HorizontalPositionPercent,
            VerticalPositionPercent = positioning.VerticalPositionPercent,
            VerticalStrip = positioning.VerticalStrip,
            WrapType = wrapType,
            WrapTextSide = wrap.Side,
            WrapDistanceLeftPoints = wrap.DistLeft,
            WrapDistanceTopPoints = wrap.DistTop,
            WrapDistanceRightPoints = wrap.DistRight,
            WrapDistanceBottomPoints = wrap.DistBottom,
            BehindText = behindText,
            BackgroundColorHex = fill.PlainColor(),
            BackgroundAlpha = fill.Alpha,
            Gradient = fill.Gradient,
            Pattern = fill.Pattern,
            Picture = ReadPictureFill(shape, outline, box.Width, box.Height, mainPart),
            LineColorHex = lineColor,
            LineWidthPoints = lineWidth ?? 0,
            LineAlpha = lineAlpha,
            Subpaths = outline,
            Layers = ShapeParser.Layers(properties, box.Width, box.Height),
            RotationDegrees = box.RotationDegrees,
            FlipHorizontal = flipHorizontal,
            FlipVertical = flipVertical,
            Direction = ReadTextDirection(body),
            Insets = TextInsets(shape, box.Width, box.Height),
            NoWrap = noWrap,
            VerticalAlignment = ShapeParser.TextAnchor(body?.Anchor?.Value)
        };
    }

    static TextBoxDirection ReadTextDirection(WPS.TextBodyProperties? body) =>
        body?.Vertical?.InnerText switch
        {
            "vert" or "eaVert" => TextBoxDirection.TopToBottom,
            "vert270" => TextBoxDirection.BottomToTop,
            "mongolianVert" or "wordArtVert" or "wordArtVertRtl" => TextBoxDirection.TopToBottomRightward,
            _ => TextBoxDirection.Horizontal
        };

    /// <summary>
    /// What a shape keeps clear of text: its geometry's text rectangle, the body's insets within that and the
    /// half of its line that is inside the box.
    /// </summary>
    /// <remarks>
    /// Word-probed (2026-12-24), a box alone and one in a group alike: a 3pt line moved the text 1.6pt right
    /// and 1.8pt down, a 1pt one 0.6pt each way. It is the width the line states that counts, whether or not
    /// the line is drawn: 12pt of <c>a:noFill</c>, or of no fill at all, moved it 6pt. Where the shape states
    /// none its style's does (0.5pt for a second <c>a:lnRef</c> under <c>a:noFill</c>), and the three quarters
    /// of a point that a line of no width is drawn with moved nothing. In a group turned or scaled the insets
    /// stay as they are written.
    /// </remarks>
    WordArtInsets TextInsets(WPS.WordprocessingShape shape, double widthPoints, double heightPoints)
    {
        var insets = ReadTextInsets(shape.GetFirstChild<WPS.TextBodyProperties>());
        if (shape.GetFirstChild<WPS.ShapeProperties>() is not { } properties)
        {
            return insets;
        }

        var line = ShapeParser.StatedLineWidth(shape, properties, currentThemeColors) / 2;
        return insets +
               new WordArtInsets(line, line, line, line) +
               ShapeParser.TextInsets(properties, widthPoints, heightPoints);
    }

    /// <summary>
    /// A text box's blocks, their automatic text in the colour Word draws it in there. That is what the
    /// shape's style names for its font (<c>wps:style/a:fontRef</c>, white in the shapes Word inserts), or
    /// else what stands out on the box's own fill by the rule of shading (<see cref="IsDarkForAutomaticText"/>).
    /// Word-probed (2026-12-24): text of no colour or <c>auto</c>, in a table in the box too, takes
    /// it, while a colour of its run, its style or the document defaults wins; a style naming black
    /// keeps text black on a black box; and a grey <c>3A3A3A</c> fill turns text white where
    /// <c>3C3C3C</c> does not, however transparent the fill is. <see cref="WordShapeFill.Ground"/> says which
    /// fills count.
    /// </summary>
    List<DocumentElement> ParseBoxContent(TextBoxContent box, WPS.WordprocessingShape shape, string? fillHex, MainDocumentPart mainPart)
    {
        var automatic = automaticRunColorHex;
        if (ShapeParser.ExtractFontReferenceColor(shape, currentThemeColors) is { } styleColor)
        {
            // Black is what a run of no colour is drawn in.
            automatic = styleColor == "000000" ? null : styleColor;
        }
        else if (fillHex != null)
        {
            automatic = IsDarkForAutomaticText(fillHex) ? "FFFFFF" : null;
        }

        var outer = (automaticRunColorHex, plainRun, recolouredStyleRuns);
        if (automatic != automaticRunColorHex)
        {
            // What was resolved outside the box was resolved in the colour outside it.
            (automaticRunColorHex, plainRun, recolouredStyleRuns) = (automatic, null, new(ReferenceEqualityComparer.Instance));
        }

        var content = ReadBoxText(box, mainPart);
        (automaticRunColorHex, plainRun, recolouredStyleRuns) = outer;
        return content;
    }

    // A text box's blocks, whichever markup the box is in.
    List<DocumentElement> ReadBoxText(TextBoxContent box, MainDocumentPart mainPart)
    {
        var outer = inTextBox;
        inTextBox = true;
        var content = new List<DocumentElement>();
        foreach (var element in box.UnwrappedChildren())
        {
            AddBlock(element, mainPart, content);
        }

        inTextBox = outer;
        return content;
    }

    // WordArt's text as one paragraph of its runs, when a page field is among them: the layout gives the
    // field its page's number, where the text alone holds the one Word last saved.
    ParagraphElement? ReadFieldParagraph(TextBoxContent box, WPS.WordprocessingShape shape, MainDocumentPart mainPart)
    {
        if (!box.Descendants().Any(_ => _ is FieldChar or SimpleField))
        {
            return null;
        }

        var runs = ParseBoxContent(box, shape, null, mainPart)
            .OfType<ParagraphElement>()
            .SelectMany(_ => _.Runs)
            .ToList();
        if (runs.All(_ => _.PageField == PageFieldKind.None))
        {
            return null;
        }

        return new()
        {
            Runs = runs
        };
    }

    // The picture a shape of this outline and size is filled with; null for one with any other fill.
    PictureFill? ReadPictureFill(WPS.WordprocessingShape shape, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? outline, double width, double height, MainDocumentPart mainPart)
    {
        if (shape.GetFirstChild<WPS.ShapeProperties>()?.GetFirstChild<A.BlipFill>() is not { } fill ||
            ShapeParser.ExtractBlipFillImage(fill, ResolveHostPart(shape, mainPart), GetPartBytes) is not ({ } data, var contentType))
        {
            return null;
        }

        return new(data, contentType)
        {
            Opacity = BlipReader.ReadBlipOpacity(fill.GetFirstChild<A.Blip>()),
            Crop = BlipReader.OverOutline(BlipReader.ReadCrop(fill), outline),
            Tile = BlipReader.OverOutline(BlipReader.ReadTile(fill, data), outline, width, height)
        };
    }

    // True when the shape carries no renderable text: no txbx at all, or only Word's empty
    // placeholder paragraph (whitespace).
    static bool TextBoxHasNoText(WPS.WordprocessingShape wsp)
    {
        var textBox = wsp.GetFirstChild<WPS.TextBoxInfo2>();
        if (textBox == null)
        {
            return true;
        }

        return !textBox.Descendants<Text>().Any(static _ => !string.IsNullOrWhiteSpace(_.Text));
    }

    /// <summary>
    /// Parses ALL shapes from a drawing (handles groups with multiple shapes).
    /// Returns both text boxes and solid fill shapes.
    /// </summary>
    List<DocumentElement> ParseAllShapesFromDrawing(Drawing drawing, MainDocumentPart mainPart, Dictionary<DocumentElement, OpenXmlElement>? childSources = null)
    {
        var result = new List<DocumentElement>();

        var anchor = AnchorOf(drawing);
        if (anchor == null)
        {
            return result;
        }

        // Get base positioning from anchor
        var positioning = anchor.ParsePositioning(page: anchorAlignmentPage);
        var behindText = anchor.BehindDoc?.Value ?? false;

        // Check for a WordprocessingGroup
        var wgp = drawing.OutsideText().OfType<WPG.WordprocessingGroup>().FirstOrDefault();
        if (wgp != null)
        {
            // Get root group transform info
            var grpSpPr = wgp.GetFirstChild<WPG.GroupShapeProperties>();
            var grpXfrm = grpSpPr?.GetFirstChild<A.TransformGroup>();

            long chOffX = 0, chOffY = 0;
            long chExtCx = 1, chExtCy = 1;

            var chOff = grpXfrm?.ChildOffset;
            var chExt = grpXfrm?.ChildExtents;

            if (chOff != null)
            {
                chOffX = chOff.X ?? 0;
                chOffY = chOff.Y ?? 0;
            }

            if (chExt != null)
            {
                chExtCx = chExt.Cx ?? 1;
                chExtCy = chExt.Cy ?? 1;
            }

            var extent = anchor.Extent;
            // A group of zero-width vertical connectors legitimately has cx=0 in BOTH the
            // anchor extent and its child space (cards/06's page-2 fold lines). Clamp each
            // degenerate length to 1 like AccumulatedTransform.Of does for nested groups, so the
            // degenerate axis maps through unscaled rather than as 0/0.
            double rootExtCx = extent?.Cx ?? 1;
            double rootExtCy = extent?.Cy ?? 1;
            var rootScaleX = Math.Max(rootExtCx, 1) / Math.Max(chExtCx, 1);
            var rootScaleY = Math.Max(rootExtCy, 1) / Math.Max(chExtCy, 1);

            // The group's frame in anchor-relative points — children clip to it (Word cuts a
            // group's children at the group's extent box). A zero-area frame must not clip
            // (it would eat every child of a degenerate connector-only group).
            (double Left, double Top, double Width, double Height)? groupFrame =
                extent?.Cx != null &&
                extent.Cy != null &&
                extent.Cx.Value > 0 &&
                extent.Cy.Value > 0
                    ? (positioning.HorizontalPositionPoints,
                        positioning.VerticalPositionPoints,
                        extent.Cx.Value / OoxmlUnits.EmusPerPoint,
                        extent.Cy.Value / OoxmlUnits.EmusPerPoint)
                    : null;

            // Process all shapes in the group (including nested grpSp groups)
            foreach (var wsp in wgp.OutsideText().OfType<WPS.WordprocessingShape>())
            {
                // Get accumulated transform from all ancestor grpSp groups
                var accumTransform = AccumulatedTransform.Of(wsp, chOffX, chOffY, rootScaleX, rootScaleY);

                var textBox = ParseTextBoxFromShape(wsp, positioning, accumTransform, behindText, mainPart);
                if (textBox != null)
                {
                    result.Add(textBox);
                    childSources?[textBox] = wsp;
                }
                else if (TextBoxHasNoText(wsp))
                {
                    // Fall back to solid-fill parsing for shapes without TEXT: no txbx at all, or a
                    // txbx that is only Word's empty placeholder (templated artwork stores one in
                    // every decorative shape — labels/14's navy card bodies are roundRects with an
                    // empty txbx). Shape geometry mirrors with its ancestors' flips (cards/03's streamer sits in
                    // a flipH'd nested group); the text-box path above keeps the flip-free
                    // transform.
                    var shapeTransform = AccumulatedTransform.Of(wsp, chOffX, chOffY, rootScaleX, rootScaleY, composeFlips: true);
                    var solidShape = ParseSolidFillShape(wsp, positioning, shapeTransform, behindText, mainPart, groupFrame: groupFrame);
                    if (solidShape != null)
                    {
                        result.Add(solidShape);
                        childSources?[solidShape] = wsp;
                    }
                }
            }
        }
        else
        {
            // Single shape
            var wsp = drawing.OutsideText().OfType<WPS.WordprocessingShape>().FirstOrDefault();
            if (wsp != null)
            {
                var extent = anchor.Extent;
                var widthPoints = (extent?.Cx ?? 0) / OoxmlUnits.EmusPerPoint;
                var heightPoints = (extent?.Cy ?? 0) / OoxmlUnits.EmusPerPoint;

                var textBox = ParseTextBoxFromShape(wsp, positioning, AccumulatedTransform.Identity, behindText, mainPart, widthPoints, heightPoints);
                if (textBox != null)
                {
                    result.Add(textBox);
                    childSources?[textBox] = wsp;
                }
                else if (TextBoxHasNoText(wsp))
                {
                    // See note above — only text-free shapes feed the solid-fill fallback.
                    var solidShape = ParseSolidFillShape(wsp, positioning, AccumulatedTransform.Identity, behindText, mainPart, widthPoints, heightPoints);
                    if (solidShape != null)
                    {
                        result.Add(solidShape);
                    }
                }
            }
        }

        return result;
    }

    static bool HasRenderableContent(List<DocumentElement> elements)
    {
        foreach (var element in elements)
        {
            if (element is ParagraphElement para)
            {
                if (para.Runs.Any(_ => _ is not {Text: null or "", InlineImageData: null, InlineShapeGroup: null, InlineChart: null}))
                {
                    return true;
                }
            }
            else
            {
                // Tables, images, etc. always count as renderable.
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Parses a solid fill shape (no text box) as a FloatingShapeElement. A shape anchored on its own
    /// is given its anchor's extent as <paramref name="overrideWidth"/> and
    /// <paramref name="overrideHeight"/>, which its own <c>a:xfrm</c> does not replace (see
    /// <see cref="OpenXmlExtensions.FoldRelativeSizes"/>).
    /// </summary>
    FloatingShapeElement? ParseSolidFillShape(
        WPS.WordprocessingShape wsp,
        AnchorPositioning positioning,
        AccumulatedTransform accumTransform,
        bool behindText,
        MainDocumentPart mainPart,
        double? overrideWidth = null,
        double? overrideHeight = null,
        (double Left, double Top, double Width, double Height)? groupFrame = null)
    {
        var shapeProps = wsp.GetFirstChild<WPS.ShapeProperties>();
        if (shapeProps == null)
        {
            return null;
        }

        // A blip fill is an image texture. ShapeParser's behindDoc sweep parses these too, but
        // for walk-owned groups (cell-anchored, non-identity nesting) this walk is the only
        // parser whose output survives the merge (cover-letters/09's circular profile photo
        // lives in a cell-anchored group). Identity
        // body groups still dual-parse; the position/size dedup collapses the twins.
        byte[]? imageData = null;
        string? imageContentType = null;
        ImageCrop? imageCrop = null;
        ImageTile? imageTile = null;
        var imageOpacity = 1d;
        if (shapeProps.GetFirstChild<A.BlipFill>() is { } blipFill)
        {
            (imageData, imageContentType) = ShapeParser.ExtractBlipFillImage(blipFill, ResolveHostPart(blipFill, mainPart), GetPartBytes);
            if (imageData == null)
            {
                return null;
            }

            imageCrop = BlipReader.ReadCrop(blipFill);
            imageTile = BlipReader.ReadTile(blipFill, imageData);
            imageOpacity = BlipReader.ReadBlipOpacity(blipFill.GetFirstChild<A.Blip>());
        }

        // prstGeom prst="line" — stroke-only connector. Has no fill (and typically cy=0
        // for a horizontal line, cx=0 for a vertical), so the rest of the fill-driven
        // pipeline can't render it. Emit a FloatingShapeElement with the line color/width
        // and let the renderer's stroke branch draw it. Must run before the noFill bail-out
        // because line connectors carry an explicit <a:noFill/> alongside the stroke.
        if (ShapeParser.IsLineShape(shapeProps))
        {
            return ParseLineShape(wsp, shapeProps, positioning, accumTransform, behindText);
        }

        // An explicit <a:noFill/> in spPr means the shape has no fill, even if the
        // wps:style contains a fillRef — the direct property always wins. It does not mean
        // invisible: a visible stroke still draws the frame, and in walk-owned groups this parser
        // is the only one whose output survives the merge (cards/13's white card outlines sit in
        // translation-remapped nested groups). Text-box carriers keep ShapeParser's rule and stay
        // skipped — their chrome belongs to the text-box path.
        if (shapeProps.GetFirstChild<A.NoFill>() != null &&
            wsp.GetFirstChild<WPS.TextBoxInfo2>() != null)
        {
            return null;
        }

        // Every corpus gradient sits on a GROUP child (labels/04's 90° accent bars, cover-letters/06's
        // banner segments), reaching this walk or ShapeParser's grouped path, and labels/07's 27 collage
        // pieces inherit their cluster group's accent colour (a:grpFill).
        var fill = WordShapeFill.Read(wsp, themePart, currentThemeColors);
        var fillColorHex = fill.PlainColor();
        var (gradient, pattern) = (fill.Gradient, fill.Pattern);

        // Resolve the outline once. A shape can be stroke-only (no fill) — e.g. the thin accent
        // rules down the left and across the top of the Agenda template, which are stroked
        // custom-geometry line segments (moveTo + lnTo) with no fill. Those must still render, so
        // don't bail purely because there's no fill; only bail when there's neither fill nor stroke.
        var (lineColorHex, lineWidthPoints, lineAlpha) = ShapeParser.ExtractLineStyle(wsp, shapeProps, currentThemeColors);
        // Dashed outlines render through the same LineDashPattern the line connectors use
        // (letters/05's dashed letterhead rules). A preset the dash table doesn't map draws solid.
        var strokeDashPattern = MapPresetDashPattern(
            shapeProps.GetFirstChild<A.Outline>()?.GetFirstChild<A.PresetDash>()?.Val);
        var hasStroke = lineColorHex != null &&
                        lineWidthPoints is > 0;
        if (fillColorHex == null &&
            imageData == null &&
            !hasStroke)
        {
            return null;
        }

        var xfrm = shapeProps.GetFirstChild<A.Transform2D>();

        var xPt = positioning.HorizontalPositionPoints;
        var yPt = positioning.VerticalPositionPoints;
        var widthPt = overrideWidth ?? 0;
        var heightPt = overrideHeight ?? 0;
        double rotationDegrees = 0;
        var flipHorizontal = false;
        var flipVertical = false;

        if (xfrm != null)
        {
            var off = xfrm.Offset;
            var ext = xfrm.Extents;
            var mapped = accumTransform.MapRectangle(
                off?.X ?? 0,
                off?.Y ?? 0,
                ext?.Cx ?? 0,
                ext?.Cy ?? 0);

            if (off != null)
            {
                xPt = positioning.HorizontalPositionPoints + mapped.X.EmuToPoints();
                yPt = positioning.VerticalPositionPoints + mapped.Y.EmuToPoints();
            }

            if (ext != null)
            {
                widthPt = overrideWidth ?? mapped.Width.EmuToPoints();
                heightPt = overrideHeight ?? mapped.Height.EmuToPoints();
            }

            // The shape's own rotation composed with the rotation its ancestor groups apply
            // (e.g. the label sheets rotate each card's wave sub-group 270°). A mirroring
            // ancestor reverses the sense of the shape's own rotation (F·R(θ) = R(−θ)·F) and
            // XORs into its vertical flip — MapRectangle's canonical det<0 decomposition is
            // rotation + flipV.
            rotationDegrees = mapped.RotationDegrees;
            double ownRotation = 0;
            if (xfrm.Rotation?.HasValue == true)
            {
                ownRotation = xfrm.Rotation.Value / 60000.0;
            }

            rotationDegrees += mapped.FlipVertical ? -ownRotation : ownRotation;
            (_, flipHorizontal, flipVertical) = ShapeParser.ExtractTransform(xfrm);
            flipVertical ^= mapped.FlipVertical;
        }

        if (widthPt <= 0 || heightPt <= 0)
        {
            return null;
        }

        // Without this, custGeom shapes (e.g. half-circle decorations with cubic-bezier arcs)
        // render as their bounding rect instead of the actual curved silhouette.
        var subpaths = ShapeParser.ExtractSubpaths(shapeProps, widthPt, heightPt);

        // An image fill clips to the shape's real silhouette, so a preset beyond the enum's
        // Rect/Ellipse needs its built contours (newsletters/13's arch-top photo is a
        // round2SameRect). Stroke-only shapes need them too — the outline IS the preset's
        // silhouette (letters/05's triangle) — and so do GRADIENT fills, which the guard
        // below otherwise drops for want of geometry (labels/04's light-blue hexagon
        // accents). Solid fills keep the Preset fast path when the preset IS a rect or
        // ellipse; any other solid preset needs its contours too, or it fills its bounding
        // box (cards/02's ticket stars and notched plaque tickets).
        if (subpaths == null &&
            (imageData != null || fillColorHex == null || gradient != null || pattern != null || !ShapeParser.HasStrokeablePresetOutline(shapeProps)))
        {
            subpaths = PresetShapeGeometry.TryBuild(
                shapeProps.GetFirstChild<A.PresetGeometry>(), widthPt, heightPt);
        }

        var layers = ShapeParser.Layers(shapeProps, widthPt, heightPt);

        // A stroke-only shape whose geometry produced no contours can only stroke faithfully
        // when it is a plain rect/ellipse preset (business/06's LOGO frame, labels/02's label
        // borders); a custGeom without a path or an unbuilt preset would stroke a bounding box
        // Word doesn't draw.
        if (fillColorHex == null &&
            imageData == null &&
            subpaths == null &&
            !ShapeParser.HasStrokeablePresetOutline(shapeProps))
        {
            return null;
        }

        // Gradients and patterns render through FillShape's geometry the same way: parsed contours or a
        // plain rect/ellipse preset. An unbuilt preset would paint its BOUNDING BOX (labels/04's
        // hexagon accents), and the stroke would box the same way, so the shape drops entirely.
        if ((gradient != null || pattern != null) &&
            subpaths == null &&
            !ShapeParser.HasStrokeablePresetOutline(shapeProps))
        {
            return null;
        }

        // A gradient still runs over the whole of a shape cut below
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? fillOutline = null;

        // Word cuts group children at the group's frame. Both boxes share the anchor's
        // coordinate space, so the clip is plain geometry on the unit-square contours.
        // Rotated and percent-positioned/sized shapes resolve differently at render and are
        // left unclipped (none of the affected templates rotate their out-of-frame pieces).
        // Image-textured shapes are exempt like pictures are: group photos legitimately
        // overflow their frame (clipping them measured +0.99 worse).
        if (groupFrame is { } frame &&
            imageData == null &&
            rotationDegrees == 0 &&
            positioning.HorizontalPositionPercent == null &&
            positioning.VerticalPositionPercent == null &&
            !GroupFrameClipper.TryClip(ref subpaths, ref layers, ref fillOutline, (xPt, yPt, widthPt, heightPt), frame))
        {
            return null;
        }

        return new()
        {
            WidthPoints = widthPt,
            HeightPoints = heightPt,
            RelativeHeight = positioning.RelativeHeight,
            LayoutInCell = positioning.LayoutInCell,
            HorizontalPositionPoints = xPt,
            VerticalPositionPoints = yPt,
            HorizontalAnchor = positioning.HorizontalAnchor,
            VerticalAnchor = positioning.VerticalAnchor,
            HorizontalPositionPercent = positioning.HorizontalPositionPercent,
            VerticalPositionPercent = positioning.VerticalPositionPercent,
            VerticalStrip = positioning.VerticalStrip,
            BehindText = behindText,
            FillColorHex = fillColorHex,
            FillAlpha = fill.Alpha,
            Gradient = gradient,
            Pattern = pattern,
            FillOutline = fillOutline,
            ImageData = imageData,
            ImageContentType = imageContentType,
            ImageCrop = BlipReader.OverOutline(imageCrop, subpaths),
            ImageTile = BlipReader.OverOutline(imageTile, subpaths, widthPt, heightPt),
            ImageOpacity = imageOpacity,
            // Solid-filled shapes stroke their <a:ln> exactly like ShapeParser's solid branch
            // (letters/05's p1 triangle is a WHITE-filled custGeom whose thick teal stroke is
            // the only visible ink). Image fills stroke like ShapeParser's blip branch does
            // (a photo shape's border ring).
            LineColorHex = lineColorHex,
            LineWidthPoints = lineWidthPoints,
            LineAlpha = lineAlpha,
            LineDashPattern = strokeDashPattern,
            Preset = ShapeParser.ExtractPresetShape(shapeProps),
            Subpaths = subpaths,
            Layers = layers,
            RotationDegrees = rotationDegrees,
            FlipHorizontal = flipHorizontal,
            FlipVertical = flipVertical
        };
    }

    FloatingShapeElement? ParseLineShape(
        WPS.WordprocessingShape wsp,
        WPS.ShapeProperties shapeProps,
        AnchorPositioning positioning,
        AccumulatedTransform accumTransform,
        bool behindText)
    {
        var (lineColor, lineWidth, _) = ShapeParser.ExtractLineStyle(wsp, shapeProps, currentThemeColors);
        if (lineColor == null || lineWidth is not > 0)
        {
            return null;
        }

        var xfrm = shapeProps.GetFirstChild<A.Transform2D>();
        if (xfrm?.Offset is not { } off ||
            xfrm.Extents is not { } ext)
        {
            return null;
        }

        // A line segment is symmetric under 180-degree rotation, and a 90/270-degree rotation
        // about the box centre is a transpose of the box — both render on the rect-stroke
        // path (labels/03's tear lines are 90-degree sysDot connectors). Anything oblique
        // still bails: the rect-stroke path can't draw a diagonal.
        var offX = (long) (off.X ?? 0);
        var offY = (long) (off.Y ?? 0);
        var extCx = (long) (ext.Cx ?? 0);
        var extCy = (long) (ext.Cy ?? 0);
        if (xfrm.Rotation?.Value is { } rot &&
            rot != 0)
        {
            var ownDegrees = NormalizeDegrees(rot / 60000.0);
            if (IsQuarterTurn(ownDegrees))
            {
                (offX, offY, extCx, extCy) = TransposeAboutCentre(offX, offY, extCx, extCy);
            }
            else if (!IsHalfTurn(ownDegrees))
            {
                return null;
            }
        }

        // Dash presets render through the stroke dash pattern; anything unmapped stays solid.
        var dashPattern = MapPresetDashPattern(
            shapeProps.GetFirstChild<A.Outline>()?.GetFirstChild<A.PresetDash>()?.Val);

        var mapped = accumTransform.MapRectangle(offX, offY, extCx, extCy);

        // Group-sourced rotation: same quarter/half-turn policy as the shape's own rotation.
        // MapRectangle already sizes by the rotated basis vectors, so a quarter-turn arrives
        // with the box axes ALREADY swapped — only oblique angles bail.
        var groupDegrees = NormalizeDegrees(mapped.RotationDegrees);
        if (Math.Abs(groupDegrees) > 0.01 &&
            !IsQuarterTurn(groupDegrees) &&
            !IsHalfTurn(groupDegrees))
        {
            return null;
        }

        var finalX = mapped.X;
        var finalY = mapped.Y;
        var widthPt = mapped.Width.EmuToPoints();
        var heightPt = mapped.Height.EmuToPoints();

        // Lines have a zero extent on the perpendicular axis. Bail if both are zero
        // (degenerate point) — there's nothing to draw.
        if (widthPt <= 0 &&
            heightPt <= 0)
        {
            return null;
        }

        // A line runs from one corner of its box to the other, which a flat box strokes as its own
        // edge but a box with both extents does not: wedding/04's spine, a line 1.6pt wide and 914pt
        // tall, drew as two rules 1.6pt apart where Word draws one, leaning across the box. Its ends
        // (a:headEnd at the start, a:tailEnd at the end) are drawn too where they are ovals: a disc of
        // the line's colour on the end point, as many line widths across as DrawingML's sm / med / lg
        // say (2 / 3 / 5) - wedding/04's 2pt section rules end in Word's 6pt dots.
        var outline = shapeProps.GetFirstChild<A.Outline>();
        var head = OvalEnd(outline?.GetFirstChild<A.HeadEnd>(), lineWidth.Value);
        var tail = OvalEnd(outline?.GetFirstChild<A.TailEnd>(), lineWidth.Value);
        var unrotated = (xfrm.Rotation?.Value ?? 0) == 0 &&
                        Math.Abs(groupDegrees) <= 0.01;
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? segment = null;
        var reach = 0d;
        if (unrotated &&
            (widthPt > 0 && heightPt > 0 || head != null || tail != null))
        {
            var flipH = xfrm.HorizontalFlip?.Value == true;
            var flipV = xfrm.VerticalFlip?.Value == true ^ mapped.FlipVertical;
            (double X, double Y) start = (flipH ? widthPt : 0, flipV ? heightPt : 0);
            (double X, double Y) end = (flipH ? 0 : widthPt, flipV ? 0 : heightPt);
            reach = Math.Max(head?.Reach ?? 0, tail?.Reach ?? 0);
            var boxWidth = widthPt + 2 * reach;
            var boxHeight = heightPt + 2 * reach;

            (double X, double Y) Unit((double X, double Y) point) =>
                ((point.X + reach) / boxWidth, (point.Y + reach) / boxHeight);

            List<IReadOnlyList<(double X, double Y)>> contours = [[Unit(start), Unit(end)]];
            if (head is { } headEnd)
            {
                contours.Add(Disc(start, end, headEnd).Select(Unit).ToArray());
            }

            if (tail is { } tailEnd)
            {
                contours.Add(Disc(end, start, tailEnd).Select(Unit).ToArray());
            }

            segment = contours;
            widthPt = boxWidth;
            heightPt = boxHeight;
        }

        return new()
        {
            WidthPoints = widthPt,
            HeightPoints = heightPt,
            Subpaths = segment,
            OpenOutline = segment != null,
            FillColorHex = head != null || tail != null ? lineColor : null,
            RelativeHeight = positioning.RelativeHeight,
            LayoutInCell = positioning.LayoutInCell,
            HorizontalPositionPoints = positioning.HorizontalPositionPoints + finalX.EmuToPoints() - reach,
            VerticalPositionPoints = positioning.VerticalPositionPoints + finalY.EmuToPoints() - reach,
            HorizontalAnchor = positioning.HorizontalAnchor,
            VerticalAnchor = positioning.VerticalAnchor,
            HorizontalPositionPercent = positioning.HorizontalPositionPercent,
            VerticalPositionPercent = positioning.VerticalPositionPercent,
            VerticalStrip = positioning.VerticalStrip,
            BehindText = behindText,
            LineColorHex = lineColor,
            LineWidthPoints = lineWidth,
            LineDashPattern = dashPattern
        };
    }

    /// <summary>An oval line end's outer diameters in points, along the line and across it.</summary>
    readonly record struct OvalLineEnd(double Along, double Across, double LineWidth)
    {
        /// <summary>How far the end reaches past its end point, in any direction.</summary>
        public double Reach => Math.Max(Along, Across) / 2;
    }

    // An a:headEnd / a:tailEnd of type oval, sized in line widths as DrawingML sizes an end: sm 2,
    // med 3 (the default), lg 5, its w across the line and its len along it. Null for any other end.
    static OvalLineEnd? OvalEnd(A.LineEndPropertiesType? end, double lineWidth)
    {
        if (end?.Type?.Value != A.LineEndValues.Oval)
        {
            return null;
        }

        static double Multiple(string? size) =>
            size switch
            {
                "sm" => 2,
                "lg" => 5,
                _ => 3
            };

        var across = Multiple(end.Width?.HasValue == true ? ((IEnumValue) end.Width.Value).Value : null);
        var along = Multiple(end.Length?.HasValue == true ? ((IEnumValue) end.Length.Value).Value : null);
        return new(along * lineWidth, across * lineWidth, lineWidth);
    }

    // The disc an oval end draws at a line's end point, as a polygon whose stroke (the line's width) brings
    // it out to the end's diameters, its long axis along the line.
    static IEnumerable<(double X, double Y)> Disc((double X, double Y) at, (double X, double Y) toward, OvalLineEnd end)
    {
        var deltaX = toward.X - at.X;
        var deltaY = toward.Y - at.Y;
        var length = Math.Sqrt(deltaX * deltaX + deltaY * deltaY);
        var (alongX, alongY) = length > 0 ? (deltaX / length, deltaY / length) : (1d, 0d);
        var semiAlong = Math.Max(0.05, (end.Along - end.LineWidth) / 2);
        var semiAcross = Math.Max(0.05, (end.Across - end.LineWidth) / 2);
        const int steps = 32;
        for (var i = 0; i < steps; i++)
        {
            var angle = 2 * Math.PI * i / steps;
            var cos = Math.Cos(angle) * semiAlong;
            var sin = Math.Sin(angle) * semiAcross;
            yield return (at.X + alongX * cos - alongY * sin, at.Y + alongY * cos + alongX * sin);
        }
    }

    static double NormalizeDegrees(double degrees)
    {
        var normalized = degrees % 360;
        if (normalized < 0)
        {
            normalized += 360;
        }

        return normalized;
    }

    static bool IsQuarterTurn(double degrees) =>
        Math.Abs(degrees - 90) < 0.01 || Math.Abs(degrees - 270) < 0.01;

    static bool IsHalfTurn(double degrees) =>
        Math.Abs(degrees - 180) < 0.01;

    static (long OffX, long OffY, long ExtCx, long ExtCy) TransposeAboutCentre(long offX, long offY, long extCx, long extCy)
    {
        var centreX = offX + extCx / 2;
        var centreY = offY + extCy / 2;
        return (centreX - extCy / 2, centreY - extCx / 2, extCy, extCx);
    }

    /// <summary>
    /// A preset dash as alternating on/off lengths in multiples of the line width — the
    /// DrawingML convention (ECMA-376 ST_PresetLineDashVal). Null = solid (or an unmapped
    /// preset, which draws solid rather than inventing a pattern).
    /// </summary>
    internal static IReadOnlyList<double>? MapPresetDashPattern(EnumValue<A.PresetLineDashValues>? dash)
    {
        if (dash?.Value is not { } value || value == A.PresetLineDashValues.Solid)
        {
            return null;
        }

        if (value == A.PresetLineDashValues.Dot)
        {
            return [1, 3];
        }

        if (value == A.PresetLineDashValues.SystemDot)
        {
            return [1, 1];
        }

        if (value == A.PresetLineDashValues.Dash)
        {
            return [4, 3];
        }

        if (value == A.PresetLineDashValues.SystemDash)
        {
            return [3, 1];
        }

        if (value == A.PresetLineDashValues.LargeDash)
        {
            return [8, 3];
        }

        if (value == A.PresetLineDashValues.DashDot)
        {
            return [4, 3, 1, 3];
        }

        if (value == A.PresetLineDashValues.LargeDashDot)
        {
            return [8, 3, 1, 3];
        }

        if (value == A.PresetLineDashValues.LargeDashDotDot)
        {
            return [8, 3, 1, 3, 1, 3];
        }

        if (value == A.PresetLineDashValues.SystemDashDot)
        {
            return [3, 1, 1, 1];
        }

        if (value == A.PresetLineDashValues.SystemDashDotDot)
        {
            return [3, 1, 1, 1, 1, 1];
        }

        return null;
    }

    // A text box that resizes to its text (wps:bodyPr/a:spAutoFit) never overflows; any other hides
    // what does not fit, whatever its vertOverflow says.
    static bool HidesOverflow(WPS.WordprocessingShape wsp) =>
        wsp.GetFirstChild<WPS.TextBodyProperties>()?.GetFirstChild<A.ShapeAutoFit>() == null;

    /// <summary>
    /// Parses a text box from a WordprocessingShape, mapping its box through the accumulated
    /// transform of the groups above it — the identity for a shape standing alone. A shape standing
    /// alone is given its anchor's extent as <paramref name="anchorWidth"/> and
    /// <paramref name="anchorHeight"/>, which size it whatever its own <c>a:xfrm</c> says: a
    /// percentage size is folded into the extent alone (see
    /// <see cref="OpenXmlExtensions.FoldRelativeSizes"/>).
    /// </summary>
    FloatingTextBoxElement? ParseTextBoxFromShape(
        WPS.WordprocessingShape wsp,
        AnchorPositioning positioning,
        AccumulatedTransform accumTransform,
        bool behindText,
        MainDocumentPart mainPart,
        double? anchorWidth = null,
        double? anchorHeight = null)
    {
        var txbx = wsp.GetFirstChild<WPS.TextBoxInfo2>();
        if (txbx == null)
        {
            return null;
        }

        var txbxContent = txbx.GetFirstChild<TextBoxContent>();
        if (txbxContent == null)
        {
            return null;
        }

        // Skip WordArt (has text transform)
        if (IsWarped(wsp.GetFirstChild<WPS.TextBodyProperties>()))
        {
            return null;
        }

        var shapeProps = wsp.GetFirstChild<WPS.ShapeProperties>();
        var xfrm = shapeProps?.GetFirstChild<A.Transform2D>();

        double xPt = 0;
        double yPt = 0;
        var widthPt = anchorWidth ?? 0;
        var heightPt = anchorHeight ?? 0;
        double rotationDegrees = 0;

        if (xfrm != null)
        {
            var off = xfrm.Offset;
            var ext = xfrm.Extents;
            var mapped = accumTransform.MapRectangle(
                off?.X ?? 0,
                off?.Y ?? 0,
                ext?.Cx ?? 0,
                ext?.Cy ?? 0);

            if (off != null)
            {
                xPt = mapped.X.EmuToPoints();
                yPt = mapped.Y.EmuToPoints();
            }

            if (ext != null)
            {
                widthPt = anchorWidth ?? mapped.Width.EmuToPoints();
                heightPt = anchorHeight ?? mapped.Height.EmuToPoints();
            }

            // The shape's own rotation (in 60,000ths of a degree) composed with the rotation
            // its ancestor groups apply
            rotationDegrees = mapped.RotationDegrees;
            if (xfrm.Rotation?.HasValue == true)
            {
                rotationDegrees += xfrm.Rotation.Value / 60000.0;
            }
        }

        if (widthPt <= 0 || heightPt <= 0)
        {
            return null;
        }

        var content = ParseBoxContent(txbxContent, wsp, WordShapeFill.Ground(wsp, currentThemeColors), mainPart);
        if (!HasRenderableContent(content))
        {
            // Word documents commonly use a wsp with an empty txbx as the carrier for a behind-text
            // decorative shape (e.g. a full-page coloured rectangle plus an anchored picture). The
            // FloatingShapeElement emitted by ShapeParser already covers the fill; emitting a
            // FloatingTextBoxElement here too would draw the bg again on top of any same-anchor
            // image overlay, masking it. Skip when there's no actual text, unless the shape takes its
            // size from it: Word drew one 100pt high over an empty paragraph 18.7pt high.
            if (HidesOverflow(wsp))
            {
                return null;
            }
        }

        return TextBoxOf(wsp, content, (xPt, yPt, widthPt, heightPt, rotationDegrees), positioning, behindText, mainPart, inGroup: anchorWidth == null);
    }

    /// <summary>
    /// Parses a Drawing element to extract a WordArt shape.
    /// Returns WordArtElement for inline WordArt, FloatingWordArtElement for anchored WordArt, and null
    /// for a box whose text is not warped: that is a text box, which <see cref="ParseTextBox"/> reads, or
    /// <see cref="ParseInlineTextBoxRun"/> where it stands in a line of text.
    /// </summary>
    DocumentElement? ParseWordArt(Drawing drawing, MainDocumentPart mainPart, TextAlignment alignment = TextAlignment.Left, double spacingBefore = 0, double spacingAfter = 0, ParagraphProperties? hostParagraph = null)
    {
        var anchor = AnchorOf(drawing);
        var isAnchored = anchor != null;
        if (drawing.GetDimensions() is not var (widthPoints, heightPoints))
        {
            return null;
        }

        // Find WordprocessingShape element (wps:wsp)
        var wsp = drawing.OutsideText().OfType<WPS.WordprocessingShape>().FirstOrDefault();
        if (wsp == null)
        {
            return null;
        }

        // Get text content from text box (wps:txbx/w:txbxContent)
        var txbx = wsp.GetFirstChild<WPS.TextBoxInfo2>();
        if (txbx == null)
        {
            return null;
        }

        var txbxContent = txbx.GetFirstChild<TextBoxContent>();
        if (txbxContent == null)
        {
            return null;
        }

        if (HasGroupSiblings(wsp))
        {
            return null;
        }

        // A box whose text is not warped is a text box, however little it holds: read as a line of
        // WordArt it lost its fill, its frame, its insets, its wrapping and the look of every run but the
        // first, and the text shrank to one line (issue #199 for a box of more than one paragraph).
        var bodyPr = wsp.GetFirstChild<WPS.TextBodyProperties>();
        if (!IsWarped(bodyPr))
        {
            return null;
        }

        // Extract text from paragraphs in text box
        var textBuilder = new StringBuilder();
        foreach (var para in txbxContent.Descendants<Paragraph>())
        {
            foreach (var run in para.Descendants<OoxmlRun>())
            {
                foreach (var text in run.Descendants<Text>())
                {
                    textBuilder.Append(text.Text.ReplaceSeparatorsWithSpace());
                }
            }
        }

        var wordArtText = textBuilder.TrimmedToString();
        var fieldParagraph = ReadFieldParagraph(txbxContent, wsp, mainPart);
        if (wordArtText.Length == 0 &&
            fieldParagraph == null)
        {
            return null;
        }

        // Parse font properties from the first run
        var fontFamily = effectiveDefaultFont;
        double fontSize = 36;
        var bold = false;
        var italic = false;
        string? fillColor = null;

        var firstRun = txbxContent.Descendants<OoxmlRun>().FirstOrDefault();
        if (firstRun?.RunProperties != null)
        {
            var runProps = firstRun.RunProperties;

            var runFonts = runProps.GetFirstChild<RunFonts>();
            if (runFonts != null)
            {
                if (runFonts.AsciiTheme?.HasValue == true &&
                    currentThemeFonts != null)
                {
                    var themeValue = ((IEnumValue) runFonts.AsciiTheme.Value).Value;
                    var resolvedFont = currentThemeFonts.ResolveFont(themeValue);
                    if (resolvedFont != null)
                    {
                        fontFamily = resolvedFont;
                    }
                }
                else if (runFonts.Ascii?.HasValue == true)
                {
                    fontFamily = runFonts.Ascii.Value!;
                }
            }

            var fontSizeElement = runProps.GetFirstChild<FontSize>();
            if (OoxmlUnits.FontSizeHalfPointsToPoints(fontSizeElement?.Val?.Value) is { } declaredSize)
            {
                fontSize = declaredSize;
            }

            var boldElement = runProps.GetFirstChild<Bold>();
            if (boldElement != null)
            {
                bold = boldElement.IsOn();
            }

            var italicElement = runProps.GetFirstChild<Italic>();
            if (italicElement != null)
            {
                italic = italicElement.IsOn();
            }

            var colorElement = runProps.GetFirstChild<Color>();
            if (colorElement?.Val?.HasValue == true)
            {
                fillColor = colorElement.Val.Value;
            }
        }

        // Parse text transform preset from body properties
        var transform = WordArtTransform.None;
        double? warpAdjust = null;
        string? outlineColor = null;
        double outlineWidth = 0;
        var hasShadow = false;
        var hasReflection = false;
        var hasGlow = false;

        // Parse preset text warp (prstTxWarp)
        var prstTxWarp = bodyPr?.GetFirstChild<A.PresetTextWarp>();
        if (prstTxWarp?.Preset?.HasValue == true)
        {
            transform = ParseTextWarpPreset(prstTxWarp.Preset.Value);
            warpAdjust = ParseTextWarpAdjust(prstTxWarp);
        }

        // An arched warp lays its path in the text rect, so the insets set the arch's width.
        var insets = ReadTextInsets(bodyPr);

        // How the text sits inside the box — its first paragraph's resolved w:jc. An arched warp lays the
        // text along its path by it.
        var firstTextParagraph = txbxContent.Descendants<Paragraph>().FirstOrDefault();
        var textAlignment = ParseParagraphProperties(
            firstTextParagraph?.ParagraphProperties,
            mainPart,
            firstTextParagraph?.ParagraphProperties?.ParagraphStyleId?.Val?.Value).Alignment;

        // Check for effects in the shape style
        var spPr = wsp.GetFirstChild<WPS.ShapeProperties>();
        if (spPr != null)
        {
            // The shape's a:ln strokes the glyphs, and its fill colours them.
            var outline = spPr.GetFirstChild<A.Outline>();
            if (outline != null)
            {
                var solidFill = outline.GetFirstChild<A.SolidFill>();
                if (solidFill != null)
                {
                    var rgbColor = solidFill.GetFirstChild<A.RgbColorModelHex>();
                    if (rgbColor?.Val?.HasValue == true)
                    {
                        outlineColor = ShapeParser.ApplyLiteralColorTransforms(rgbColor.Val.Value!, rgbColor);
                    }

                    var schemeColor = solidFill.GetFirstChild<A.SchemeColor>();
                    if (schemeColor != null)
                    {
                        // Map common scheme colors
                        outlineColor = ThemeParser.MapSchemeColor(schemeColor.Val?.Value);
                    }
                }

                if (outline.Width?.HasValue == true)
                {
                    outlineWidth = outline.Width.Value / OoxmlUnits.EmusPerPoint;
                }
            }

            var shapeSolidFill = spPr.GetFirstChild<A.SolidFill>();
            if (shapeSolidFill != null &&
                fillColor == null)
            {
                var rgbColor = shapeSolidFill.GetFirstChild<A.RgbColorModelHex>();
                if (rgbColor?.Val?.HasValue == true)
                {
                    fillColor = ShapeParser.ApplyLiteralColorTransforms(rgbColor.Val.Value!, rgbColor);
                }
            }

            var effectList = spPr.GetFirstChild<A.EffectList>();
            if (effectList != null)
            {
                hasShadow = effectList.GetFirstChild<A.OuterShadow>() != null ||
                            effectList.GetFirstChild<A.InnerShadow>() != null;
                hasReflection = effectList.GetFirstChild<A.Reflection>() != null;
                hasGlow = effectList.GetFirstChild<A.Glow>() != null;
            }
        }

        // For anchored WordArt, return a floating element with position info
        if (isAnchored &&
            anchor != null)
        {
            var positioning = anchor.ParsePositioning(page: anchorAlignmentPage);

            return new FloatingWordArtElement
            {
                Text = wordArtText,
                FieldParagraph = fieldParagraph,
                WidthPoints = widthPoints,
                HeightPoints = heightPoints,
                RelativeHeight = positioning.RelativeHeight,
                LayoutInCell = positioning.LayoutInCell,
                HorizontalPositionPoints = positioning.HorizontalPositionPoints,
                VerticalPositionPoints = positioning.VerticalPositionPoints,
                HorizontalAnchor = positioning.HorizontalAnchor,
                VerticalAnchor = positioning.VerticalAnchor,
                HorizontalPositionPercent = positioning.HorizontalPositionPercent,
                VerticalPositionPercent = positioning.VerticalPositionPercent,
                VerticalStrip = positioning.VerticalStrip,
                BehindText = positioning.BehindText,
                FontFamily = fontFamily,
                FontSizePoints = fontSize,
                Bold = bold,
                Italic = italic,
                FillColorHex = fillColor,
                OutlineColorHex = outlineColor,
                OutlineWidthPoints = outlineWidth,
                HasShadow = hasShadow,
                HasReflection = hasReflection,
                HasGlow = hasGlow,
                Transform = transform,
                WarpAdjust = warpAdjust,
                Insets = insets,
                TextAlignment = textAlignment
            };
        }

        // For inline WordArt, return a regular element
        return new WordArtElement
        {
            Text = wordArtText,
            FieldParagraph = fieldParagraph,
            WidthPoints = widthPoints,
            HeightPoints = heightPoints,
            FontFamily = fontFamily,
            FontSizePoints = fontSize,
            Bold = bold,
            Italic = italic,
            FillColorHex = fillColor,
            OutlineColorHex = outlineColor,
            OutlineWidthPoints = outlineWidth,
            Alignment = alignment,
            SpacingBeforePoints = spacingBefore,
            SpacingAfterPoints = spacingAfter,
            HostParagraph = hostParagraph,
            EffectExtent = ReadEffectExtent(drawing),
            HasShadow = hasShadow,
            HasReflection = hasReflection,
            HasGlow = hasGlow,
            Transform = transform,
            WarpAdjust = warpAdjust,
            Insets = insets,
            TextAlignment = textAlignment
        };
    }

    /// <summary>
    /// The warp a <c>prstTxWarp</c> preset names. A preset with no entry (the rings, the button, the
    /// multi-line deflate-inflates) is drawn unwarped.
    /// </summary>
    static readonly Dictionary<A.TextShapeValues, WordArtTransform> textWarpPresets = new()
    {
        [A.TextShapeValues.TextArchUp] = WordArtTransform.ArchUp,
        [A.TextShapeValues.TextArchUpPour] = WordArtTransform.ArchUp,
        [A.TextShapeValues.TextArchDown] = WordArtTransform.ArchDown,
        [A.TextShapeValues.TextArchDownPour] = WordArtTransform.ArchDown,
        [A.TextShapeValues.TextCircle] = WordArtTransform.Circle,
        [A.TextShapeValues.TextCirclePour] = WordArtTransform.Circle,
        [A.TextShapeValues.TextPlain] = WordArtTransform.Plain,
        [A.TextShapeValues.TextStop] = WordArtTransform.Stop,
        [A.TextShapeValues.TextTriangle] = WordArtTransform.Triangle,
        [A.TextShapeValues.TextTriangleInverted] = WordArtTransform.TriangleInverted,
        [A.TextShapeValues.TextChevron] = WordArtTransform.ChevronUp,
        [A.TextShapeValues.TextChevronInverted] = WordArtTransform.ChevronDown,
        [A.TextShapeValues.TextWave1] = WordArtTransform.Wave,
        [A.TextShapeValues.TextWave2] = WordArtTransform.WaveInverted,
        [A.TextShapeValues.TextDoubleWave1] = WordArtTransform.DoubleWave,
        [A.TextShapeValues.TextWave4] = WordArtTransform.DoubleWaveInverted,
        [A.TextShapeValues.TextInflate] = WordArtTransform.Inflate,
        [A.TextShapeValues.TextDeflate] = WordArtTransform.Deflate,
        [A.TextShapeValues.TextInflateTop] = WordArtTransform.InflateTop,
        [A.TextShapeValues.TextInflateBottom] = WordArtTransform.InflateBottom,
        [A.TextShapeValues.TextDeflateTop] = WordArtTransform.DeflateTop,
        [A.TextShapeValues.TextDeflateBottom] = WordArtTransform.DeflateBottom,
        [A.TextShapeValues.TextCanUp] = WordArtTransform.CanUp,
        [A.TextShapeValues.TextCanDown] = WordArtTransform.CanDown,
        [A.TextShapeValues.TextFadeRight] = WordArtTransform.FadeRight,
        [A.TextShapeValues.TextFadeLeft] = WordArtTransform.FadeLeft,
        [A.TextShapeValues.TextFadeUp] = WordArtTransform.FadeUp,
        [A.TextShapeValues.TextFadeDown] = WordArtTransform.FadeDown,
        [A.TextShapeValues.TextSlantUp] = WordArtTransform.SlantUp,
        [A.TextShapeValues.TextSlantDown] = WordArtTransform.SlantDown,
        [A.TextShapeValues.TextCurveUp] = WordArtTransform.CurveUp,
        [A.TextShapeValues.TextCurveDown] = WordArtTransform.CurveDown,
        [A.TextShapeValues.TextCascadeUp] = WordArtTransform.CascadeUp,
        [A.TextShapeValues.TextCascadeDown] = WordArtTransform.CascadeDown
    };

    /// <summary>
    /// The text rect's insets from <c>wps:bodyPr</c>, each falling back to DrawingML's default where it is
    /// not declared.
    /// </summary>
    static WordArtInsets ReadTextInsets(WPS.TextBodyProperties? bodyPr)
    {
        var insets = WordArtInsets.Default;
        if (bodyPr == null)
        {
            return insets;
        }

        static double Inset(Int32Value? emu, double fallback)
        {
            if (emu?.HasValue == true)
            {
                return emu.Value / OoxmlUnits.EmusPerPoint;
            }

            return fallback;
        }

        return new(
            Inset(bodyPr.LeftInset, insets.Left),
            Inset(bodyPr.TopInset, insets.Top),
            Inset(bodyPr.RightInset, insets.Right),
            Inset(bodyPr.BottomInset, insets.Bottom));
    }

    static WordArtTransform ParseTextWarpPreset(A.TextShapeValues preset) =>
        textWarpPresets.GetValueOrDefault(preset, WordArtTransform.None);

    // Whether a box's text is drawn warped. One whose preset has no warp here is set as plain text.
    static bool IsWarped(WPS.TextBodyProperties? bodyPr) =>
        bodyPr?.GetFirstChild<A.PresetTextWarp>()?.Preset?.Value is { } preset &&
        ParseTextWarpPreset(preset) != WordArtTransform.None;

    /// <summary>
    /// A warp's first adjust value as a fraction — <c>a:avLst/a:gd</c> named <c>adj</c> or <c>adj1</c>, whose
    /// formula is <c>val N</c> in hundred-thousandths — or null when the preset's default stands.
    /// </summary>
    static double? ParseTextWarpAdjust(A.PresetTextWarp warp)
    {
        var guide = warp.GetFirstChild<A.AdjustValueList>()?
            .Elements<A.ShapeGuide>()
            .FirstOrDefault(_ => _.Name?.Value is "adj" or "adj1");
        var formula = guide?.Formula?.Value;
        if (formula == null ||
            !formula.StartsWith("val ", StringComparison.Ordinal) ||
            !double.TryParse(formula.AsSpan(4), NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
        {
            return null;
        }

        return value / 100000.0;
    }
}
