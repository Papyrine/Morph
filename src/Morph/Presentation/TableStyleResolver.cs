using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Resolves a DrawingML table style (<c>a:tblStyle</c>, one of PowerPoint's own or one the deck defines)
/// for one cell.
///
/// A slide table carries very little direct formatting: the deck's designer picks a table style and
/// the cells inherit fills, borders and text colour from it. The style is a set of overlapping parts
/// — <c>a:wholeTbl</c> under everything, then banding, then the edge rows and columns and the corners
/// where they meet — and a cell takes the LAST part that declares each property, which is what the ordering in
/// <see cref="PartsFor"/> encodes.
///
/// Which parts are live is governed by <c>a:tblPr</c>: a table only gets first-row treatment if it
/// asked for it with <c>firstRow="1"</c>, and banding only with <c>bandRow="1"</c>.
/// </summary>
sealed class TableStyleResolver
{
    readonly OpenXmlElement style;
    readonly ThemeColors? themeColors;
    readonly ThemeFillStyles fillStyles;

    TableStyleResolver(OpenXmlElement style, ThemeColors? themeColors, ThemeFillStyles fillStyles)
    {
        this.style = style;
        this.themeColors = themeColors;
        this.fillStyles = fillStyles;
        Background = Fill(Part("tblBg")).Fill;
    }

    /// <summary>
    /// What the style lays behind the whole table (<c>a:tblBg</c>), as only the Themed ones of PowerPoint's own
    /// do.
    /// </summary>
    public ShapeFill Background { get; }

    /// <summary>
    /// The style a table names: PowerPoint's own of that id, which it goes by even where the deck
    /// defines the id differently, or else the deck's. A table that names none, or one that is in
    /// neither, is drawn with a plain grid (<see cref="BuiltInTableStyles.TableGrid"/>), and not with the
    /// style of <c>a:tblStyleLst/@def</c>, which is what PowerPoint gives a table newly inserted. Probed
    /// in PowerPoint 16 (2026-12-24).
    /// </summary>
    public static TableStyleResolver For(A.Table table, TableStylesPart? stylesPart, ThemeColors? themeColors, ThemeFillStyles fillStyles)
    {
        var wanted = table.TableProperties?.GetFirstChild<A.TableStyleId>()?.Text;
        var style = BuiltInTableStyles.Find(wanted) ??
                    stylesPart?.RootElement?.Elements()
                        .Where(_ => _.LocalName == "tblStyle")
                        .FirstOrDefault(_ => string.Equals(
                            _.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == "styleId").Value,
                            wanted,
                            StringComparison.OrdinalIgnoreCase)) ??
                    BuiltInTableStyles.Find(BuiltInTableStyles.TableGrid)!;

        return new(style, themeColors, fillStyles);
    }

    /// <summary>
    /// The style parts that apply to a cell, least specific first, so a later part overrides an
    /// earlier one. Banding alternates in ONE-based row terms: the first body row is band 1.
    /// </summary>
    IEnumerable<OpenXmlElement> PartsFor(A.TableProperties? properties, int rowIndex, int rowCount, int columnIndex, int columnCount)
    {
        if (Part("wholeTbl") is { } whole)
        {
            yield return whole;
        }

        var firstRow = properties?.FirstRow?.Value == true;
        var lastRow = properties?.LastRow?.Value == true;
        var firstColumn = properties?.FirstColumn?.Value == true;
        var lastColumn = properties?.LastColumn?.Value == true;

        if (properties?.BandRow?.Value == true)
        {
            // Banding counts body rows only, so a header row shifts the stripes by one.
            var bodyIndex = rowIndex - (firstRow ? 1 : 0);
            if (bodyIndex >= 0)
            {
                var band = bodyIndex % 2 == 0 ? "band1H" : "band2H";
                if (Part(band) is { } banded)
                {
                    yield return banded;
                }
            }
        }

        if (properties?.BandColumn?.Value == true)
        {
            var bodyColumn = columnIndex - (firstColumn ? 1 : 0);
            if (bodyColumn >= 0 &&
                Part(bodyColumn % 2 == 0 ? "band1V" : "band2V") is { } bandedColumn)
            {
                yield return bandedColumn;
            }
        }

        if (firstColumn &&
            columnIndex == 0 &&
            Part("firstCol") is { } first)
        {
            yield return first;
        }

        if (lastColumn &&
            columnIndex == columnCount - 1 &&
            Part("lastCol") is { } last)
        {
            yield return last;
        }

        // The edge ROWS come last: a header row's fill wins over a first-column fill where they meet,
        // and a corner's own part over both.
        if (lastRow &&
            rowIndex == rowCount - 1)
        {
            if (Part("lastRow") is { } bottom)
            {
                yield return bottom;
            }

            if (Corner("swCell", "seCell") is { } bottomCorner)
            {
                yield return bottomCorner;
            }
        }

        if (firstRow &&
            rowIndex == 0)
        {
            if (Part("firstRow") is { } top)
            {
                yield return top;
            }

            if (Corner("nwCell", "neCell") is { } topCorner)
            {
                yield return topCorner;
            }
        }

        yield break;

        OpenXmlElement? Corner(string west, string east)
        {
            if (firstColumn &&
                columnIndex == 0)
            {
                return Part(west);
            }

            if (lastColumn &&
                columnIndex == columnCount - 1)
            {
                return Part(east);
            }

            return null;
        }
    }

    /// <summary>
    /// The cell's resolved fill, borders and text treatment from the style alone. A cell spanning
    /// columns takes its first column's, and the right edge of its last.
    /// </summary>
    public TableStyleCell Resolve(A.TableProperties? properties, int rowIndex, int rowCount, int columnIndex, int columnCount, int columnSpan = 1)
    {
        var result = new TableStyleCell();

        foreach (var part in PartsFor(properties, rowIndex, rowCount, columnIndex, columnCount))
        {
            var cellStyle = part.Elements().FirstOrDefault(_ => _.LocalName == "tcStyle");
            if (Fill(cellStyle) is (true, var fill))
            {
                result = result with
                {
                    Fill = fill
                };
            }

            var borders = cellStyle?.Elements().FirstOrDefault(_ => _.LocalName == "tcBdr");
            if (borders != null)
            {
                // A part's left/right/top/bottom are the edges of the REGION it covers, and its
                // insideV/insideH the rules within it: wholeTbl's top is the table's top edge only.
                // Read as every cell's own edges, Light Style 1's top and bottom rules drew between
                // every pair of rows, where PowerPoint draws them only around the table and under
                // the header (Basic.pptx's metrics tables).
                var region = Region(part.LocalName, rowIndex, rowCount, columnIndex, columnCount);
                result = result with
                {
                    Left = Edge(borders, columnIndex == region.FirstColumn ? "left" : "insideV") ?? result.Left,
                    Right = Edge(borders, columnIndex + columnSpan - 1 >= region.LastColumn ? "right" : "insideV") ?? result.Right,
                    Top = Edge(borders, rowIndex == region.FirstRow ? "top" : "insideH") ?? result.Top,
                    Bottom = Edge(borders, rowIndex == region.LastRow ? "bottom" : "insideH") ?? result.Bottom
                };
            }

            var textStyle = part.Elements().FirstOrDefault(_ => _.LocalName == "tcTxStyle");
            if (textStyle != null)
            {
                if (ShapeParser.ExtractSolidFillColor(textStyle, themeColors) is { } color)
                {
                    result = result with
                    {
                        ColorHex = color
                    };
                }

                // b/i are tri-state here ("on"/"off"/"def"); only an explicit "on" forces the weight.
                var bold = textStyle.GetAttributes().FirstOrDefault(_ => _.LocalName == "b").Value;
                if (bold is "on" or "1")
                {
                    result = result with
                    {
                        Bold = true
                    };
                }
            }
        }

        return result;
    }

    // Whether a part says what fills its cells, or the table's background what fills that, and the fill, which
    // is none for none at all. It keeps its opacity for the painters to lay over what is behind the table: the
    // Light styles band their rows in their accent at 20%, and memo's table stands on a panel of its own over
    // the slide's background.
    (bool Declared, ShapeFill Fill) Fill(OpenXmlElement? parent)
    {
        if (parent?.GetFirstChild<A.FillReference>() is { } reference)
        {
            return (true, fillStyles.Resolve(reference, reference.Index?.Value));
        }

        var fill = parent?.Elements().FirstOrDefault(_ => _.LocalName == "fill");
        if (fill?.GetFirstChild<A.NoFill>() != null)
        {
            return (true, ShapeFill.None);
        }

        if (fill?.GetFirstChild<A.SolidFill>() is { } solid &&
            ShapeParser.ExtractSolidFillColor(solid, themeColors) is { } background)
        {
            return (true, new(background, ShapeParser.ExtractSolidFillAlpha(solid)));
        }

        if (fill?.GetFirstChild<A.GradientFill>() is { } gradient &&
            ShapeParser.ExtractGradientFill(gradient, themeColors) is { } blend)
        {
            return (true, new(null, Gradient: blend));
        }

        if (fill?.GetFirstChild<A.PatternFill>() is { } pattern)
        {
            return (true, new(null, Pattern: ShapeParser.ExtractPatternFill(pattern, themeColors)));
        }

        return (false, ShapeFill.None);
    }

    OpenXmlElement? Part(string name) =>
        style.Elements().FirstOrDefault(_ => _.LocalName == name);

    /// <summary>
    /// The rows and columns a style part covers, for the cell at (<paramref name="rowIndex"/>,
    /// <paramref name="columnIndex"/>): a row part (the header, the total row, a row band) spans its
    /// one row across the table, a column part its one column down it, and wholeTbl everything.
    /// </summary>
    static (int FirstRow, int LastRow, int FirstColumn, int LastColumn) Region(string part, int rowIndex, int rowCount, int columnIndex, int columnCount) =>
        part switch
        {
            "firstRow" or "lastRow" or "band1H" or "band2H" => (rowIndex, rowIndex, 0, columnCount - 1),
            "firstCol" or "lastCol" or "band1V" or "band2V" => (0, rowCount - 1, columnIndex, columnIndex),
            "nwCell" or "neCell" or "swCell" or "seCell" => (rowIndex, rowIndex, columnIndex, columnIndex),
            _ => (0, rowCount - 1, 0, columnCount - 1)
        };

    BorderEdge? Edge(OpenXmlElement borders, string name)
    {
        var edge = borders.Elements().FirstOrDefault(_ => _.LocalName == name);
        if (edge?.GetFirstChild<A.LineReference>() is { } reference)
        {
            // One of the theme's lines, 0 being no line at all
            var index = (int) (reference.Index?.Value ?? 0);
            var widths = (themeColors ?? new()).LineStyleWidthsEmu;
            return index > 0 &&
                   index < widths.Count &&
                   ShapeParser.ExtractSolidFillColor(reference, themeColors) is { } color
                ? new()
                {
                    IsVisible = true,
                    WidthPoints = widths[index].EmuToPoints(),
                    ColorHex = color
                }
                : BorderEdge.None;
        }

        var outline = edge?.GetFirstChild<A.Outline>();
        if (outline == null)
        {
            return null;
        }

        // An explicit a:noFill on the line is the style switching a border OFF, which has to be
        // recorded rather than skipped — it is how a banded style suppresses inner rules.
        if (outline.GetFirstChild<A.NoFill>() != null)
        {
            return BorderEdge.None;
        }

        var solid = outline.GetFirstChild<A.SolidFill>();
        if (solid == null)
        {
            return null;
        }

        // The width is both lines' of a double one and the gap's between them, where the model's is each
        // line's
        var isDouble = outline.CompoundLineType?.Value == A.CompoundLineValues.Double;
        return new()
        {
            IsVisible = true,
            WidthPoints = (outline.Width?.Value ?? 12700) / OoxmlUnits.EmusPerPoint / (isDouble ? 3 : 1),
            ColorHex = ShapeParser.ExtractSolidFillColor(solid, themeColors) ?? "000000",
            Style = isDouble ? BorderLineStyle.Double : BorderLineStyle.Single
        };
    }
}

/// <summary>What a table style contributes to one cell, before its own <c>a:tcPr</c> overrides it.</summary>
readonly record struct TableStyleCell
{
    public ShapeFill Fill { get; init; }
    public string? ColorHex { get; init; }
    public bool Bold { get; init; }
    public BorderEdge? Left { get; init; }
    public BorderEdge? Right { get; init; }
    public BorderEdge? Top { get; init; }
    public BorderEdge? Bottom { get; init; }
}
