using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Converts a slide's <c>a:tbl</c> into the shared table model.
///
/// The grid maps over almost directly — <c>a:gridCol/@w</c> and <c>a:tr/@h</c> are EMU where the
/// model wants points, and merges are the same two concepts under different names. The work is in
/// the formatting, which a slide table barely declares: the deck picks a table style and the cells
/// inherit fills, borders and text colour from it (see <see cref="TableStyleResolver"/>), with a
/// cell's own <c>a:tcPr</c> overriding what the style supplies.
/// </summary>
/// <remarks>
/// What PowerPoint 16 runs a fill over (probed 2026-12-24): a cell's gradient, pattern or picture, its own or
/// its style's, over the cell with all it is merged over, to the grid lines and as tall as its text makes it;
/// and the table's own (<c>a:tblPr</c>), which is laid in place of its style's background, over the whole of
/// the table, behind the cells that have none. The tiles of a cell's picture are laid from the table's corner,
/// so that they run on from cell to cell.
/// </remarks>
sealed class SlideTableParser(
    ThemeColors? themeColors,
    DrawingTextParser textParser,
    TableStyleResolver style,
    OpenXmlPart? hostPart,
    Func<OpenXmlPart, byte[]> partBytes)
{
    /// <summary>PowerPoint's default cell insets (ECMA-376 §21.1.3.17): 0.1" sides, 0.05" ends.</summary>
    const double defaultSideMarginEmu = 91440;

    const double defaultEndMarginEmu = 45720;

    public TableElement? Parse(A.Table table)
    {
        var rows = table.Elements<A.TableRow>().ToArray();
        if (rows.Length == 0)
        {
            return null;
        }

        var properties = table.TableProperties;

        var columnWidths = table.TableGrid?.Elements<A.GridColumn>()
            .Select(_ => (_.Width?.Value ?? 0) / OoxmlUnits.EmusPerPoint)
            .ToArray() ?? [];

        var parsedRows = new List<TableRow>(rows.Length);
        var merges = new Dictionary<int, A.TableCell>();
        for (var rowIndex = 0; rowIndex < rows.Length; rowIndex++)
        {
            parsedRows.Add(ParseRow(rows[rowIndex], properties, rowIndex, rows.Length, columnWidths, merges));
        }

        var ground = OwnFill(properties) ?? (style.Background, null);
        return new()
        {
            Rows = parsedRows,
            Properties = new()
            {
                Fill = ground.Picture ?? Shape(ground.Fill),
                GridColumnWidths = columnWidths.Length > 0 ? columnWidths : null,
                // The grid is authoritative and every cell declares its own borders, so the table
                // contributes no default border of its own.
                IsAutoFit = false,
                IsSlideTable = true
            }
        };
    }

    /// <summary>
    /// A row writes an <c>a:tc</c> for every grid column, so a cell's place among them is its column, and
    /// the cells a <c>gridSpan</c> reaches over are left out: they hold nothing, and the model's cells
    /// stand one after another. PowerPoint drops them by their place, whether or not they say
    /// <c>hMerge</c> (probed 2026-12-24). <paramref name="merges"/> holds the first cell of the vertical
    /// merge open in each column.
    /// </summary>
    TableRow ParseRow(
        A.TableRow row,
        A.TableProperties? properties,
        int rowIndex,
        int rowCount,
        double[] columnWidths,
        Dictionary<int, A.TableCell> merges)
    {
        var cells = row.Elements<A.TableCell>().ToArray();
        var parsed = new List<TableCell>(cells.Length);
        var columnCount = Math.Max(columnWidths.Length, cells.Length);

        var span = 1;
        for (var columnIndex = 0; columnIndex < cells.Length; columnIndex += span)
        {
            var cell = cells[columnIndex];
            span = Math.Clamp(cell.GridSpan?.Value ?? 1, 1, columnCount - columnIndex);
            if (cell.VerticalMerge?.Value != true)
            {
                merges[columnIndex] = cell;
            }

            parsed.Add(ParseCell(
                cell,
                merges.GetValueOrDefault(columnIndex),
                style.Resolve(properties, rowIndex, rowCount, columnIndex, columnCount, span),
                columnIndex < columnWidths.Length ? columnWidths.Skip(columnIndex).Take(span).Sum() : null,
                span));
        }

        // a:tr/@h is the whole row, where the model's height leaves the margins out: PowerPoint stands
        // rows of 26pt 26pt apart (probed 2026-12-24)
        var margins = parsed.Max(_ => _.Properties.Padding!.Top) + parsed.Max(_ => _.Properties.Padding!.Bottom);

        return new()
        {
            Cells = parsed,
            // It is a MINIMUM too — a row grows to fit its text — so it is never pinned exact, which
            // would clip.
            HeightPoints = Math.Max(0, (row.Height?.Value ?? 0) / OoxmlUnits.EmusPerPoint - margins),
            IsExactHeight = false
        };
    }

    TableCell ParseCell(A.TableCell cell, A.TableCell? mergeStart, TableStyleCell styled, double? widthPoints, int span)
    {
        var properties = cell.TableCellProperties;

        // The cell's own fill wins over the style's; a:noFill means transparent, not "inherit".
        var (fill, picture) = OwnFill(properties) ?? (styled.Fill, null);

        var content = cell.TextBody is { } body
            ? textParser.Parse(body, new([body.ListStyle, TextStyle(styled)]), host: hostPart)
            : [];

        return new()
        {
            Content = content,
            Properties = new()
            {
                WidthPoints = widthPoints,
                BackgroundColorHex = fill.ColorHex?.WithOpacity(fill.Alpha),
                Fill = picture ?? (fill.ColorHex == null ? Shape(fill) : null),
                Padding = new(
                    (properties?.TopMargin?.Value ?? defaultEndMarginEmu) / OoxmlUnits.EmusPerPoint,
                    (properties?.RightMargin?.Value ?? defaultSideMarginEmu) / OoxmlUnits.EmusPerPoint,
                    (properties?.BottomMargin?.Value ?? defaultEndMarginEmu) / OoxmlUnits.EmusPerPoint,
                    (properties?.LeftMargin?.Value ?? defaultSideMarginEmu) / OoxmlUnits.EmusPerPoint),
                Borders = cell.VerticalMerge?.Value == true
                    ? MergedBorders(mergeStart?.TableCellProperties, styled)
                    : ResolveBorders(properties, styled),
                GridSpan = span,
                VerticalMerge = cell.VerticalMerge?.Value == true
                    ? VerticalMergeType.Continue
                    : cell.RowSpan?.Value > 1
                        ? VerticalMergeType.Restart
                        : VerticalMergeType.None,
                VerticalAlignment = MapAnchor(properties?.Anchor?.Value)
            }
        };
    }

    // What an element says of its own that fills it, null where it says nothing: a picture is a shape already
    (ShapeFill Fill, FloatingShapeElement? Picture)? OwnFill(OpenXmlElement? properties)
    {
        if (properties == null)
        {
            return null;
        }

        foreach (var child in properties.ChildElements)
        {
            switch (child)
            {
                case A.NoFill:
                    return (ShapeFill.None, null);
                case A.SolidFill solid:
                    return (new(ShapeParser.ExtractSolidFillColor(solid, themeColors), ShapeParser.ExtractSolidFillAlpha(solid)), null);
                case A.GradientFill gradient:
                    return (new(null, Gradient: ShapeParser.ExtractGradientFill(gradient, themeColors)), null);
                case A.PatternFill pattern:
                    return (new(null, Pattern: ShapeParser.ExtractPatternFill(pattern, themeColors)), null);
                case A.BlipFill picture:
                    return (ShapeFill.None, Picture(picture));
            }
        }

        return null;
    }

    FloatingShapeElement? Picture(A.BlipFill picture)
    {
        if (hostPart == null)
        {
            return null;
        }

        var (data, contentType) = ShapeParser.ExtractBlipFillImage(picture, hostPart, partBytes);
        if (data is not {Length: > 0})
        {
            return null;
        }

        return new()
        {
            WidthPoints = 0,
            HeightPoints = 0,
            BehindText = true,
            ImageData = data,
            ImageContentType = contentType,
            ImageOpacity = BlipReader.ReadBlipOpacity(picture.Blip),
            ImageRecolor = BlipReader.ReadRecolor(picture.Blip, themeColors),
            ImageCrop = BlipReader.ReadCrop(picture),
            ImageTile = BlipReader.ReadTile(picture, data)
        };
    }

    static FloatingShapeElement? Shape(ShapeFill fill)
    {
        if (fill.IsNone)
        {
            return null;
        }

        return new()
        {
            WidthPoints = 0,
            HeightPoints = 0,
            BehindText = true,
            FillColorHex = fill.ColorHex,
            FillAlpha = fill.Alpha,
            Gradient = fill.Gradient,
            Pattern = fill.Pattern
        };
    }

    CellBorders ResolveBorders(A.TableCellProperties? properties, TableStyleCell styled) =>
        new()
        {
            Left = Edge(properties?.GetFirstChild<A.LeftBorderLineProperties>()) ?? styled.Left ?? BorderEdge.None,
            Right = Edge(properties?.GetFirstChild<A.RightBorderLineProperties>()) ?? styled.Right ?? BorderEdge.None,
            Top = Edge(properties?.GetFirstChild<A.TopBorderLineProperties>()) ?? styled.Top ?? BorderEdge.None,
            Bottom = Edge(properties?.GetFirstChild<A.BottomBorderLineProperties>()) ?? styled.Bottom ?? BorderEdge.None
        };

    // The rest of a vertical merge: its foot is the one its first cell declares, whatever the cells it
    // covers say of theirs (probed 2026-12-24).
    CellBorders MergedBorders(A.TableCellProperties? start, TableStyleCell styled) =>
        new()
        {
            Left = styled.Left ?? BorderEdge.None,
            Right = styled.Right ?? BorderEdge.None,
            Top = BorderEdge.None,
            Bottom = Edge(start?.GetFirstChild<A.BottomBorderLineProperties>()) ?? styled.Bottom ?? BorderEdge.None
        };

    BorderEdge? Edge(OpenXmlElement? line)
    {
        if (line == null)
        {
            return null;
        }

        if (line.GetFirstChild<A.NoFill>() != null)
        {
            return BorderEdge.None;
        }

        var solid = line.GetFirstChild<A.SolidFill>();
        if (solid == null)
        {
            return null;
        }

        var width = line.GetAttributes().FirstOrDefault(_ => _.LocalName == "w").Value;
        return new()
        {
            IsVisible = true,
            WidthPoints = (long.TryParse(width, out var emu) ? emu : 12700) / 12700.0,
            ColorHex = ShapeParser.ExtractSolidFillColor(solid, themeColors) ?? "000000"
        };
    }

    // The table style's text treatment as a list style, which ranks under the cell's own and its runs': a
    // run that says b="0" is not bold in a header that is.
    static A.ListStyle? TextStyle(TableStyleCell styled)
    {
        if (styled.ColorHex == null &&
            !styled.Bold)
        {
            return null;
        }

        var properties = new A.DefaultRunProperties();
        if (styled.Bold)
        {
            properties.Bold = true;
        }

        if (styled.ColorHex != null)
        {
            properties.Append(new A.SolidFill(new A.RgbColorModelHex {Val = styled.ColorHex}));
        }

        return new(
            new A.Level1ParagraphProperties(Copy()),
            new A.Level2ParagraphProperties(Copy()),
            new A.Level3ParagraphProperties(Copy()),
            new A.Level4ParagraphProperties(Copy()),
            new A.Level5ParagraphProperties(Copy()),
            new A.Level6ParagraphProperties(Copy()),
            new A.Level7ParagraphProperties(Copy()),
            new A.Level8ParagraphProperties(Copy()),
            new A.Level9ParagraphProperties(Copy()));

        OpenXmlElement Copy() => properties.CloneNode(true);
    }

    static CellVerticalAlignment MapAnchor(A.TextAnchoringTypeValues? anchor)
    {
        if (anchor == A.TextAnchoringTypeValues.Center)
        {
            return CellVerticalAlignment.Center;
        }

        if (anchor == A.TextAnchoringTypeValues.Bottom)
        {
            return CellVerticalAlignment.Bottom;
        }

        return CellVerticalAlignment.Top;
    }
}
