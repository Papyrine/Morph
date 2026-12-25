using S = DocumentFormat.OpenXml.Spreadsheet;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;

/// <summary>
/// Parses an XLSX package into the shared <see cref="ParsedDocument"/> model.
///
/// A sheet becomes a <see cref="TableElement"/> in the ordinary flow, which is what makes the rest
/// come free: the fragmenter already breaks a long table across pages and already repeats header
/// rows, and Excel's print titles are exactly that. Sheets are separated by section breaks so each
/// can carry its own paper size and orientation.
///
/// Width is handled by SCALING rather than by splitting into left/right page strips. That is not a
/// shortcut around horizontal pagination so much as what the corpus asks for: 71 of its 77 sheets
/// set <c>fitToPage</c>, so Excel itself shrinks them to the page rather than splitting. Sheets that
/// are wide and do NOT ask to be fitted are scaled too, which under-sizes them instead of paginating
/// sideways.
///
/// That is one of the two deliberate divergences from Excel. The other is orientation: a sheet
/// stating none is laid out landscape rather than deferring to a printer's portrait — see
/// <see cref="PageSettingsFor"/>.
///
/// None of that applies under <see cref="SheetPagination.OnePagePerSheet"/>, where a sheet is not
/// printed but drawn: see <see cref="WholeSheetPage"/>.
/// </summary>
sealed class SpreadsheetParser(
    string defaultFont,
    string? fontDirectory = null,
    Func<string, string?>? fontFallback = null,
    bool? useLetterPageSize = null,
    bool onePagePerSheet = false,
    CultureInfo? culture = null,
    DateTime? printTime = null,
    Cancel cancel = default)
{
    const double pointsPerInch = 72.0;

    /// <summary>
    /// What is left around a sheet drawn whole, in points. A border on an outside edge of the grid
    /// is drawn half to either side of that edge, so with nothing around the grid the outer half of
    /// it falls off the image.
    /// </summary>
    const double wholeSheetMargin = 2;

    /// <summary>
    /// The room a sheet drawn whole is laid out in, in points: far more than any sheet an image can
    /// hold comes to, so that no row is ever moved to a second page. The page is cut down to what
    /// was placed on it afterwards (<see cref="PageSettings.FitHeightToContent"/>).
    /// </summary>
    const double wholeSheetRoom = 10_000_000;

    readonly Dictionary<OpenXmlPart, byte[]> partBytes = [];

    public SpreadsheetParser()
        : this(DefaultFontSettings.DefaultFont)
    {
    }

    public ParsedDocument Parse(string filePath)
    {
        using var stream = File.OpenRead(filePath);
        return Parse(stream);
    }

    public ParsedDocument Parse(Stream stream)
    {
        cancel.ThrowIfCancellationRequested();
        var normalized = StrictToTransitional.Normalize(stream);
        try
        {
            using var document = SpreadsheetDocument.Open(normalized, false);

            // A part that is missing is missed here, not in the SDK's own loop
            _ = NamedParts.Find(document);
            return ParseWorkbook(document);
        }
        finally
        {
            if (!ReferenceEquals(normalized, stream))
            {
                normalized.Dispose();
            }
        }
    }

    // Internal so tests can parse a package they hold open.
    internal ParsedDocument ParseWorkbook(SpreadsheetDocument document)
    {
        var workbookPart = document.WorkbookPart ??
                           throw new InvalidOperationException("The package has no workbook part.");

        var themeColors = ThemeParser.ExtractThemeColors(workbookPart.ThemePart);
        var themeFonts = ThemeParser.ExtractThemeFonts(workbookPart.ThemePart);
        var styles = new CellStyles(workbookPart, themeColors);

        // The column-width unit is a glyph of the workbook's body font, so the grid cannot be sized
        // without measuring it. The resolver is the layout engine's own, honouring FontDirectory AND
        // FontFallback, so the width the grid is built at comes from the same face the painter will
        // draw with. Dropping the fallback did not reach MaxDigitWidth's Calibri constant — ToDelegate
        // retries DefaultFont first — so a substituting caller measured its grid off DefaultFont while
        // the painter drew whatever the map named: 7.835 against Georgia's 9.002 at 11pt, 15% out.
        var (bodyFamily, bodySize) = styles.DefaultFont;
        using var fontResolver = LayoutFonts.CreateResolver(fontDirectory, fontFallback);
        var columnUnit = ColumnUnit.Of(
            LayoutFonts.ToDelegate(fontResolver),
            bodyFamily,
            bodySize);

        // Row heights are the body font's too: Excel prints a row through the ratio of the body
        // font's standard heights on its printer and its screen (ExcelRowHeights)
        var rowHeights = new ExcelRowHeights(bodyFamily, bodySize, LayoutFonts.ToDelegate(fontResolver));
        var builder = new SheetGridBuilder(styles, new(workbookPart), defaultFont, columnUnit, rowHeights, culture ?? CultureInfo.InvariantCulture, ExcelSerials.Read(workbookPart), LayoutFonts.ToDelegate(fontResolver), themeFonts, new(workbookPart), cancel);
        var drawings = new SheetDrawingParser(
            themeColors,
            themeFonts,
            new(themeColors, themeFonts, defaultFont),
            GetPartBytes,
            culture ?? CultureInfo.InvariantCulture);
        var definedNames = DefinedNames.For(workbookPart);

        var elements = new List<DocumentElement>();
        PageSettings? first = null;
        var headerFont = new RunProperties
        {
            FontFamily = bodyFamily,
            FontSizePoints = bodySize,
            ColorHex = styles.Resolve(0).ColorHex ?? "000000"
        };

        // Read only when a sheet's expression rule first needs a cell decided
        FormulaWorkbook? formulaBook = null;
        foreach (var sheet in VisibleSheets(workbookPart))
        {
            // Before the SDK loads the sheet's XML, which nothing stops part way
            cancel.ThrowIfCancellationRequested();
            // A dangling r:id (no relationship of that id) is a sheet with no grid, not a failed parse
            var worksheetPart = sheet.Id?.Value is { } id && workbookPart.TryGetPartById(id, out var part) ? part as WorksheetPart : null;
            var worksheet = worksheetPart?.Worksheet;
            if (worksheet == null)
            {
                if (!onePagePerSheet)
                {
                    continue;
                }

                // A tab that is not a grid: a chart sheet, a dialog sheet, a macro sheet. It prints
                // as nothing here, but drawn a sheet to an image it is still one of the sheets, and
                // leaving it out would put every image after it against the wrong one. It is drawn
                // as a sheet with nothing on it is.
                worksheet = [with(new S.SheetData())];
            }

            AssignImpliedReferences(worksheet, cancel);

            var name = sheet.Name?.Value ?? string.Empty;
            var conditional = new ConditionalFormats(worksheet, workbookPart.WorkbookStylesPart?.Stylesheet, themeColors, () =>
            {
                formulaBook ??= FormulaWorkbook.Read(workbookPart, printTime ?? DateTime.Now, culture);
                if (formulaBook.SheetIndex(name) is >= 0 and var index)
                {
                    return (formulaBook, index);
                }

                return null;
            });
            var tableStyles = new TableStyles(worksheetPart, workbookPart.WorkbookStylesPart?.Stylesheet, styles);

            PageSettings settings;
            double scale;
            List<(SheetRange Art, double ArtShift, IReadOnlyList<int> RowsAbove, TableElement Table)> pieces = [];

            // Where a print area is named, a drawing outside it is not printed
            var ofArea = false;
            if (onePagePerSheet)
            {
                // Drawn rather than printed: the whole of the sheet at its own size, whatever its
                // page setup says of paper, print area, titles and scale
                var bounds = WholeSheetRange(builder, worksheetPart, worksheet);
                scale = 1;
                if (builder.Build(worksheet, bounds, conditional, tableStyles, printing: null) is not { } table)
                {
                    continue;
                }

                settings = WholeSheetPage(table);
                pieces.Add((bounds, 0, [], table));
            }
            else
            {
                settings = PageSettingsFor(worksheet, useLetterPageSize);

                // Each range a print area names is printed on pages of its own, in the order named
                var areas = definedNames.PrintAreas(name);
                ofArea = areas.Count > 0;
                var ranges = new List<SheetRange>();
                foreach (var area in ofArea ? areas.Select(_ => (SheetRange?) _) : [null])
                {
                    if (ResolveRange(builder, worksheetPart, worksheet, area, styles, fromFirstCell: true) is {IsEmpty: false} printed)
                    {
                        ranges.Add(printed);
                    }
                }

                if (ranges.Count == 0)
                {
                    continue;
                }

                // A sheet has one zoom, so a fit is to the range that needs the smallest. That is how
                // the page setup reads, and is unprobed: Excel tells no zoom of a fit without a printer
                var titleRows = definedNames.PrintTitleRows(name);
                scale = ranges.Min(_ => ResolveScale(builder, worksheet, _, settings, definedNames.PrintTitleColumns(name), titleRows));
                settings = SheetHeaderFooter.Apply(settings, worksheet, name, headerFont, scale, culture ?? CultureInfo.InvariantCulture, printTime ?? DateTime.Now);
                foreach (var printed in ranges)
                {
                    var printing = new SheetPrinting(scale)
                    {
                        TitleRows = titleRows,
                        RowsAbove = RowsAbove(builder, worksheet, titleRows, printed, scale, settings),
                        PageStarts = ManualBreaks.Rows(worksheet, printed),
                        Centered = worksheet.GetFirstChild<S.PrintOptions>()?.HorizontalCentered?.Value == true
                    };

                    // A strip's drawings are placed against the whole print area and moved left by the
                    // columns before the strip, so one reaching in from an earlier strip shows its part
                    // there; the fragmenter clips each to its grid's columns
                    var printedGeometry = new SheetGeometry(worksheet, printed, scale, columnUnit, builder.RowHeights(worksheet, scale, printed: true));
                    foreach (var strip in Strips(builder, worksheet, worksheetPart, printed, scale, settings.ContentWidth, columnUnit))
                    {
                        if (builder.Build(worksheet, strip, conditional, tableStyles, printing) is { } table)
                        {
                            pieces.Add((printed, printedGeometry.ColumnLeft(strip.FirstColumn), printing.RowsAbove, table));
                        }
                    }
                }
            }

            foreach (var (artRange, artShift, rowsAbove, table) in pieces)
            {
                // Drawings are emitted BEFORE the table: they anchor vertically to the flow cursor, which
                // still sits at the content top until the table is placed. Their coordinates are relative
                // to the grid's top-left, which is where the table begins — including the centring slack,
                // computed the same way the table's own centre alignment computes it
                // (Fragmenter.ComputeTableX). The fragmenter then carries them down the pages with the
                // rows they stand over (Fragmenter.PlaceSheetUnderFloats).
                List<DocumentElement> art = [];
                if (worksheetPart != null)
                {
                    art = drawings.Parse(
                        worksheetPart,
                        new(worksheet, artRange, scale, columnUnit, builder.RowHeights(worksheet, scale, !onePagePerSheet), rowsAbove),
                        scale,
                        0,
                        GridLeft(table, settings) - artShift,
                        printed: !onePagePerSheet,
                        ofGrid: ofArea);
                }

                if (first == null)
                {
                    first = settings;
                }
                else
                {
                    // Every sheet after the first starts a page and adopts its own geometry — a workbook
                    // routinely mixes portrait and landscape between sheets — and so does each range of
                    // its print area and each strip of columns after a sheet's first.
                    elements.Add(new SectionBreakElement
                    {
                        BreakType = SectionBreakType.NextPage,
                        // A sheet's differentFirst is the PRINT JOB's first page, not the sheet's.
                        // Probed over COM (Excel 16, 2026-11-22): three sheets each with differentFirst
                        // printed no footer on page 1 only, sheets 2 and 3 opening on "Page 3 of 4" and
                        // "Page 4 of 4"; differentFirst on sheet 2 alone changed nothing. Only the
                        // first section, then, keeps it
                        NewSectionSettings = settings with
                        {
                            DifferentFirstPage = false
                        }
                    });
                }

                elements.AddRange(art);
                elements.Add(table);
            }
        }

        return new()
        {
            PageSettings = first ?? new(),
            Elements = elements,
            ThemeColors = themeColors,
            ThemeFonts = themeFonts,
            Compatibility = new()
            {
                DrawsAtLinearAdvances = true
            }
        };
    }

    // One buffer per image part per parse, so a logo repeated across sheets shares a single array —
    // the render-side image caches key on byte-array reference identity.
    byte[] GetPartBytes(OpenXmlPart part)
    {
        if (partBytes.TryGetValue(part, out var cached))
        {
            return cached;
        }

        using var stream = part.GetStream();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        var bytes = buffer.ToArray();
        partBytes[part] = bytes;
        return bytes;
    }

    /// <summary>
    /// Sheets in tab order, skipping hidden ones. A hidden sheet is not printed, so rendering it
    /// would add pages Excel never produces.
    /// </summary>
    static IEnumerable<S.Sheet> VisibleSheets(WorkbookPart workbookPart) =>
        workbookPart.Workbook?.Sheets?
            .Elements<S.Sheet>()
            .Where(_ => _.State?.Value == null || _.State.Value == S.SheetStateValues.Visible)
            .Where(_ => _.Id?.Value != null) ?? [];

    /// <summary>
    /// The range to render: one the sheet's print area names when it has one, clipped to the cells
    /// that actually exist, else the used range from <c>dimension</c>.
    /// </summary>
    static SheetRange? ResolveRange(SheetGridBuilder builder, WorksheetPart? worksheetPart, S.Worksheet worksheet, SheetRange? printArea, CellStyles? styles, bool fromFirstCell)
    {
        // dimension is a HINT, not a measurement: Excel writes the range it last tracked, keeping
        // columns and rows whose content has since gone, and it prints neither. Intersecting it with
        // the cells the sheet actually carries is what Excel's own used range amounts to — a cell
        // holding no value still counts, since its FORMATTING prints. Left alone, the stale tail
        // inflates NaturalWidthPoints and so shrinks the fit-to-page scale: to-do-list-for-projects
        // declares A1:K, stops at F, and came out at 63% against Excel's cached 90%.
        var declaredRange = CellReference.ParseRange(worksheet.SheetDimension?.Reference?.Value);
        var populated = UsedRange(worksheet);

        // With no print area Excel prints to the last cell that SHOWS something, as it does a
        // whole-column area's rows (below), not to the last that carries a style. Probed over COM
        // (Excel 16, A4, 2026-11-22): construction-proposal's columns I and J, whose cells carry a
        // font and an alignment and nothing else, and its lone P36, print nothing — A to H fill the
        // page with P36 there or deleted, the sheet's UsedRange A1:P41 or A1:J41. A table's cells
        // show its style's fills and edges, so its whole range counts.
        if (printArea == null &&
            ShownRange(worksheet, styles) is { } shownCells)
        {
            populated = TableRanges(worksheetPart).Aggregate(shownCells, (range, table) => range.Union(table));
        }

        var used = declaredRange is { } dr &&
                   populated is { } pr
            ? dr.Intersect(pr) is {IsEmpty: false} both ? both : populated
            // A sheet carrying no cells at all leaves dimension as the ONLY statement of extent
            : declaredRange ?? populated;
        if (used is not { } bounds)
        {
            return null;
        }

        // What a drawing stands over prints with it: back-to-school-planner's column chart reaches
        // eleven rows below the last of its table's, and a grid stopping at the table cut the chart
        // off there.
        bounds = ExtendForDrawings(builder, worksheet, worksheetPart, bounds);

        if (printArea is { } area)
        {
            // A print area of whole columns leaves its rows to Excel, and Excel prints them down to the
            // last cell that SHOWS something — a value, a formula, a fill or a border — not to the last
            // that merely carries a style. wedding-budget-template's $A:$K styles 34 empty rows under its
            // last table with fonts and number formats alone, and Excel fits only down to the table
            // (rows 1-69 at 42%, against 32% for all 103); to-do-list's $A:$M prints its filled but empty
            // task rows past the last task. Whole rows leave the columns to Excel the same way. An area
            // naming cells prints exactly those, blank or not: the invoices' $A$1:$G$37 keeps column G,
            // which holds nothing but a style.
            var openRows = area is {FirstRow: 1, LastRow: CellReference.MaxRow};
            var openColumns = area is {FirstColumn: 1, LastColumn: CellReference.MaxColumn};
            if ((openRows || openColumns) &&
                ShownRange(worksheet, styles) is { } shown)
            {
                shown = ExtendForDrawings(builder, worksheet, worksheetPart, shown);
                bounds = bounds with
                {
                    LastRow = openRows ? shown.LastRow : bounds.LastRow,
                    LastColumn = openColumns ? shown.LastColumn : bounds.LastColumn
                };
            }

            if (!openRows &&
                !openColumns)
            {
                // An area naming cells prints them, blank columns and rows included: the pink-blue
                // timesheet's $A$1:$F$51 keeps column A, which holds no cell at all, only a column
                // style; Excel's fitted grid starts there (70.5px at 96 dpi with gridlines printed,
                // _probe_fit_page, 2026-11-01), and clipped to the cells it started at column B,
                // every fill a spacer column left of where Excel's stand.
                return SheetExtent.Bounded(worksheet, area);
            }

            var clipped = area.Intersect(bounds);
            if (clipped.IsEmpty)
            {
                // A print area overlapping none of the cells is honoured as declared, since it is
                // the only statement of what to print
                return SheetExtent.Bounded(worksheet, area);
            }

            return SheetExtent.Bounded(worksheet, clipped);
        }

        if (fromFirstCell)
        {
            // With no print area Excel prints from A1, whatever the first cell is. Probed over COM
            // (Excel 16, A4, 2026-11-21): check-register with every cell of column A deleted and A
            // widened to 30 characters still fitted A in, its UsedRange starting at B; a value in D10
            // with A to C at 40 characters fitted all three; and rows 1-9 at a 60pt default height
            // with no records, cells only from row 10, shrank fit-to-one-page-tall to 68%.
            // back-to-school-planner's reference prints column A blank down the left of its banner.
            // The blank cells this adds are not in the file, so a range they would make larger than
            // SheetExtent.MaxDeclaredCells (one cell at the far corner of the grid) keeps where its
            // cells start.
            var fromA1 = bounds with
            {
                FirstRow = 1,
                FirstColumn = 1
            };
            if ((long) fromA1.RowCount * fromA1.ColumnCount <= SheetExtent.MaxDeclaredCells)
            {
                bounds = fromA1;
            }
        }

        return SheetExtent.Bounded(worksheet, ExtendForOverflow(builder, worksheet, bounds));
    }

    /// <summary>
    /// The range of a sheet drawn whole (<see cref="SheetPagination.OnePagePerSheet"/>): the cells
    /// it uses, whatever its print area says, widened to take in what is drawn on it.
    ///
    /// A sheet with nothing on it is the one cell, A1, rather than no range at all. Skipped, as an
    /// empty sheet is when printing, it would leave the images one short of the sheets, and nothing
    /// to say which sheet the image after it was of.
    /// </summary>
    static SheetRange WholeSheetRange(SheetGridBuilder builder, WorksheetPart? worksheetPart, S.Worksheet worksheet)
    {
        // The grid is built from the rows, and a sheet nobody has typed in can have no element for
        // them at all. The DOM is in memory and never saved, as for AssignImpliedReferences
        if (worksheet.GetFirstChild<S.SheetData>() == null)
        {
            worksheet.AppendChild(new S.SheetData());
        }

        var used = ResolveRange(builder, worksheetPart, worksheet, null, null, fromFirstCell: false);
        if (used is not {IsEmpty: false} bounds)
        {
            bounds = new(1, 1, 1, 1);
        }

        return SheetExtent.Bounded(worksheet, ExtendForDrawings(builder, worksheet, worksheetPart, bounds));
    }

    /// <summary>
    /// Widens a range to the cells its drawings reach. A chart beside the table it charts sits over
    /// cells that hold nothing, so the used range stops short of it, and an anchor past the end of
    /// the range is clamped to the range's edge (<see cref="SheetGeometry.ColumnLeft"/>): the chart
    /// came out with no width.
    ///
    /// Only the anchors that say where they end, which is the two-cell anchor nearly every drawing
    /// has. One that gives a size instead still ends where the range does.
    /// </summary>
    static SheetRange ExtendForDrawings(SheetGridBuilder builder, S.Worksheet worksheet, WorksheetPart? worksheetPart, SheetRange bounds)
    {
        var root = worksheetPart?.DrawingsPart?.WorksheetDrawing;
        if (root == null)
        {
            return bounds;
        }

        var rows = builder.RowHeights(worksheet, 1, printed: true);
        double ColumnWidth(int column) => builder.ColumnWidths(worksheet, new(1, column, 1, column), 1)[0];

        foreach (var anchor in root.ChildElements)
        {
            if (anchor.GetFirstChild<XDR.ToMarker>() is not { } to)
            {
                continue;
            }

            bounds = bounds with
            {
                LastColumn = Math.Max(bounds.LastColumn, Math.Min(LastCell<XDR.ColumnId, XDR.ColumnOffset>(to, ColumnWidth), CellReference.MaxColumn)),
                LastRow = Math.Max(bounds.LastRow, Math.Min(LastCell<XDR.RowId, XDR.RowOffset>(to, rows.Height), CellReference.MaxRow))
            };
        }

        return bounds;
    }

    /// <summary>
    /// The last column or row a drawing brings into the print range, counting from one, from the
    /// marker it ends at: the marker's own cell, however far into it the drawing runs — even not
    /// at all. Probed over COM (Excel 16, A4, 2026-11-21): check-register's corner art ending 0,
    /// 1, 3319, 12700 and 200000 EMU into column K fitted the sheet at 73% every time, A to K,
    /// where pulling its marker back into J gave 80%, A to J alone; a box Excel itself saved
    /// ending on column H's left edge at offset 0 printed H, 150 characters wide; and one saved
    /// ending on row 60's top edge printed row 60, exactly as one 38100 EMU into it did. Column K
    /// prints blank on check-register's reference page, the strip down its right side.
    ///
    /// An offset as long as its cell, or longer, is read as the NEXT cell's near edge at offset 0,
    /// which then prints that next cell. Probed over COM (2026-11-22): back-to-school-planner's
    /// Budget breakdown chart ends 5048250 EMU into column E, longer than E; with the spacer column
    /// F after it widened to 30 characters Excel's fit shrank to take F in, and pulling the offset
    /// back to 3000000 (inside E) or deleting the chart left F out. Excel draws the chart ending at
    /// E's right edge (<c>SheetDrawingParser.Marker</c>) and reports its bottom-right cell as the
    /// column after the marker's whenever the offset overshoots. <paramref name="extent"/> is the
    /// cell's width or height in points at 100%, from its one-based index.
    /// </summary>
    static int LastCell<TIndex, TOffset>(XDR.ToMarker to, Func<int, double> extent)
        where TIndex : OpenXmlElement
        where TOffset : OpenXmlElement
    {
        if (!int.TryParse(to.GetFirstChild<TIndex>()?.InnerText, out var index))
        {
            return 0;
        }

        var cell = index + 1;
        if (long.TryParse(to.GetFirstChild<TOffset>()?.InnerText, out var offset) &&
            offset > 0 &&
            offset / OoxmlUnits.EmusPerPoint >= extent(cell))
        {
            return cell + 1;
        }

        return cell;
    }

    /// <summary>
    /// The page of a sheet drawn whole: as wide as its grid, and as tall as the grid turns out to
    /// be once it is laid out. Nothing of a printed page is left: no paper, no margins beyond the
    /// sliver that keeps an edge border whole, no header or footer band, nothing centred.
    /// </summary>
    static PageSettings WholeSheetPage(TableElement table) =>
        new()
        {
            // A hair over the grid, so that a difference in how the two are summed cannot leave the
            // grid a rounding error wider than the page it is on
            WidthPoints = (table.Properties.GridColumnWidths?.Sum() ?? 0) + wholeSheetMargin * 2 + 0.01,
            HeightPoints = wholeSheetRoom,
            FitHeightToContent = true,
            MarginLeft = wholeSheetMargin,
            MarginRight = wholeSheetMargin,
            MarginTop = wholeSheetMargin,
            MarginBottom = wholeSheetMargin,
            HeaderDistance = 0,
            FooterDistance = 0
        };

    /// <summary>
    /// Widens a range to the columns the author shaped, when the last used column holds text that
    /// would otherwise be clipped at its edge.
    ///
    /// Word-style probe (<c>_probe_overflow</c>): a sheet whose <c>dimension</c> is column A alone,
    /// holding long unwrapped text, prints that text running across B through H and onto a SECOND
    /// page — so Excel's overflow is bounded by neither the column nor the used range, only by the
    /// next filled cell. Measured rightmost ink per row on the A4 reference: 115px for text that
    /// fits, 221px for text crossing one column, 672px plus a page-two continuation for text
    /// crossing seven, and a hard stop at the filled cell in C.
    ///
    /// The range is extended to the column the text's measured width reaches
    /// (<see cref="SheetGridBuilder.OverflowPoints"/>), short of the next filled cell in its row.
    /// It once went to the last column carrying an explicit <c>customWidth</c> whenever the last
    /// column held text with more characters than the column was wide, which widened
    /// business-plan-checklist to its spacer column E for a "Completion date" that fits: Excel
    /// prints A to D.
    /// </summary>
    static SheetRange ExtendForOverflow(SheetGridBuilder builder, S.Worksheet worksheet, SheetRange bounds)
    {
        var sheetData = worksheet.GetFirstChild<S.SheetData>();
        if (sheetData == null)
        {
            return bounds;
        }

        var merged = worksheet.Elements<S.MergeCells>()
            .SelectMany(_ => _.Elements<S.MergeCell>())
            .Select(_ => _.Reference?.Value?.Split(':')[0])
            .OfType<string>()
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var widths = new Dictionary<int, double>();

        double Width(int column)
        {
            if (!widths.TryGetValue(column, out var width))
            {
                width = builder.ColumnWidths(worksheet, new(1, column, 1, column), 1)[0];
                widths[column] = width;
            }

            return width;
        }

        var lastColumn = bounds.LastColumn;
        foreach (var row in sheetData.Elements<S.Row>())
        {
            if (row.RowIndex?.Value is { } rowIndex &&
                (rowIndex < bounds.FirstRow || rowIndex > bounds.LastRow))
            {
                continue;
            }

            var cells = row.Elements<S.Cell>()
                .Select(_ => (Cell: _, Column: CellReference.ColumnOf(_.CellReference?.Value)))
                .Where(_ => _.Column > 0 && (builder.ShowsValue(_.Cell) || builder.HoldsBlankText(_.Cell)))
                .OrderBy(_ => _.Column)
                .ToList();
            for (var index = 0; index < cells.Count; index++)
            {
                var (cell, column) = cells[index];
                if (column > bounds.LastColumn ||
                    merged.Contains(cell.CellReference?.Value ?? string.Empty) ||
                    builder.OverflowPoints(cell) is not var (points, centred))
                {
                    continue;
                }

                // Centred text runs out as far on each side, so its right half reaches half of what it
                // exceeds its column by past the column's right edge
                var reach = centred ? (Width(column) + points) / 2 : points;

                // The text runs on through empty neighbours until it has room, and no further than
                // the cell before the next one holding a value.
                var stop = index + 1 < cells.Count ? cells[index + 1].Column - 1 : maxOverflowColumn;
                var end = column;
                var covered = Width(column);
                while (covered < reach &&
                       end < stop)
                {
                    end++;
                    covered += Width(end);
                }

                lastColumn = Math.Max(lastColumn, end);
            }
        }

        return bounds with
        {
            LastColumn = lastColumn
        };
    }

    /// <summary>How far text may be followed out past the cells: a bound on a pathological sheet.</summary>
    const int maxOverflowColumn = 1000;

    /// <summary>The extent of the cells present, for a sheet whose <c>dimension</c> is missing.</summary>
    /// <summary>
    /// Fills in the positions ECMA-376 lets a producer leave out. <c>r</c> is optional on both
    /// <c>row</c> (§18.3.1.73) and <c>c</c> (§18.3.1.4): a row without one is the row after the
    /// previous, and a cell without one the column after the previous cell in its row, both counting
    /// from 1.
    ///
    /// Everything downstream — the used range, the row heights, the grid builder — addresses cells
    /// by those attributes, so a sheet written without them resolved to an empty range and was
    /// skipped whole. It rendered as a blank page at the default paper size, immune even to an
    /// explicit page-size choice, because no sheet ever reached the layout. Excel itself always
    /// writes them, so this only shows on packages built by hand or by an SDK.
    ///
    /// Normalising once here rather than teaching each reader to infer keeps the rule in one place,
    /// and costs a pass over cells that already carry a reference. The DOM is in memory and never
    /// saved, so the source package is unchanged.
    ///
    /// It is the first walk of the sheet's rows once the SDK has loaded them, so it checks
    /// <paramref name="cancel"/> at each: a parse cancelled during the load stops as it ends.
    /// </summary>
    static void AssignImpliedReferences(S.Worksheet worksheet, Cancel cancel)
    {
        var sheetData = worksheet.GetFirstChild<S.SheetData>();
        if (sheetData == null)
        {
            return;
        }

        var row = 0;
        foreach (var element in sheetData.Elements<S.Row>())
        {
            cancel.ThrowIfCancellationRequested();
            row = element.RowIndex?.Value is { } stated ? (int) stated : row + 1;
            element.RowIndex = (uint) row;

            var column = 0;
            foreach (var cell in element.Elements<S.Cell>())
            {
                var statedColumn = CellReference.ColumnOf(cell.CellReference?.Value);
                column = statedColumn == 0 ? column + 1 : statedColumn;
                cell.CellReference = CellReference.Format(column, row);
            }
        }
    }

    // The cells that put something on the page — a value, a formula, a fill or a border of their own —
    // as a range; null when none do or no styles are to hand. What a whole-column print area's rows
    // run to (ResolveRange).
    static SheetRange? ShownRange(S.Worksheet worksheet, CellStyles? styles)
    {
        if (styles == null ||
            worksheet.GetFirstChild<S.SheetData>() is not { } sheetData)
        {
            return null;
        }

        int firstRow = int.MaxValue, lastRow = 0, firstColumn = int.MaxValue, lastColumn = 0;
        foreach (var row in sheetData.Elements<S.Row>())
        {
            foreach (var cell in row.Elements<S.Cell>())
            {
                var column = CellReference.ColumnOf(cell.CellReference?.Value);
                var index = CellReference.RowOf(cell.CellReference?.Value);
                if (column == 0 || index == 0)
                {
                    continue;
                }

                var shows = cell.CellValue != null || cell.InlineString != null || cell.CellFormula != null;
                if (!shows)
                {
                    var style = styles.Resolve(cell.StyleIndex?.Value ?? 0);
                    shows = style.BackgroundColorHex != null || style.Borders.HasAnyBorder;
                }

                if (!shows)
                {
                    continue;
                }

                firstRow = Math.Min(firstRow, index);
                lastRow = Math.Max(lastRow, index);
                firstColumn = Math.Min(firstColumn, column);
                lastColumn = Math.Max(lastColumn, column);
            }
        }

        if (lastRow == 0)
        {
            return null;
        }

        return new SheetRange(firstRow, firstColumn, lastRow, lastColumn);
    }

    /// <summary>The ranges of the sheet's tables, which print their style whether or not a cell has a value.</summary>
    static IEnumerable<SheetRange> TableRanges(WorksheetPart? worksheetPart)
    {
        if (worksheetPart == null)
        {
            yield break;
        }

        foreach (var part in worksheetPart.TableDefinitionParts)
        {
            if (CellReference.ParseRange(part.Table?.Reference?.Value) is {IsEmpty: false} range)
            {
                yield return range;
            }
        }
    }

    static SheetRange? UsedRange(S.Worksheet worksheet)
    {
        var sheetData = worksheet.GetFirstChild<S.SheetData>();
        if (sheetData == null)
        {
            return null;
        }

        int firstRow = int.MaxValue, lastRow = 0, firstColumn = int.MaxValue, lastColumn = 0;
        foreach (var row in sheetData.Elements<S.Row>())
        {
            foreach (var cell in row.Elements<S.Cell>())
            {
                var column = CellReference.ColumnOf(cell.CellReference?.Value);
                var index = CellReference.RowOf(cell.CellReference?.Value);
                if (column == 0 || index == 0)
                {
                    continue;
                }

                firstRow = Math.Min(firstRow, index);
                lastRow = Math.Max(lastRow, index);
                firstColumn = Math.Min(firstColumn, column);
                lastColumn = Math.Max(lastColumn, column);
            }
        }

        if (lastRow == 0)
        {
            return null;
        }

        return new SheetRange(firstRow, firstColumn, lastRow, lastColumn);
    }

    /// <summary>
    /// The print title rows above a range, which head every page of it, its first included: hidden ones
    /// print nothing. None where they would leave the page no room for a row of the range, as a table's
    /// header rows are not repeated then.
    /// </summary>
    static List<int> RowsAbove(SheetGridBuilder builder, S.Worksheet worksheet, (int First, int Last)? titleRows, SheetRange range, double scale, PageSettings settings)
    {
        var rows = new List<int>();
        if (titleRows is not { } titles)
        {
            return rows;
        }

        var heights = builder.RowHeights(worksheet, scale, printed: true);
        var room = settings.HeightPoints - settings.MarginTop - settings.MarginBottom - settings.FillAllowancePoints - heights.Height(range.FirstRow);
        for (var row = titles.First; row <= Math.Min(titles.Last, range.FirstRow - 1); row++)
        {
            var height = heights.Height(row);
            room -= height;
            if (room < 0)
            {
                return [];
            }

            if (height > 0)
            {
                rows.Add(row);
            }
        }

        return rows;
    }

    /// <summary>
    /// The print area cut into strips of whole columns, each as wide as the page holds at the sheet's
    /// scale or as far as a column break put in by hand (<see cref="ManualBreaks"/>), in Excel's default
    /// order down then over: each strip runs down its pages before the next begins. A strip holding no value and under no drawing is not printed — Excel prints no page
    /// for columns of nothing but fill. to-do-list's $A:$M is 831.7pt wide at 100% against 770pt
    /// of landscape A4: Excel prints A to L down two pages and nothing of M, whose cells only carry
    /// the sheet's green, where every column had been centred onto one page past both margins.
    /// </summary>
    static IEnumerable<SheetRange> Strips(SheetGridBuilder builder, S.Worksheet worksheet, WorksheetPart? worksheetPart, SheetRange range, double scale, double contentWidth, ColumnUnit columnUnit)
    {
        var widths = builder.ColumnWidths(worksheet, range, scale);
        var breaks = ManualBreaks.Columns(worksheet, range);
        if (breaks.Count == 0 &&
            widths.Sum() <= contentWidth + 0.5)
        {
            yield return range;
            yield break;
        }

        var valued = ValuedColumns(builder, worksheet, range);
        var geometry = new SheetGeometry(worksheet, range, scale, columnUnit, builder.RowHeights(worksheet, scale, printed: true));
        var first = 0;
        var offset = 0d;
        var yielded = false;
        while (first < widths.Length)
        {
            var last = first;
            var width = widths[first];
            while (last + 1 < widths.Length &&
                   !breaks.Contains(range.FirstColumn + last + 1) &&
                   width + widths[last + 1] <= contentWidth + 0.5)
            {
                last++;
                width += widths[last];
            }

            var strip = range with
            {
                FirstColumn = range.FirstColumn + first,
                LastColumn = range.FirstColumn + last
            };
            var holdsSomething = valued.Any(_ => _ >= strip.FirstColumn && _ <= strip.LastColumn) ||
                                 worksheetPart != null &&
                                 SheetDrawingParser.AnyStartsIn(worksheetPart, geometry, scale, offset, offset + width);
            if (holdsSomething ||
                !yielded && last + 1 >= widths.Length)
            {
                yielded = true;
                yield return strip;
            }

            first = last + 1;
            offset += width;
        }
    }

    /// <summary>The columns of the range holding a cell that shows something (<see cref="SheetGridBuilder.ShowsValue"/>).</summary>
    static HashSet<int> ValuedColumns(SheetGridBuilder builder, S.Worksheet worksheet, SheetRange range)
    {
        HashSet<int> columns = [];
        foreach (var row in worksheet.GetFirstChild<S.SheetData>()?.Elements<S.Row>() ?? [])
        {
            if (row.RowIndex?.Value is not { } rowIndex ||
                rowIndex < range.FirstRow ||
                rowIndex > range.LastRow)
            {
                continue;
            }

            foreach (var cell in row.Elements<S.Cell>())
            {
                if (builder.ShowsValue(cell) &&
                    CellReference.ColumnOf(cell.CellReference?.Value ?? string.Empty) is var column and > 0)
                {
                    columns.Add(column);
                }
            }
        }

        return columns;
    }

    /// <summary>What Excel's fit-to-width leaves unused of the width between the margins: a point (measured 0.92 to 1.04).</summary>
    const double fitAllowancePoints = 1;

    /// <summary>
    /// The factor the sheet is drawn at. An explicit <c>scale</c> is honoured as written; otherwise
    /// the grid is shrunk until it fits the page width. Never enlarges — Excel's fit-to-page only
    /// shrinks.
    /// </summary>
    static double ResolveScale(SheetGridBuilder builder, S.Worksheet worksheet, SheetRange range, PageSettings settings, (int First, int Last)? titleColumns, (int First, int Last)? titleRows)
    {
        var setup = worksheet.GetFirstChild<S.PageSetup>();

        // A sheet is scaled ONLY when it asks to be. Without fitToPage, Excel prints at the declared
        // zoom (100% by default) and lets the grid run onto further pages — shrinking it to fit
        // instead collapses those pages into one and reports the wrong page count.
        if (worksheet.SheetProperties?.PageSetupProperties?.FitToPage?.Value != true)
        {
            if (setup?.Scale?.Value is { } zoom and not 100)
            {
                return zoom / 100.0;
            }

            return 1;
        }

        // fitToWidth and fitToHeight both default to 1, so plain fitToPage means "one page each way"
        // and BOTH axes constrain the scale. Zero means "as many pages as it takes", which leaves
        // that axis unconstrained.
        var pagesWide = setup?.FitToWidth?.Value ?? 1;
        var pagesTall = setup?.FitToHeight?.Value ?? 1;

        var scale = 1d;

        if (pagesWide > 0)
        {
            // Excel fits the columns repeated as print titles in as well as the range, though they
            // are part of it on the first page: construction-proposal's $B:$B titles print it at 61%,
            // and at 71% without them (probed over COM, 2026-11-22: B is 131pt of 910 at 100%, and
            // 559pt of A4 holds 61% of 910, 71% of the 779 the range is without it).
            var columns = builder.ColumnWidths(worksheet, range, 1).AsEnumerable();
            if (titleColumns is { } titles)
            {
                columns = columns.Concat(builder.ColumnWidths(worksheet, range with
                {
                    FirstColumn = titles.First,
                    LastColumn = titles.Last
                }, 1));
            }

            // Excel takes the largest whole percent at which its columns, each printed in whole printer
            // pixels, fit a point less than the margins leave. Probed over COM (2026-11-29, A4): at 0.7in
            // margins (494.48pt between them) a 493.2pt column prints at 100% and 493.8pt at 99%, 498pt
            // at 99% and 498.6pt at 98%; at 0.75in (487.28pt) 486pt at 100% and 486.6pt at 99%;
            // simple-blue-timesheet-invoice's columns at 89% where 90% reaches 493.56pt, and
            // business-plan-checklist's at 70%, where its columns each rounded come to 486.24pt but
            // scaling their sum by the ratio gives 69.99%
            var printerPixels = columns.Select(_ => Math.Round(_ * printerDpi / 72)).ToArray();
            var available = (settings.ContentWidth - fitAllowancePoints) * pagesWide * printerDpi / 72;
            scale = FitPercent(printerPixels, available) / 100.0;
        }

        if (pagesTall > 0)
        {
            var natural = builder.NaturalHeightPoints(worksheet, range);

            // The title rows above the range take their height off each of the pages
            if (titleRows is { } titles &&
                titles.First < range.FirstRow)
            {
                natural += pagesTall * builder.NaturalHeightPoints(worksheet, range with
                {
                    FirstRow = titles.First,
                    LastRow = Math.Min(titles.Last, range.FirstRow - 1)
                });
            }

            var available = (settings.HeightPoints - settings.MarginTop - settings.MarginBottom - settings.FillAllowancePoints) * pagesTall;
            if (natural > available &&
                natural > 0)
            {
                // Excel quantises the fit DOWN to a whole percent — the integer its Page Setup dialog
                // shows — rather than shrinking by the exact ratio. Probed at A4 as a pure ratio so the
                // digit-width unit cancels: grids needing 93.06 / 86.79 / 81.45 / 74.42 / 68.56 /
                // 62.04 percent render at 92.21 / 85.99 / 81.20 / 74.01 / 68.07 / 61.09.
                scale = Math.Min(scale, Math.Floor(available / natural * 100) / 100);
            }
        }

        return scale;
    }

    const int printerDpi = 600;

    /// <summary>What Excel leaves unfilled of a page's height between the margins: six printer pixels (measured 5.4 to 7.5).</summary>
    const double pageHeightAllowancePoints = 6 * 72.0 / printerDpi;

    /// <summary>
    /// The largest whole percent, 100 at most and 10 at least, at which the columns, each printed in
    /// whole printer pixels, fit <paramref name="available"/> printer pixels.
    /// </summary>
    static int FitPercent(double[] printerPixels, double available)
    {
        for (var percent = 100; percent > 10; percent--)
        {
            if (printerPixels.Sum(_ => Math.Round(_ * percent / 100, MidpointRounding.AwayFromZero)) <= available)
            {
                return percent;
            }
        }

        return 10;
    }

    /// <summary>
    /// How far the grid's left edge sits from the text column's, in points — the slack a centred
    /// print area takes, and zero for a left-aligned one. Mirrors <c>Fragmenter.ComputeTableX</c>,
    /// which is what actually places the table; this exists so the sheet's DRAWINGS, which anchor to
    /// the margin rather than to the table, can be shifted onto the same origin.
    /// </summary>
    static double GridLeft(TableElement table, PageSettings settings)
    {
        if (table.Properties.Alignment != TextAlignment.Center)
        {
            return 0;
        }

        var columnWidth = settings.WidthPoints - settings.MarginLeft - settings.MarginRight;
        var tableWidth = table.Properties.GridColumnWidths?.Sum() ?? 0;
        return Math.Max(0, (columnWidth - tableWidth) / 2);
    }

    static PageSettings PageSettingsFor(S.Worksheet worksheet, bool? useLetterPageSize)
    {
        var setup = worksheet.GetFirstChild<S.PageSetup>();
        var margins = worksheet.GetFirstChild<S.PageMargins>();

        var (width, height) = PaperSize.Resolve(setup?.PaperSize?.Value, useLetterPageSize);

        // Portrait only when the sheet SAYS portrait. A sheet naming no orientation — or naming
        // "default", which per ECMA-376 §18.18.55 defers to the printer — is laid out landscape.
        // This is a deliberate divergence from Excel, which would take the printer's own default and
        // so portrait on essentially every driver: a grid is wide, and the fit-to-page scale 71 of
        // the corpus's 77 sheets ask for shrinks it much harder against a portrait page than a
        // landscape one. Every corpus sheet states an orientation, so this reaches only the sheets
        // that leave it open.
        var portrait = setup?.Orientation?.Value == S.OrientationValues.Portrait;

        return new()
        {
            WidthPoints = portrait ? width : height,
            HeightPoints = portrait ? height : width,
            // Excel's margins are inches.
            MarginLeft = (margins?.Left?.Value ?? 0.7) * pointsPerInch,
            MarginRight = (margins?.Right?.Value ?? 0.7) * pointsPerInch,
            MarginTop = (margins?.Top?.Value ?? 0.75) * pointsPerInch,
            MarginBottom = (margins?.Bottom?.Value ?? 0.75) * pointsPerInch,
            // Excel fills a page's rows into six printer pixels less than its margins leave: probed over
            // COM (2026-11-29, A4, 0.75in bottom margin, rows of Calibri 11's 121px standard height),
            // a 51st row ending 6171px down printed on page 1 with 6178px between the margins and moved
            // to page 2 with 6176px. social-media-editorial-theme-calendar's page 1 holds one row fewer
            // than its margins would.
            FillAllowancePoints = pageHeightAllowancePoints,
            HeaderDistance = (margins?.Header?.Value ?? 0.3) * pointsPerInch,
            FooterDistance = (margins?.Footer?.Value ?? 0.3) * pointsPerInch,
            // The other half of printOptions: horizontalCentered is the table's own alignment (see
            // SheetGridBuilder.Build), but centring DOWN the page is a property of the page, since
            // nothing knows the slack until the page is full.
            VerticallyCentered = worksheet.GetFirstChild<S.PrintOptions>()?.VerticalCentered?.Value == true
        };
    }
}
