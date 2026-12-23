using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Excel's grid ends at row 1,048,576 and column XFD (16,384), so an index past either names no
/// real cell. A crafted reference at int.MaxValue reaching a SheetRange would make every
/// <c>&lt;= range.LastRow</c> walk overflow its increment and never terminate (#174), so
/// out-of-grid references are rejected at the CellReference seam, like any other unreadable
/// reference.
///
/// Bounding the index is only half of it. An extent that stays INSIDE the grid still names up to
/// 16,384 x 1,048,576 cells, and a sheet's <c>dimension</c> and print area are strings no cell has
/// to substantiate — so a 1.6KB file could ask SheetGridBuilder for 17 billion cells, and so could two
/// cells at the grid's corners. <see cref="SheetExtent"/> caps a range the sheet's cells do not fill.
/// </summary>
public class GridLimitTests
{
    [Test]
    public async Task LastGridColumn_IsRead() =>
        await Assert.That(CellReference.ColumnOf("XFD1")).IsEqualTo(16_384);

    [Test]
    public async Task ColumnPastTheGrid_IsRejected() =>
        await Assert.That(CellReference.ColumnOf("XFE1")).IsEqualTo(0);

    [Test]
    public async Task ColumnAtIntMaxValue_IsRejected() =>
        // FXSHRXW is bijective base-26 for exactly int.MaxValue — the crafted extent from #174.
        // One more letter would overflow the accumulator, which is why ColumnOf bails per letter.
        await Assert.That(CellReference.ColumnOf("FXSHRXW1")).IsEqualTo(0);

    [Test]
    public async Task LastGridRow_IsRead() =>
        await Assert.That(CellReference.RowOf("A1048576")).IsEqualTo(1_048_576);

    [Test]
    public async Task RowPastTheGrid_IsRejected() =>
        await Assert.That(CellReference.RowOf("A1048577")).IsEqualTo(0);

    [Test]
    public async Task RowAtIntMaxValue_IsRejected() =>
        await Assert.That(CellReference.RowOf("A2147483647")).IsEqualTo(0);

    [Test]
    public async Task RangeWithAnUnreadableEnd_IsNoRange() =>
        // Folding the 0 sentinel into Min/Max would fabricate a row or column 0, one off the top
        // of a grid that counts from 1.
        await Assert.That(CellReference.ParseRange("A1:A2147483647")).IsNull();

    /// <summary>The repro shape from #174: a row element stating row int.MaxValue.</summary>
    [Test]
    public async Task RowAtIntMaxValue_DoesNotHangTheParse()
    {
        using var stream = Workbook(
            new S.Row(Cell("A1", "kept"))
            {
                RowIndex = 1
            },
            new S.Row(Cell("A2147483647", "dropped"))
            {
                RowIndex = int.MaxValue
            });

        var texts = CellTexts(stream);

        await Assert.That(texts).IsEquivalentTo(["kept"]);
    }

    /// <summary>The other #174 axis: a cell reference whose column is int.MaxValue.</summary>
    [Test]
    public async Task ColumnAtIntMaxValue_DoesNotHangTheParse()
    {
        using var stream = Workbook(new S.Row(Cell("A1", "kept"), Cell("FXSHRXW1", "beyond"))
        {
            RowIndex = 1
        });

        var texts = CellTexts(stream);

        await Assert.That(texts).Contains("kept");
    }

    /// <summary>
    /// The extent can also arrive through <c>dimension</c> alone; an unreadable one falls back to
    /// the cells the sheet actually carries.
    /// </summary>
    [Test]
    public async Task DimensionAtIntMaxValue_DoesNotHangTheParse()
    {
        using var stream = Workbook("A1:FXSHRXW2147483647", new S.Row(Cell("A1", "kept"))
        {
            RowIndex = 1
        });

        var texts = CellTexts(stream);

        await Assert.That(texts).IsEquivalentTo(["kept"]);
    }

    /// <summary>
    /// A print area overlapping none of the sheet's cells is not clipped by them, so it reaches the
    /// grid builder at whatever extent it declares; uncapped, this shape at 1,600 rows allocates 25GB.
    /// </summary>
    [Test]
    public async Task PrintAreaOutsideTheCells_IsBounded()
    {
        using var stream = Workbook(
            dimension: null,
            printArea: "Sheet1!$B$1:$XFD$1048576",
            new S.Row(Cell("A1", "kept"))
            {
                RowIndex = 1
            });

        var table = Table(stream);

        await Assert.That(Cells(table)).IsLessThanOrEqualTo(SheetExtent.MaxDeclaredCells);
    }

    /// <summary>
    /// The other unsubstantiated extent: a sheet with no cells at all, where <c>dimension</c> is
    /// the only thing that states one and there is nothing to intersect it with.
    /// </summary>
    [Test]
    public async Task DimensionWithoutCells_IsBounded()
    {
        using var stream = Workbook("A1:XFD1048576");

        var table = Table(stream);

        await Assert.That(Cells(table)).IsLessThanOrEqualTo(SheetExtent.MaxDeclaredCells);
    }

    /// <summary>Two cells at the corners of the grid substantiate its whole extent, and fill none of it.</summary>
    [Test]
    [Arguments(SheetPagination.PrintLayout)]
    [Arguments(SheetPagination.OnePagePerSheet)]
    public async Task CellsAtTheCornersOfTheGrid_AreBounded(SheetPagination pagination)
    {
        using var stream = Workbook(
            Row(1, Cell("A1", "first")),
            Row(1_048_576, Cell("XFD1048576", "last")));

        var document = ExcelConverter.Parse(stream, new ImageExportOptions
        {
            SheetPagination = pagination
        });

        var table = document.Elements.OfType<TableElement>().Single();
        await Assert.That(Cells(table)).IsLessThanOrEqualTo(SheetExtent.MaxDeclaredCells);
        await Assert.That(CellTexts(document)).IsEquivalentTo(["first"]);
    }

    /// <summary>What is left out is the outlying cell, not the list it lies out from, on any side of it.</summary>
    [Test]
    [Arguments("H1048576", 1)]
    [Arguments("XFD3", 1)]
    [Arguments("XFD1048576", 1)]
    [Arguments("A1", 900_000)]
    public async Task ACellFarFromAList_LeavesTheListWhole(string far, int listStarts)
    {
        var rows = Enumerable.Range(listStarts, 500)
            .Select(_ => Row(_, [.. Enumerable.Range(1, 8).Select(column => Cell(CellReference.Format(column, _), "listed"))]))
            .ToList();
        var farRow = rows.Find(_ => _.RowIndex!.Value == CellReference.RowOf(far));
        if (farRow == null)
        {
            rows.Insert(CellReference.RowOf(far) < listStarts ? 0 : rows.Count, Row(CellReference.RowOf(far), Cell(far, "far")));
        }
        else
        {
            farRow.Append(Cell(far, "far"));
        }

        using var stream = Workbook([.. rows]);

        var texts = CellTexts(stream);

        await Assert.That(texts.Length).IsEqualTo(4000);
        await Assert.That(texts.All(_ => _ == "listed")).IsTrue();
    }

    /// <summary>A large sheet a twentieth full is drawn whole: its cost is its file's size.</summary>
    [Test]
    public async Task ALargeSparseSheet_IsKeptWhole()
    {
        using var stream = Workbook(
        [
            .. Enumerable.Range(1, 6_000)
                .Select(_ => Row(_, Cell(CellReference.Format((_ - 1) % 20 + 1, _), "kept")))
        ]);

        var texts = CellTexts(stream);

        await Assert.That(texts.Length).IsEqualTo(6_000);
    }

    /// <summary>A print area over more than the cap is printed whole where cells fill it.</summary>
    [Test]
    public async Task ALargePrintAreaOverItsCells_IsKeptWhole()
    {
        using var stream = Workbook(
            dimension: null,
            printArea: "Sheet1!$A$1:$H$13000",
            [
                .. Enumerable.Range(1, 13_000)
                    .Select(_ => Row(_, Cell(CellReference.Format(1, _), "kept")))
            ]);

        var texts = CellTexts(stream);

        await Assert.That(texts.Length).IsEqualTo(13_000);
    }

    /// <summary>The cap narrows only what it must: a sheet's real extent is untouched by it.</summary>
    [Test]
    public async Task DimensionWithinTheCap_IsKeptWhole()
    {
        using var stream = Workbook("A1:C40");

        var table = Table(stream);

        await Assert.That(table.Rows.Count).IsEqualTo(40);
        await Assert.That(table.Rows[0].Cells.Count).IsEqualTo(3);
    }

    /// <summary>A print area the cells DO substantiate keeps clipping to them, cap or no cap.</summary>
    [Test]
    public async Task PrintAreaOverlappingTheCells_StillClips()
    {
        using var stream = Workbook(
            dimension: null,
            printArea: "Sheet1!$A$1:$B$1",
            new S.Row(Cell("A1", "kept"), Cell("B1", "kept too"), Cell("C1", "outside"))
            {
                RowIndex = 1
            });

        var texts = CellTexts(stream);

        await Assert.That(texts).IsEquivalentTo(["kept", "kept too"]);
    }

    static long Cells(TableElement table) =>
        table.Rows.Sum(_ => (long) _.Cells.Count);

    static TableElement Table(Stream stream) =>
        ExcelConverter.Parse(stream, new ImageExportOptions())
            .Elements
            .OfType<TableElement>()
            .Single();

    static string[] CellTexts(Stream stream) =>
        CellTexts(ExcelConverter.Parse(stream, new ImageExportOptions()));

    static string[] CellTexts(ParsedDocument document) =>
        document.Elements
            .OfType<TableElement>()
            .SelectMany(_ => _.Rows)
            .SelectMany(_ => _.Cells)
            .SelectMany(_ => _.Content.Paragraphs())
            .Runs()
            .Select(_ => _.Text)
            .Where(_ => _.Length > 0)
            .ToArray();

    static S.Row Row(int index, params S.Cell[] cells) =>
        new(cells)
        {
            RowIndex = (uint) index
        };

    static S.Cell Cell(string reference, string text) =>
        new()
        {
            CellReference = reference,
            DataType = S.CellValues.InlineString,
            InlineString = [with(new S.Text(text))]
        };

    static MemoryStream Workbook(params S.Row[] rows) => Workbook(null, rows);

    static MemoryStream Workbook(string? dimension, params S.Row[] rows) =>
        Workbook(dimension, null, rows);

    static MemoryStream Workbook(string? dimension, string? printArea, params S.Row[] rows)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var worksheet = new S.Worksheet();
            if (dimension != null)
            {
                worksheet.SheetDimension = new()
                {
                    Reference = dimension
                };
            }

            worksheet.Append(new S.SheetData(rows));
            worksheetPart.Worksheet = worksheet;
            workbookPart.Workbook =
            [
                with(new S.Sheets(
                    new S.Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = "Sheet1"
                    }))
            ];

            // The print area lives on the workbook as a built-in defined name, scoped to the sheet
            // by its index — sheet-level markup carries no such thing.
            if (printArea != null)
            {
                workbookPart.Workbook.Append(
                    new S.DefinedNames(
                        new S.DefinedName(printArea)
                        {
                            Name = "_xlnm.Print_Area",
                            LocalSheetId = 0
                        }));
            }
        }

        stream.Position = 0;
        return stream;
    }
}
