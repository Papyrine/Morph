using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// The number format that Excel 16 gave a cell when a formula was typed in it, asked over COM and read from the file
/// it saved, so that none of it is of the region of the machine it was asked on. <c>FormulaFormats/Cells.txt</c> has
/// the formats of the cells the formulas read. <c>Formulas.txt</c> has a line for a formula typed in a cell of no
/// format: the formula, and the format the cell then had, or nothing where it had none still; the last couple of
/// thousand were made at random. <c>Typed.txt</c> has what was typed in cells that had a format: it, what was typed,
/// and the format the cell then had, or nothing where it had kept its own.
/// </summary>
public class FormulaFormatTests
{
    static readonly string directory = ProjectFiles.ProjectDirectory + "SpecTests" + "Spreadsheet" + "Formulas" + "FormulaFormats";

    static readonly DateTime now = new(2026, 12, 25, 9, 30, 0);

    // Codes that Excel has for another kind when they are to take the place of a cell's own: an hour with AM or PM and
    // no minutes, and a date behind a section for zero.
    static readonly HashSet<string> known =
    [
        "h\\ AM/PM",
        "h\\ A/P",
        "[=0]\"\";m/d/yyyy"
    ];

    [Test]
    public async Task EveryFormula_GivesTheFormatExcelGives()
    {
        var formats = await Cells();
        var names = new FormulaNames();
        names.AddSheet("Sheet1", 0);
        names.AddSheet("Sheet2", 1);
        var wrong = new List<string>();
        var asked = 0;
        foreach (var line in await File.ReadAllLinesAsync(Path.Combine(directory, "Formulas.txt")))
        {
            var parts = line.Split('\t');
            var format = FormulaFormat.Of(
                FormulaParser.Parse(parts[0]),
                names,
                0,
                (row, column) => new(formats.GetValueOrDefault(CellReference.Format(column, row)), null))?.Code;
            asked++;
            if ((format ?? string.Empty) != parts[1])
            {
                wrong.Add($"{parts[0]}: {parts[1]} but was {format}");
            }
        }

        await Assert.That(asked).IsGreaterThan(11_000);
        AssertNone(wrong);
    }

    [Test]
    public async Task WhatIsTypedOverAFormat_TakesItsPlaceWhereExcelHasIt()
    {
        const int firstColumn = 60;
        var formats = await Cells();
        var typed = (await File.ReadAllLinesAsync(Path.Combine(directory, "Typed.txt")))
            .Select(_ => _.Split('\t'))
            .Select(_ => (Own: _[0], Typed: _[1], Then: _[2]))
            .GroupBy(_ => _.Own)
            .Select(_ => _.ToList())
            .ToList();
        var xlsx = WorkbookEditor.Blank();
        foreach (var (cell, format) in formats)
        {
            xlsx = Format(xlsx, cell, format);
        }

        var edits = new List<CellEdit>();
        for (var index = 0; index < typed.Count; index++)
        {
            var column = firstColumn + index;
            xlsx = WorkbookEditor.Format(xlsx, 0, new(1, column, typed[index].Count, column), new()
            {
                NumberFormat = typed[index][0].Own
            });
            edits.AddRange(typed[index].Select((_, row) => new CellEdit(row + 1, column, _.Typed)));
        }

        var sheet = WorkbookGrid.Read(WorkbookEditor.SetCells(xlsx, 0, edits, now), ProjectFonts.Directory).Sheets[0];
        var wrong = new List<string>();
        for (var index = 0; index < typed.Count; index++)
        {
            for (var row = 0; row < typed[index].Count; row++)
            {
                var (own, input, then) = typed[index][row];
                if (known.Contains(formats.GetValueOrDefault(input[1..], string.Empty)))
                {
                    continue;
                }

                var expected = then.Length > 0 ? then : own;
                var format = sheet.Cell(row + 1, firstColumn + index)!.Look.NumberFormat;
                if (format != expected)
                {
                    wrong.Add($"{input} over {own}: {expected} but was {format}");
                }
            }
        }

        await Assert.That(edits.Count).IsGreaterThan(3_000);
        AssertNone(wrong);
    }

    // The faults that this started from: 46381 for today, and 0.25 for a quarter.
    [Test]
    public async Task AFormulaTyped_IsShownAsWhatItIs()
    {
        var xlsx = Type(
            WorkbookEditor.Blank(),
            ("A1", "25%"), ("A2", "=A1"), ("A3", "=TODAY()"), ("A4", "=A3+7"), ("A5", "=A4-A3"), ("A6", "=TIME(14,5,0)"), ("A7", "=NOW()"));

        await Assert.That(Shown(xlsx, "A2")).IsEqualTo("25%");
        await Assert.That(Shown(xlsx, "A3")).IsEqualTo("12/25/2026");
        await Assert.That(Shown(xlsx, "A4")).IsEqualTo("1/1/2027");
        await Assert.That(Shown(xlsx, "A5")).IsEqualTo("7");
        await Assert.That(Shown(xlsx, "A6")).IsEqualTo("2:05 PM");
        await Assert.That(Shown(xlsx, "A7")).IsEqualTo("12/25/2026 9:30");
    }

    // A cell with none of its own looks as its row says, and then as its column does.
    [Test]
    public async Task ACellThatIsNotThere_HasTheFormatOfItsRowOrColumn()
    {
        var xlsx = Format(Format(Format(WorkbookEditor.Blank(), "A1", "yyyy-mm-dd"), "B1", "0.0%"), "C1", "0.000");
        xlsx = Changed(xlsx, _ =>
        {
            var worksheet = WrittenWorkbook.Sheet(_, 0);
            var cells = worksheet.Descendants<S.Cell>().ToList();
            var data = worksheet.GetFirstChild<S.SheetData>()!;
            data.InsertBeforeSelf(new S.Columns(new S.Column
            {
                Min = 6,
                Max = 7,
                Width = 10,
                Style = cells[0].StyleIndex!.Value
            }));
            data.AppendChild(new S.Row
            {
                RowIndex = 5,
                StyleIndex = cells[1].StyleIndex!.Value,
                CustomFormat = true
            });
        });
        xlsx = Type(
            xlsx,
            ("C2", "=F9"), ("C3", "=G5"), ("C4", "=SUM(F:F)"), ("D3", "=SUM(5:5)"), ("D4", "=H9"), ("F8", "=B1"), ("D5", "=TODAY()"));

        await Assert.That(Look(xlsx, "C2")).IsEqualTo("yyyy-mm-dd");
        await Assert.That(Look(xlsx, "C3")).IsEqualTo("0.0%");
        await Assert.That(Look(xlsx, "C4")).IsEqualTo("yyyy-mm-dd");
        await Assert.That(Look(xlsx, "D3")).IsEqualTo("0.0%");
        await Assert.That(Look(xlsx, "D4")).IsEqualTo("General");
        await Assert.That(Look(xlsx, "F8")).IsEqualTo("yyyy-mm-dd");
        await Assert.That(Look(xlsx, "D5")).IsEqualTo("0.0%");
        // None of the cells asked about was made for it.
        await Assert.That(WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0].Cell(9, 6)).IsNull();
    }

    // Excel shows its own m/d/yyyy as the reader's machine writes a date, and one made for the workbook as it says.
    [Test]
    public async Task AFormatMadeForTheWorkbook_IsTakenAsItIs()
    {
        var xlsx = Changed(Format(WorkbookEditor.Blank(), "A1", "m/d/yyyy"), _ =>
        {
            var styles = _.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            styles.InsertAt(new S.NumberingFormats(new S.NumberingFormat
            {
                NumberFormatId = 200,
                FormatCode = "m/d/yyyy"
            }), 0);
            styles.CellFormats!.Elements<S.CellFormat>().Last().NumberFormatId = 200;
        });

        xlsx = Type(xlsx, ("B1", "=A1"), ("B2", "=TODAY()"));

        await Assert.That(FormatId(xlsx, "B1")).IsEqualTo(200u);
        await Assert.That(FormatId(xlsx, "B2")).IsEqualTo(14u);
    }

    static async Task<Dictionary<string, string>> Cells() =>
        (await File.ReadAllLinesAsync(Path.Combine(directory, "Cells.txt")))
        .Select(_ => _.Split('\t'))
        .ToDictionary(_ => _[0], _ => _[1]);

    static byte[] Type(byte[] xlsx, params (string Cell, string Input)[] cells) =>
        WorkbookEditor.SetCells(
            xlsx,
            0,
            [.. cells.Select(_ => new CellEdit(CellReference.RowOf(_.Cell), CellReference.ColumnOf(_.Cell), _.Input))],
            now);

    static byte[] Format(byte[] xlsx, string cell, string format) =>
        WorkbookEditor.Format(xlsx, 0, CellReference.ParseRange(cell)!.Value, new()
        {
            NumberFormat = format
        });

    static byte[] Changed(byte[] xlsx, Action<SpreadsheetDocument> change)
    {
        using var stream = new MemoryStream();
        stream.Write(xlsx);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            change(document);
        }

        return stream.ToArray();
    }

    static GridCell? Cell(byte[] xlsx, string cell) =>
        WorkbookGrid.Read(xlsx, ProjectFonts.Directory).Sheets[0].Cell(CellReference.RowOf(cell), CellReference.ColumnOf(cell));

    static string? Shown(byte[] xlsx, string cell) =>
        Cell(xlsx, cell)?.Display;

    static string? Look(byte[] xlsx, string cell) =>
        Cell(xlsx, cell)!.Look.NumberFormat;

    static uint FormatId(byte[] xlsx, string cell) =>
        WrittenWorkbook.Look(xlsx, _ =>
        {
            var style = WrittenWorkbook.Sheet(_, 0).Descendants<S.Cell>().Single(each => each.CellReference?.Value == cell).StyleIndex!.Value;
            return _.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<S.CellFormat>().ElementAt((int) style).NumberFormatId!.Value;
        });

    static void AssertNone(List<string> wrong)
    {
        if (wrong.Count > 0)
        {
            Assert.Fail(string.Join('\n', wrong.Take(40).Prepend(wrong.Count.ToString())));
        }
    }
}
