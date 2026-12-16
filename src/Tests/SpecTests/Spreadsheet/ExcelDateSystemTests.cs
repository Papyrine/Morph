using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// The two date systems a workbook can count its serials in (ECMA-376 §18.2.28 <c>date1904</c>),
/// the two days of the 1900 system that are not real dates, and the dates Excel cannot show.
///
/// A workbook with <c>date1904="1"/></c> counts from 1904-01-01 as day 0, and was drawn as if it
/// counted from 1900, four years and a day early. The 1900 system's serial 60 is the 29 February 1900
/// that Excel counts and the calendar does not, and was drawn as 1900-02-28. A <c>t="d"</c> cell holds
/// an ISO 8601 date rather than a serial, and was drawn as its raw text.
/// </summary>
class ExcelDateSystemTests
{
    public static IEnumerable<(string Code, double Serial, DateSystem System, string Expected)> FormatCases() =>
    [
        // The 1900 system: serial 0 is 1900-01-00 and 60 the 29 February that never was.
        ("yyyy-mm-dd", 0, DateSystem.From1900, "1900-01-00"),
        ("yyyy-mm-dd", 1, DateSystem.From1900, "1900-01-01"),
        ("yyyy-mm-dd", 59, DateSystem.From1900, "1900-02-28"),
        ("yyyy-mm-dd", 60, DateSystem.From1900, "1900-02-29"),
        ("yyyy-mm-dd", 61, DateSystem.From1900, "1900-03-01"),
        ("d-mmm-yyyy", 60, DateSystem.From1900, "29-Feb-1900"),

        // Weekdays run on from the serial, so before 1 March 1900 they are a day early: Excel takes
        // 1900-01-01, a Monday, for a Sunday.
        ("dddd", 0, DateSystem.From1900, "Saturday"),
        ("dddd", 1, DateSystem.From1900, "Sunday"),
        ("dddd", 60, DateSystem.From1900, "Wednesday"),
        ("dddd", 61, DateSystem.From1900, "Thursday"),

        // The 1904 system: serial 0 is 1904-01-01, with no leap-year bug (1904 is a leap year).
        ("yyyy-mm-dd", 0, DateSystem.From1904, "1904-01-01"),
        ("yyyy-mm-dd", 1, DateSystem.From1904, "1904-01-02"),
        ("yyyy-mm-dd", 59, DateSystem.From1904, "1904-02-29"),
        ("yyyy-mm-dd", 44105, DateSystem.From1904, "2024-10-02"),
        ("dddd", 0, DateSystem.From1904, "Friday"),
        ("h:mm", 0.5, DateSystem.From1904, "12:00"),

        // A date Excel cannot show: negative in the 1900 system, or past 9999-12-31.
        ("yyyy-mm-dd", -1, DateSystem.From1900, "########"),
        ("h:mm", -0.25, DateSystem.From1900, "########"),
        ("yyyy-mm-dd", 2_958_465, DateSystem.From1900, "9999-12-31"),
        ("yyyy-mm-dd", 2_958_466, DateSystem.From1900, "########"),
        ("yyyy-mm-dd", 2_957_003, DateSystem.From1904, "9999-12-31"),
        ("yyyy-mm-dd", 2_957_004, DateSystem.From1904, "########"),

        // Whichever section takes it: a negative section of a date or time cannot show one either,
        // where one of text alone is only text.
        ("yyyy-mm-dd;yyyy-mm-dd", -1, DateSystem.From1900, "########"),
        ("h:mm;-h:mm", -1, DateSystem.From1900, "########"),
        ("yyyy-mm-dd;\"neg\"", -1, DateSystem.From1900, "neg"),
        ("h:mm;-h:mm", -0.25, DateSystem.From1904, "-6:00"),

        // The 1904 system shows a negative time with a minus sign, which is why a sheet that has
        // to show one is switched to it.
        ("h:mm", -0.25, DateSystem.From1904, "-6:00"),
        ("[h]:mm", -1.5, DateSystem.From1904, "-36:00"),

        // A/P and a/p, and am/pm, as the code writes them.
        ("h:mm A/P", 0.25, DateSystem.From1900, "6:00 A"),
        ("h:mm A/P", 0.75, DateSystem.From1900, "6:00 P"),
        ("h:mm a/p", 0.75, DateSystem.From1900, "6:00 p"),
        ("h:mm am/pm", 0.75, DateSystem.From1900, "6:00 pm"),
        ("h:mm AM/PM", 0.75, DateSystem.From1900, "6:00 PM"),

        // Fractions of a second, to the digits the code asks for, rounded before the seconds are
        // taken, so 59.996 shown to hundredths carries into the next minute.
        ("mm:ss.00", 1.234 / 86_400, DateSystem.From1900, "00:01.23"),
        ("mm:ss.0", 1.234 / 86_400, DateSystem.From1900, "00:01.2"),
        ("hh:mm:ss.000", 0.5 + 0.123 / 86_400, DateSystem.From1900, "12:00:00.123"),
        ("mm:ss.00", 59.996 / 86_400, DateSystem.From1900, "01:00.00"),
        ("[ss].0", 90.44 / 86_400, DateSystem.From1900, "90.4"),
        ("ss", 1.6 / 86_400, DateSystem.From1900, "02"),

        // A half rounds up: half a second shown to the second is the next second.
        ("hh:mm:ss", 0.5 / 86_400, DateSystem.From1900, "00:00:01"),
        ("hh:mm:ss", 1.5 / 86_400, DateSystem.From1900, "00:00:02"),
        ("[s]", 0.5 / 86_400, DateSystem.From1900, "1")
    ];

    [Test]
    [MethodDataSource(nameof(FormatCases))]
    public async Task Format(string code, double serial, DateSystem system, string expected) =>
        await Assert.That(NumberFormat.Format(serial, code, system).Text).IsEqualTo(expected);

    public static IEnumerable<(string Formula, DateSystem System, double Expected)> FormulaCases() =>
    [
        // The 1900 system's two days that are not dates, and its weekdays before 1 March 1900.
        ("YEAR(0)", DateSystem.From1900, 1900),
        ("MONTH(0)", DateSystem.From1900, 1),
        ("DAY(0)", DateSystem.From1900, 0),
        ("YEAR(60)", DateSystem.From1900, 1900),
        ("MONTH(60)", DateSystem.From1900, 2),
        ("DAY(60)", DateSystem.From1900, 29),
        ("DAY(61)", DateSystem.From1900, 1),
        ("WEEKDAY(0)", DateSystem.From1900, 7),
        ("WEEKDAY(1)", DateSystem.From1900, 1),
        ("WEEKDAY(61)", DateSystem.From1900, 5),
        ("DATE(1900,1,1)", DateSystem.From1900, 1),
        ("DATE(1900,3,1)", DateSystem.From1900, 61),

        // The 1904 system counts from 1904-01-01.
        ("YEAR(0)", DateSystem.From1904, 1904),
        ("DAY(0)", DateSystem.From1904, 1),
        ("DAY(59)", DateSystem.From1904, 29),
        ("MONTH(59)", DateSystem.From1904, 2),
        ("WEEKDAY(0)", DateSystem.From1904, 6),
        ("DATE(2024,10,2)", DateSystem.From1904, 44105),
        ("DATE(1904,1,1)", DateSystem.From1904, 0),
        ("DATEVALUE(\"2020-10-01\")", DateSystem.From1904, 42643),
        ("DATEVALUE(\"1904-01-01\")", DateSystem.From1904, 0),
        ("DATEVALUE(\"1904-01-02\")", DateSystem.From1904, 1),
        ("DATEVALUE(\"1900-01-01\")", DateSystem.From1900, 1),
        ("\"2020-10-01\"+0", DateSystem.From1904, 42643),
        ("YEAR(2957003)", DateSystem.From1904, 9999)
    ];

    [Test]
    [MethodDataSource(nameof(FormulaCases))]
    public async Task Formula(string formula, DateSystem system, double expected)
    {
        var value = Evaluate(formula, system);

        await Assert.That(value.IsNumber).IsTrue().Because(value.ToString());
        await Assert.That(value.Number).IsEqualTo(expected);
    }

    // A date before the system's first day has no serial, and DATEVALUE of a time alone has no day.
    [Test]
    [Arguments("DATE(1903,12,31)", DateSystem.From1904, "#NUM!")]
    [Arguments("DATEVALUE(\"1903-12-31\")", DateSystem.From1904, "#VALUE!")]
    [Arguments("DATEVALUE(\"1899-12-31\")", DateSystem.From1900, "#VALUE!")]
    [Arguments("DATEVALUE(\"10:30\")", DateSystem.From1904, "#VALUE!")]
    [Arguments("DATEVALUE(\"10:30\")", DateSystem.From1900, "#VALUE!")]
    // TEXT of a date Excel cannot show, which a cell would fill with #
    [Arguments("TEXT(-1,\"yyyy-mm-dd\")", DateSystem.From1900, "#VALUE!")]
    [Arguments("TEXT(3000000,\"yyyy-mm-dd\")", DateSystem.From1900, "#VALUE!")]
    [Arguments("TEXT(-0.25,\"h:mm\")", DateSystem.From1900, "#VALUE!")]
    public async Task OutsideTheSystem_IsAnError(string formula, DateSystem system, string expected)
    {
        var value = Evaluate(formula, system);

        await Assert.That(value.IsError).IsTrue().Because(value.ToString());
        await Assert.That(FormulaErrors.Text(value.Error)).IsEqualTo(expected);
    }

    // A column of 12 characters, wide enough for yyyy-mm-dd, which the default width is not: stored with
    // Calibri 11's padding, 7 of its 9px screen digits.
    const double wide = (12 * 9 + 7) / 9.0;

    // A 1904 workbook's serials are drawn as 1904 dates.
    [Test]
    public async Task Workbook1904_IsDrawnIn1904Dates()
    {
        using var stream = Workbook(
            true,
            wide,
            DateCell("A1", "1", null),
            DateCell("A2", "44105", null));

        await Assert.That(string.Join("|", CellTexts(stream))).IsEqualTo("1904-01-02|2024-10-02");
    }

    // A t="d" cell is drawn as its date, in the cell's format, whatever the date system.
    [Test]
    public async Task DateTypedCells_AreDrawnAsDates()
    {
        using var stream = Workbook(
            true,
            wide,
            DateCell("A1", "2020-10-01T06:30:00", S.CellValues.Date),
            DateCell("A2", "2020-10-01", S.CellValues.Date));

        await Assert.That(string.Join("|", CellTexts(stream))).IsEqualTo("2020-10-01|2020-10-01");
    }

    // A date Excel cannot show fills its cell with as many # as the column holds: under a Calibri 11 body,
    // a Calibri 11 cell holds as many as the column's width in characters, 8 at the default width.
    [Test]
    [Arguments(3, 3)]
    [Arguments(20, 20)]
    [Arguments(0, 8)]
    public async Task UnshowableDates_FillTheColumnWithHashes(int characters, int hashes)
    {
        // A width of n characters is stored with Calibri 11's padding, 7 of its 9px screen digits
        double? width = null;
        if (characters > 0)
        {
            width = (characters * 9 + 7) / 9.0;
        }

        using var stream = Workbook(
            false,
            width,
            DateCell("A1", "-1", null),
            DateCell("A2", "2958466", null));

        var expected = new string('#', hashes);
        await Assert.That(string.Join("|", CellTexts(stream))).IsEqualTo($"{expected}|{expected}");
    }

    // Probed over COM under a Calibri 11 body: the # each width in characters holds, under a cell font
    // whose # is wider (Calibri 20, Consolas 11) or a hair narrower (Arial 10) than the body's digit.
    [Test]
    [Arguments(1038, 20, 8.43, 4)]
    [Arguments(1038, 20, 20, 11)]
    [Arguments(1038, 20, 5, 2)]
    [Arguments(1038, 20, 1, 0)]
    [Arguments(1126, 11, 8.43, 7)]
    [Arguments(1126, 11, 20, 18)]
    [Arguments(1126, 11, 2.5, 2)]
    [Arguments(1139, 10, 1, 1)]
    [Arguments(1139, 10, 20, 20)]
    [Arguments(1038, 11, 15, 15)]
    public async Task HashCount_IsWhatExcelShows(int hashUnits, double size, double characters, int expected)
    {
        var digitPoints = 1038.0 / 2048 * 11;
        var hashPoints = hashUnits / 2048.0 * size;

        await Assert.That(SheetGridBuilder.HashCount(characters, digitPoints, hashPoints)).IsEqualTo(expected);
    }

    // The formula engine reads a t="d" cell holding only a time as a time, not today at that time.
    [Test]
    public async Task DateTypedTime_IsATime()
    {
        var cell = new S.Cell
        {
            CellReference = "A1",
            DataType = S.CellValues.Date,
            CellValue = new("06:30:00")
        };

        var value = FormulaWorkbook.CachedValue(cell, null!, DateSystem.From1900);

        await Assert.That(value.Number).IsEqualTo(0.2708333333333333);
    }

    static FormulaValue Evaluate(string formula, DateSystem system)
    {
        var book = new FormulaWorkbook(new(2026, 11, 10))
        {
            DateSystem = system
        };
        var cell = book.AddSheet("Sheet1").Add(1, 1);
        cell.Formula = formula;
        book.Recalculate();
        return cell.Value;
    }

    internal static S.Cell DateCell(string reference, string value, S.CellValues? type)
    {
        var cell = new S.Cell
        {
            CellReference = reference,
            StyleIndex = 1,
            CellValue = new(value)
        };
        if (type is { } dataType)
        {
            cell.DataType = dataType;
        }

        return cell;
    }

    internal static List<string> CellTexts(Stream stream)
    {
        var document = ExcelConverter.Parse(stream, new ImageExportOptions());
        var table = document.Elements.OfType<TableElement>().Single();
        return table.Rows
            .Select(_ => string.Concat(
                _.Cells[0].Content
                    .Paragraphs()
                    .Runs()
                    .Select(_ => _.Text)))
            .ToList();
    }

    static MemoryStream Workbook(bool date1904, double? columnWidth, params S.Cell[] cells) =>
        Workbook(date1904, columnWidth, "yyyy-mm-dd", cells);

    // One sheet with a cell per row in column A, styled with formatCode in Calibri 11, in a workbook of
    // either date system; column A is the default width unless given one.
    internal static MemoryStream Workbook(bool date1904, double? columnWidth, string formatCode, params S.Cell[] cells)
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            stylesPart.Stylesheet = new(
                new S.NumberingFormats(
                    new S.NumberingFormat
                    {
                        NumberFormatId = 164,
                        FormatCode = formatCode
                    })
                {
                    Count = 1
                },
                new S.Fonts(
                    new S.Font(
                        new S.FontSize
                        {
                            Val = 11
                        },
                        new S.FontName
                        {
                            Val = "Calibri"
                        }))
                {
                    Count = 1
                },
                new S.Fills(new S.Fill())
                {
                    Count = 1
                },
                new S.Borders(new S.Border())
                {
                    Count = 1
                },
                new S.CellFormats(
                    new S.CellFormat(),
                    new S.CellFormat
                    {
                        NumberFormatId = 164,
                        ApplyNumberFormat = true
                    })
                {
                    Count = 2
                });

            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var rows = cells.Select((_, index) => new S.Row(_)
            {
                RowIndex = (uint) index + 1
            });
            worksheetPart.Worksheet = new();
            if (columnWidth is { } width)
            {
                worksheetPart.Worksheet.Append(
                    new S.Columns(
                        new S.Column
                        {
                            Min = 1,
                            Max = 1,
                            Width = width,
                            CustomWidth = true
                        }));
            }

            worksheetPart.Worksheet.Append(new S.SheetData(rows));
            workbookPart.Workbook = new(
                new S.WorkbookProperties
                {
                    Date1904 = date1904
                },
                new S.Sheets(
                    new S.Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = "Sheet1"
                    }));
        }

        stream.Position = 0;
        return stream;
    }
}
