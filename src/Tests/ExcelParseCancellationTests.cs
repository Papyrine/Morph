using static ParseCancellationTests;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A workbook's parse checks its cancellation before it starts, before each sheet, whose XML the SDK
/// loads as the sheet is reached, and at each row of the sheet's first walk and of its grid, so a
/// large workbook stops part way through being read rather than once it has been. Each conversion
/// that takes a cancellation hands it to the parse.
/// </summary>
public class ExcelParseCancellationTests
{
    [Test]
    public async Task A_cancelled_parse_reads_nothing()
    {
        using var stream = new WatchedStream(Workbook(TextRows(10)));

        await Assert.That(() => new ExcelDocument(stream, null, null, null, Cancelled()))
            .Throws<OperationCanceledException>();
        await Assert.That(stream.Reads).IsEqualTo(0);
    }

    [Test]
    [Arguments("excel-document")]
    [Arguments("html")]
    [Arguments("html-stream")]
    [Arguments("markdown")]
    [Arguments("markdown-stream")]
    [Arguments("pdf")]
    [Arguments("images")]
    [Arguments("image-files")]
    public async Task A_conversion_cancelled_as_its_package_is_read_stops_in_the_parse(string conversion)
    {
        // Cancelled once the parse has started, by its first read of the package: a conversion whose
        // parse did not have the cancellation would read the whole workbook and stop after it, in the
        // export or the layout.
        using var source = new CancelSource();
        using var stream = new WatchedStream(Workbook(TextRows(10)))
        {
            AfterRead = source.Cancel
        };

        var exception = await Assert.That(() => ConvertWith(conversion, stream, source.Token))
            .Throws<OperationCanceledException>();
        await Assert.That(exception!.StackTrace).Contains(nameof(SpreadsheetParser));
    }

    static void ConvertWith(string conversion, Stream xlsx, Cancel cancel)
    {
        switch (conversion)
        {
            case "excel-document":
                _ = new ExcelDocument(xlsx, null, null, null, cancel);
                break;
            case "html":
                ExcelConverter.ConvertToHtml(xlsx, cancel: cancel);
                break;
            case "html-stream":
                ExcelConverter.ConvertToHtml(xlsx, Stream.Null, cancel: cancel);
                break;
            case "markdown":
                ExcelConverter.ConvertToMarkdown(xlsx, cancel: cancel);
                break;
            case "markdown-stream":
                ExcelConverter.ConvertToMarkdown(xlsx, Stream.Null, cancel: cancel);
                break;
            case "pdf":
                PdfExcelConverter.ConvertToPdf(xlsx, null, cancel);
                break;
            case "images":
                new SkiaExcelConverter().ConvertToImageData(xlsx, cancel: cancel);
                break;
            case "image-files":
                // Stopped in the parse, before any page is written or the directory made
                new SkiaExcelConverter().ConvertToImages(xlsx, Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString()), cancel: cancel);
                break;
            default:
                throw new ArgumentException(conversion);
        }
    }

    // Parsed from a package held open for editing, whose parts are read from the stream as they are
    // opened: the first sheet's XML is read as the parse reaches it, and that read cancels it. The
    // sheet has no rows to check, so what stops the parse is the check before the next sheet, whose
    // XML is then never loaded.
    [Test]
    public async Task A_parse_cancelled_as_a_sheet_is_read_stops_before_the_next_sheet()
    {
        var noise = Noise(1);
        var package = WorkbookOf($"<!--{noise}--><sheetData/>", $"<sheetData>{TextRows(1_000)}</sheetData>");
        using var source = new CancelSource();
        using var stream = new WatchedStream(package);
        stream.CancelOnReading(Offset(package, noise), source);
        using var document = SpreadsheetDocument.Open(
            stream,
            true,
            new()
            {
                AutoSave = false
            });
        var parser = new SpreadsheetParser(DefaultFontSettings.DefaultFont, cancel: source.Token);

        await Assert.That(() => parser.ParseWorkbook(document))
            .Throws<OperationCanceledException>();
        var sheets = document.WorkbookPart!.WorksheetParts
            .OrderBy(_ => _.Uri.OriginalString)
            .ToList();
        await Assert.That(sheets[0].IsRootElementLoaded).IsTrue();
        await Assert.That(sheets[1].IsRootElementLoaded).IsFalse();
    }

    // Cancelled as the grid formats its first date, by the culture the date is shown in: the sheet's
    // only check left is the one before each row of the grid.
    [Test]
    public async Task A_parse_cancelled_part_way_through_a_sheet_stops_at_the_next_row()
    {
        using var source = new CancelSource();
        using var stream = new MemoryStream(Workbook(DateRows(1_000)));
        var parser = new SpreadsheetParser(DefaultFontSettings.DefaultFont, culture: new CancellingCulture(source), cancel: source.Token);

        await Assert.That(() => parser.Parse(stream))
            .Throws<OperationCanceledException>();
    }

    // Cancelled as the sheet's XML is read, which the SDK loads whole. The first walk of the rows after
    // it, which numbers each row that does not say its number, stops at the first, leaving every row
    // unnumbered.
    [Test]
    public async Task A_parse_cancelled_as_a_sheet_is_read_stops_at_its_first_row()
    {
        var noise = Noise(1);
        var package = WorkbookOf($"<!--{noise}--><sheetData>{UnnumberedRows(1_000)}</sheetData>");
        using var source = new CancelSource();
        using var stream = new WatchedStream(package);
        stream.CancelOnReading(Offset(package, noise), source);
        using var document = SpreadsheetDocument.Open(
            stream,
            true,
            new()
            {
                AutoSave = false
            });
        var parser = new SpreadsheetParser(DefaultFontSettings.DefaultFont, cancel: source.Token);

        await Assert.That(() => parser.ParseWorkbook(document))
            .Throws<OperationCanceledException>();
        var rows = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<S.Row>().ToList();
        await Assert.That(rows.Count).IsEqualTo(1_000);
        await Assert.That(rows.All(_ => _.RowIndex == null)).IsTrue();
    }

    [Test]
    public async Task An_uncancelled_parse_reads_the_whole_workbook()
    {
        using var source = new CancelSource();
        using var stream = new MemoryStream(Workbook(TextRows(3), TextRows(5)));

        var markdown = new ExcelDocument(stream, null, null, null, source.Token).ExportToMarkdown();

        await Assert.That(markdown).Contains("Row 3:");
        await Assert.That(markdown).Contains("Row 5:");
    }

    const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    // Rows of text no two alike, so the sheet's XML compresses no smaller than its text.
    static string TextRows(int count)
    {
        var random = new Random(count);
        return string.Concat(
            Enumerable.Range(1, count)
                .Select(_ => $"<row r=\"{_}\"><c r=\"A{_}\" t=\"inlineStr\"><is><t>Row {_}: {random.Next():x8} {random.Next():x8}.</t></is></c></row>"));
    }

    // Rows that do not say their numbers, nor their cells their references: each is the one after the
    // last, as Excel reads them
    static string UnnumberedRows(int count) =>
        string.Concat(
            Enumerable.Range(1, count)
                .Select(_ => $"<row><c t=\"inlineStr\"><is><t>Row {_}</t></is></c></row>"));

    // Rows of a date each, shown in the system short date format, the one format that follows the
    // culture.
    static string DateRows(int count) =>
        string.Concat(
            Enumerable.Range(1, count)
                .Select(_ => $"<row r=\"{_}\"><c r=\"A{_}\" s=\"1\"><v>{45000 + _}</v></c></row>"));

    // A culture that cancels the parse when a cell asks it for its date format.
    sealed class CancellingCulture(CancelSource source) : CultureInfo("en-US")
    {
        public override DateTimeFormatInfo DateTimeFormat
        {
            get
            {
                source.Cancel();
                return base.DateTimeFormat;
            }
        }
    }

    // A workbook of a sheet for each of the given rows, the sheets' XML stored as it is
    static byte[] Workbook(params string[] sheets) =>
        Zip(Parts(sheets.Select(_ => $"<sheetData>{_}</sheetData>").ToArray()));

    static byte[] WorkbookOf(params string[] worksheets) =>
        Zip(Parts(worksheets));

    // Each sheet given as what its worksheet element holds
    static IEnumerable<(string Name, byte[] Content, CompressionLevel Compression)> Parts(string[] sheets)
    {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var numbers = Enumerable.Range(1, sheets.Length).ToList();
        yield return Xml(
            "[Content_Types].xml",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
             <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
             <Default Extension="xml" ContentType="application/xml"/>
             <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
             <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
             {string.Concat(numbers.Select(_ => $"<Override PartName=\"/xl/worksheets/sheet{_}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"))}
             </Types>
             """);
        yield return Xml(
            "_rels/.rels",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
             <Relationship Id="rIdWorkbook" Type="{relationships}/officeDocument" Target="xl/workbook.xml"/>
             </Relationships>
             """);
        yield return Xml(
            "xl/workbook.xml",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <workbook xmlns="{main}" xmlns:r="{relationships}">
             <sheets>{string.Concat(numbers.Select(_ => $"<sheet name=\"Sheet{_}\" sheetId=\"{_}\" r:id=\"rIdSheet{_}\"/>"))}</sheets>
             </workbook>
             """);
        yield return Xml(
            "xl/_rels/workbook.xml.rels",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
             <Relationship Id="rIdStyles" Type="{relationships}/styles" Target="styles.xml"/>
             {string.Concat(numbers.Select(_ => $"<Relationship Id=\"rIdSheet{_}\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet{_}.xml\"/>"))}
             </Relationships>
             """);
        // A second cell format, of built-in format 14: the system short date
        yield return Xml(
            "xl/styles.xml",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <styleSheet xmlns="{main}">
             <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
             <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
             <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
             <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
             <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
             </styleSheet>
             """);
        foreach (var number in numbers)
        {
            yield return StoredXml(
                $"xl/worksheets/sheet{number}.xml",
                $"""
                 <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                 <worksheet xmlns="{main}">{sheets[number - 1]}</worksheet>
                 """);
        }
    }
}
