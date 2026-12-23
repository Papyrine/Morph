using S = DocumentFormat.OpenXml.Spreadsheet;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;

/// <summary>
/// Where a sheet's own settings divide its pages: page breaks put in by hand, a print area of several
/// ranges, and the rows printed at the top of each page. How Excel reads them is probed over COM
/// (16.0 build 20625, 2026-12-24) from <c>HPageBreaks</c>, <c>VPageBreaks</c> and
/// <c>PageSetup.PrintArea</c>, which it answers without a printer; the pages themselves need one.
/// </summary>
public class PrintSettingsTests
{
    const string fitToPage = """<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>""";
    const string breakAfterRow3 = """<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>""";
    const string breakAfterColumnB = """<colBreaks count="1" manualBreakCount="1"><brk id="2" max="1048575" man="1"/></colBreaks>""";

    [Test]
    public async Task ABreakAfterARow_StartsAPage() =>
        await Assert.That(Pages(Sheet(5, 2, after: breakAfterRow3)))
            .IsEqualTo("""
                A1 B1 A2 B2 A3 B3
                A4 B4 A5 B5
                """);

    [Test]
    public async Task ABreakAfterAColumn_StartsAPage() =>
        await Assert.That(Pages(Sheet(2, 3, after: breakAfterColumnB)))
            .IsEqualTo("""
                A1 B1 A2 B2
                C1 C2
                """);

    // Down the rows of the first columns, then down those of the next
    [Test]
    public async Task BreaksBothWays() =>
        await Assert.That(Pages(Sheet(4, 3, after: breakAfterRow3 + breakAfterColumnB)))
            .IsEqualTo("""
                A1 B1 A2 B2 A3 B3
                A4 B4
                C1 C2 C3
                C4
                """);

    // Excel lists only the breaks across the way that is left to it: with both 1, or 2, none
    [Test]
    [Arguments("", "A1 B1 C1 A2 B2 C2 A3 B3 C3 A4 B4 C4")]
    [Arguments("""fitToHeight="0" """, "A1 B1 C1 A2 B2 C2 A3 B3 C3\nA4 B4 C4")]
    [Arguments("""fitToWidth="0" """, "A1 B1 A2 B2 A3 B3 A4 B4\nC1 C2 C3 C4")]
    [Arguments("""fitToWidth="2" fitToHeight="2" """, "A1 B1 C1 A2 B2 C2 A3 B3 C3 A4 B4 C4")]
    public async Task ASheetFittedToPages_TakesNoBreakTheWayItIsFitted(string setup, string expected) =>
        await Assert.That(Pages(Sheet(4, 3, fitToPage, $"<pageSetup {setup}/>" + breakAfterRow3 + breakAfterColumnB)))
            .IsEqualTo(expected);

    [Test]
    // Where Excel itself last broke the page, which it works out again
    [Arguments("""<brk id="3" max="16383"/>""")]
    // Before the first row, and after the last
    [Arguments("""<brk id="0" max="16383" man="1"/>""")]
    [Arguments("""<brk id="5" max="16383" man="1"/>""")]
    [Arguments("""<brk id="30" max="16383" man="1"/>""")]
    // Of columns U to AE alone, where another print area was
    [Arguments("""<brk id="3" min="20" max="30" man="1"/>""")]
    public async Task ABreakThatDividesNothing(string pageBreak) =>
        await Assert.That(Pages(Sheet(5, 2, after: $"<rowBreaks>{pageBreak}</rowBreaks>")))
            .IsEqualTo("A1 B1 A2 B2 A3 B3 A4 B4 A5 B5");

    // Rows 1 to 3 print nothing, so the break after them has no page to end
    [Test]
    public async Task ABreakAfterHiddenRows_LeavesNoEmptyPage()
    {
        var sheet = Sheet(5, 1, after: breakAfterRow3)
            .Replace("<row r=\"1\"", "<row hidden=\"1\" r=\"1\"")
            .Replace("<row r=\"2\"", "<row hidden=\"1\" r=\"2\"")
            .Replace("<row r=\"3\"", "<row hidden=\"1\" r=\"3\"");

        await Assert.That(Pages(sheet)).IsEqualTo("A4 A5");
    }

    // Drawn whole, a sheet has no pages to divide
    [Test]
    public async Task ASheetDrawnWhole_TakesNoBreak()
    {
        using var stream = Workbook(Sheet(5, 2, after: breakAfterRow3 + breakAfterColumnB), "");

        await Assert.That(Text(Layout(stream, onePagePerSheet: true))).IsEqualTo("A1 B1 A2 B2 A3 B3 A4 B4 A5 B5");
    }

    // The text is not on pages, so a break does not part the table there
    [Test]
    public async Task ABreak_LeavesOneTableInTheText()
    {
        using var stream = Workbook(Sheet(5, 2, after: breakAfterRow3), "");

        await Assert.That(Parse(stream, false).Elements.OfType<TableElement>().Count()).IsEqualTo(1);
    }

    [Test]
    [Arguments("Sheet1!$A$1:$B$2,Sheet1!$A$8:$B$9", "A1 B1 A2 B2\nA8 B8 A9 B9")]
    // In the order they are named, one twice if it is named twice
    [Arguments("Sheet1!$A$8:$B$8,Sheet1!$A$1:$A$2,Sheet1!$A$1:$B$1", "A8 B8\nA1 A2\nA1 B1")]
    [Arguments("Sheet1!$A$1,Sheet1!$B$9", "A1\nB9")]
    [Arguments("Sheet1!$B:$B,Sheet1!$2:$2", "B1 B2 B3 B4 B5 B6 B7 B8 B9\nA2 B2 C2")]
    public async Task EveryRangeOfThePrintArea_HasPagesOfItsOwn(string area, string expected) =>
        await Assert.That(Pages(Sheet(9, 3), Name("Print_Area", area))).IsEqualTo(expected);

    // A comma in the sheet's own name divides nothing
    [Test]
    [Arguments("'Sheet1'!$A$1:$B$2,'Sheet1'!$A$8:$B$9")]
    [Arguments("'a,b''c,d'!$A$1:$B$2,'a,b''c,d'!$A$8:$B$9")]
    public async Task APrintAreaOfAQuotedSheet(string area) =>
        await Assert.That(CellReference.ParseAreas(area).Select(_ => _.FirstRow)).IsEquivalentTo([1, 8]);

    [Test]
    public async Task ABreak_DividesEachRangeItCrosses() =>
        await Assert.That(Pages(
                Sheet(9, 2, after: """<rowBreaks><brk id="2" max="1" man="1"/><brk id="8" max="1" man="1"/></rowBreaks>"""),
                Name("Print_Area", "Sheet1!$A$1:$B$4,Sheet1!$A$7:$B$9")))
            .IsEqualTo("""
                A1 B1 A2 B2
                A3 B3 A4 B4
                A7 B7 A8 B8
                A9 B9
                """);

    // One zoom a sheet, the one its widest range needs
    [Test]
    public async Task TheRangesOfAFittedSheet_PrintAtOneScale()
    {
        using var stream = Workbook(
            fitToPage + """<cols><col min="1" max="6" width="40" customWidth="1"/></cols>""" + Rows(9, 6),
            Name("Print_Area", "Sheet1!$A$1:$B$2,Sheet1!$A$8:$F$9"));
        var tables = Parse(stream, false).Elements.OfType<TableElement>().ToList();

        await Assert.That(tables[0].Properties.GridColumnWidths![0]).IsEqualTo(tables[1].Properties.GridColumnWidths![0]);
    }

    [Test]
    // The title row stands above the area, so it heads its first page too
    [Arguments("$1:$1", "A1 B1 A5 B5 A6 B6 A7 B7 A8 B8")]
    [Arguments("$1:$2", "A1 B1 A2 B2 A5 B5 A6 B6 A7 B7 A8 B8")]
    // Part of it does
    [Arguments("$4:$5", "A4 B4 A5 B5 A6 B6 A7 B7 A8 B8")]
    // Below the area it comes after every page there is
    [Arguments("$9:$9", "A5 B5 A6 B6 A7 B7 A8 B8")]
    public async Task TitleRowsOutsideThePrintArea(string titles, string expected) =>
        await Assert.That(Pages(Sheet(9, 3), Name("Print_Area", "Sheet1!$A$5:$B$8") + Name("Print_Titles", $"Sheet1!{titles}")))
            .IsEqualTo(expected);

    [Test]
    public async Task TitleRowsOutsideThePrintArea_HeadEveryPage() =>
        await Assert.That(Pages(
                Sheet(9, 2, after: """<rowBreaks><brk id="6" max="16383" man="1"/></rowBreaks>"""),
                Name("Print_Area", "Sheet1!$A$5:$B$6,Sheet1!$A$8:$A$8,Sheet1!$A$6:$A$7") + Name("Print_Titles", "Sheet1!$1:$1")))
            .IsEqualTo("""
                A1 B1 A5 B5 A6 B6
                A1 A8
                A1 A6
                A1 A7
                """);

    // Nearly every template's column headings stand under a banner: they head the pages after their own
    [Test]
    public async Task TitleRowsBelowTheFirst_HeadThePagesAfterTheirs() =>
        await Assert.That(Pages(
                Sheet(7, 1, after: """<rowBreaks><brk id="1" max="16383" man="1"/><brk id="4" max="16383" man="1"/><brk id="6" max="16383" man="1"/></rowBreaks>"""),
                Name("Print_Titles", "Sheet1!$2:$3")))
            .IsEqualTo("""
                A1
                A2 A3 A4
                A2 A3 A5 A6
                A2 A3 A7
                """);

    // The rule under the headings, which the row beneath draws over its own fill, is under them on
    // every page
    [Test]
    public async Task TitleRows_KeepTheRuleUnderThem()
    {
        using var stream = Workbook(
            Sheet(5, 1, after: breakAfterRow3).Replace("<c r=\"A1\"", "<c s=\"1\" r=\"A1\""),
            Name("Print_Titles", "Sheet1!$1:$1"),
            styles: """
                <fonts count="1"><font/></fonts><fills count="1"><fill/></fills>
                <borders count="2"><border/><border><left/><right/><top/><bottom style="thick"><color rgb="FFFF0000"/></bottom></border></borders>
                <cellXfs count="2"><xf/><xf borderId="1" applyBorder="1"/></cellXfs>
                """);
        var pages = Layout(stream, false).Pages;

        foreach (var page in pages)
        {
            var tops = page.Items.OfType<PlacedTableRow>().Select(_ => _.Cells.Single().Borders?.Top.ColorHex);
            await Assert.That(tops.ElementAt(1)).IsEqualTo("FF0000");
        }

        await Assert.That(pages.Count).IsEqualTo(2);
    }

    // A merge in the title rows comes with them
    [Test]
    public async Task TitleRowsOutsideThePrintArea_KeepTheirMerges()
    {
        using var stream = Workbook(
            Sheet(9, 3, after: """<mergeCells><mergeCell ref="A1:C1"/></mergeCells>"""),
            Name("Print_Area", "Sheet1!$A$5:$B$8") + Name("Print_Titles", "Sheet1!$1:$1"));
        var table = Parse(stream, false).Elements.OfType<TableElement>().Single();

        await Assert.That(table.Rows[0].Cells.Single().Properties.GridSpan).IsEqualTo(2);
    }

    // Title rows with no room under them for a row of the sheet would send every one off the paper
    [Test]
    public async Task TitleRowsThatFillThePage_AreNotRepeated()
    {
        var rows = string.Concat(Enumerable.Range(1, 9).Select(_ => $"""<row r="{_}" ht="{(_ == 1 ? 400 : 100)}" customHeight="1"><c r="A{_}" t="inlineStr"><is><t>A{_}</t></is></c></row>"""));
        var pages = Pages($"<sheetData>{rows}</sheetData>", Name("Print_Area", "Sheet1!$A$5:$A$8") + Name("Print_Titles", "Sheet1!$1:$1"));

        await Assert.That(pages).IsEqualTo("A5 A6 A7 A8");
    }

    // A picture over the area stands under the title rows, where its cells are, and one over the title
    // rows with them
    [Test]
    public async Task TitleRowsOutsideThePrintArea_MoveTheDrawingsWithTheCells()
    {
        using var stream = Workbook(
            Rows(9, 2),
            Name("Print_Area", "Sheet1!$A$5:$B$8") + Name("Print_Titles", "Sheet1!$2:$2"),
            [Shape(1), Shape(5)]);
        var page = Layout(stream, false).Pages.Single();
        var rows = page.Items.OfType<PlacedTableRow>().ToList();
        var shapes = page.Items.OfType<PlacedClipGroup>().Select(_ => _.Items.Single().Y).Order().ToList();

        await Assert.That(shapes.Count).IsEqualTo(2);
        await Assert.That(shapes[0]).IsEqualTo(rows[0].Y).Within(0.01f);
        // Row 6 is the third drawn, after 2 and 5
        await Assert.That(shapes[1]).IsEqualTo(rows[2].Y).Within(0.01f);
    }

    // Each picture prints with the range it stands over and in no other
    [Test]
    public async Task ADrawing_IsOfTheRangeItStandsOver()
    {
        using var stream = Workbook(Rows(9, 2), Name("Print_Area", "Sheet1!$A$1:$B$2,Sheet1!$A$8:$B$9"), [Shape(7)]);
        var elements = Parse(stream, false).Elements;

        await Assert.That(elements.OfType<FloatingShapeElement>().Count()).IsEqualTo(1);
        await Assert.That(elements.ToList().FindIndex(_ => _ is FloatingShapeElement))
            .IsGreaterThan(elements.ToList().FindIndex(_ => _ is TableElement));
    }

    // What each page prints, a line to a page, in the order the cells are drawn
    static string Pages(string sheet, string names = "")
    {
        using var stream = Workbook(sheet, names);
        return Text(Layout(stream, false));
    }

    static string Text(LaidOutDocument laidOut) =>
        string.Join(
            '\n',
            laidOut.Pages.Select(page =>
                string.Join(
                    ' ',
                    page.Items
                        .OfType<PlacedTableRow>()
                        .Where(_ => _.Height > 0)
                        .SelectMany(_ => _.Cells)
                        .SelectMany(_ => _.Content)
                        .OfType<PlacedLine>()
                        .Select(line => string.Concat(line.Runs.Select(_ => _.Text)))
                        .Where(_ => _.Length > 0))));

    static LaidOutDocument Layout(Stream stream, bool onePagePerSheet)
    {
        var document = Parse(stream, onePagePerSheet);
        return new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings);
    }

    static ParsedDocument Parse(Stream stream, bool onePagePerSheet) =>
        ExcelConverter.Parse(stream, null, null, useLetterPageSize: false, onePagePerSheet: onePagePerSheet);

    static string Sheet(int rows, int columns, string before = "", string after = "") =>
        before + Rows(rows, columns) + after;

    // Every cell says where it is
    static string Rows(int rows, int columns) =>
        $"<sheetData>{string.Concat(Enumerable.Range(1, rows).Select(row => Row(row, columns)))}</sheetData>";

    static string Row(int row, int columns) =>
        $"""<row r="{row}">{string.Concat(Enumerable.Range(1, columns).Select(_ => CellReference.Format(_, row)).Select(_ => $"""<c r="{_}" t="inlineStr"><is><t>{_}</t></is></c>"""))}</row>""";

    static string Name(string name, string value) =>
        $"""<definedName name="_xlnm.{name}" localSheetId="0">{value}</definedName>""";

    // A square over one cell of column A, its row counted from zero as an anchor counts
    static string Shape(int row) =>
        $"""
         <xdr:twoCellAnchor>
           <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
           <xdr:to><xdr:col>0</xdr:col><xdr:colOff>127000</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>127000</xdr:rowOff></xdr:to>
           <xdr:sp>
             <xdr:nvSpPr><xdr:cNvPr id="{row + 1}" name="Square"/><xdr:cNvSpPr/></xdr:nvSpPr>
             <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr>
           </xdr:sp>
           <xdr:clientData/>
         </xdr:twoCellAnchor>
         """;

    static MemoryStream Workbook(string sheet, string names, IReadOnlyList<string>? anchors = null, string styles = "")
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: true))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new($"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{sheet}</worksheet>""");
            if (styles.Length > 0)
            {
                workbookPart.AddNewPart<WorkbookStylesPart>().Stylesheet = new($"""<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{styles}</styleSheet>""");
            }

            if (anchors != null)
            {
                var drawings = worksheetPart.AddNewPart<DrawingsPart>();
                drawings.WorksheetDrawing = new XDR.WorksheetDrawing($"""<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{string.Concat(anchors)}</xdr:wsDr>""");
                worksheetPart.Worksheet.Append(new S.Drawing
                {
                    Id = worksheetPart.GetIdOfPart(drawings)
                });
            }

            workbookPart.Workbook = new(
                new S.Sheets(
                    new S.Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = "Sheet1"
                    }),
                new S.DefinedNames($"""<definedNames xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{names}</definedNames>"""));
        }

        stream.Position = 0;
        return stream;
    }
}
