using System.Security;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Which cells a conditional rule holds for. Every expectation is Excel's own (16.0 build 20625,
/// 2026-12-24), read over COM from these very workbooks: a rule's fill with <c>DisplayFormat</c>, an icon
/// or a stopped fill with Excel's filter by icon and by colour.
/// </summary>
public class ConditionalFormatTests
{
    // A row each from A1 down: a number, a text in quotes, TRUE or FALSE, an error, or nothing
    const string mixed = """ "apple" "Banana" 5 _ TRUE 10 #N/A -1 "5" "" 0 FALSE """;
    const string values = """ 5 1 9 9 3 7 7 2 8 4 "text" _ TRUE """;
    const string words = """ "an apple" "APPLE" "pear" 15 _ "" "  " #N/A TRUE "app*le" 0 """;

    [Test]
    [Arguments("1 2 3 4 5", "greaterThan", "3", "A4 A5")]
    [Arguments("1 2 3 4 5", "equal", "SUM(3,1)", "A4")]
    // Text is above every number and a logical above all text; a blank cell is 0, "" or FALSE
    [Arguments(mixed, "greaterThan", "3", "A1 A2 A3 A5 A6 A9 A10 A12")]
    [Arguments(mixed, "lessThan", "3", "A4 A8 A11")]
    [Arguments(mixed, "equal", "0", "A4 A11")]
    [Arguments(mixed, "notEqual", "0", "A1 A2 A3 A5 A6 A8 A9 A10 A12")]
    [Arguments(mixed, "equal", "\"APPLE\"", "A1")]
    [Arguments(mixed, "equal", "\"\"", "A4 A10")]
    [Arguments(mixed, "greaterThan", "\"apple\"", "A2 A5 A12")]
    [Arguments(mixed, "equal", "TRUE", "A5")]
    [Arguments(mixed, "equal", "5", "A3")]
    [Arguments(mixed, "equal", "\"5\"", "A9")]
    [Arguments(mixed, "equal", "#N/A", "")]
    [Arguments(mixed, "notEqual", "#N/A", "")]
    [Arguments(mixed, "between", "0|5", "A3 A4 A11")]
    [Arguments(mixed, "between", "5|0", "A3 A4 A11")]
    [Arguments(mixed, "notBetween", "5|0", "A1 A2 A5 A6 A8 A9 A10 A12")]
    [Arguments(mixed, "between", "0|\"b\"", "A1 A3 A4 A6 A9 A10 A11")]
    public async Task CellIs(string cells, string op, string formulas, string expected) =>
        await Assert.That(Filled(Column(cells), "A1:A13", $"""type="cellIs" operator="{op}" """, formulas.Split('|'))).IsEqualTo(expected);

    [Test]
    public async Task CellIs_ComparesWithACell()
    {
        await Assert.That(Filled(Column("1 2 3 4 5") + Cell("B1", "3"), "A1:A5", """type="cellIs" operator="greaterThan" """, ["$B$1"])).IsEqualTo("A4 A5");

        // A relative reference is another cell for each
        var beside = Column("1 2 3 4 5") + Column("5 1 5 1 5", 'B');
        await Assert.That(Filled(beside, "A1:A5", """type="cellIs" operator="greaterThan" """, ["B1"])).IsEqualTo("A2 A4");
    }

    // Written against the top-left of the box around all of the areas, wherever that is: A1 here,
    // though C5 is named first and holds the first cell of the first area
    [Test]
    public async Task ARuleOverSeveralAreas_ReadsItsFormulaFromTheirTopLeft()
    {
        var cells = Column("1 2 3") + Column("0 9 0", 'B') + Column("1 2 3", 'C', 5) + Column("9 0 0", 'D', 5);

        await Assert.That(Filled(cells, "C5:C7 A1:A3", """type="cellIs" operator="greaterThan" """, ["B1"])).IsEqualTo("A1 A3 C6 C7");
        await Assert.That(Filled(cells, "C5:C7 A1:A3", """type="expression" """, ["A1>B1"])).IsEqualTo("A1 A3 C6 C7");

        // The corner of the box need be in none of them
        await Assert.That(Filled(cells, "C1:C2 A5:A6 C5:C7", """type="expression" """, ["A1=2"])).IsEqualTo("C6");
    }

    [Test]
    [Arguments("""rank="2" """, "A3 A4")]
    // All that tie with the nth
    [Arguments("""rank="4" """, "A3 A4 A6 A7 A9")]
    [Arguments("""rank="2" bottom="1" """, "A2 A8")]
    [Arguments("""rank="25" percent="1" """, "A3 A4")]
    [Arguments("""rank="5" percent="1" """, "A3 A4")]
    [Arguments("""rank="25" percent="1" bottom="1" """, "A2 A8")]
    [Arguments("""rank="100" """, "A1 A2 A3 A4 A5 A6 A7 A8 A9 A10")]
    [Arguments("", "A1 A2 A3 A4 A5 A6 A7 A8 A9 A10")]
    public async Task TopAndBottom(string attributes, string expected) =>
        await Assert.That(Filled(Column(values), "A1:A13", $"""type="top10" {attributes}""")).IsEqualTo(expected);

    [Test]
    [Arguments(values, "", "A3 A4 A6 A7 A9")]
    [Arguments(values, """aboveAverage="0" """, "A1 A2 A5 A8 A10")]
    [Arguments("1 2 3 4 5", "", "A4 A5")]
    [Arguments("1 2 3 4 5", """equalAverage="1" """, "A3 A4 A5")]
    [Arguments("1 2 3 4 5", """aboveAverage="0" equalAverage="1" """, "A1 A2 A3")]
    // The deviation of the whole population, 3.94 here, where the sample's is 4.55
    [Arguments("0 10 5 9", """stdDev="1" """, "A2")]
    [Arguments("1 2 3 4 5 6 7 8 9 10", """stdDev="1" aboveAverage="0" """, "A1 A2")]
    [Arguments("0 0 0 0 0 0 0 0 0 10", """stdDev="2" """, "A10")]
    public async Task Average(string cells, string attributes, string expected) =>
        await Assert.That(Filled(Column(cells), "A1:A13", $"""type="aboveAverage" {attributes}""")).IsEqualTo(expected);

    // COUNTIF's idea of the same: 1 is the text 1, a* is any text starting with an a, but no text is a
    // logical, and a blank cell is neither repeated nor unique
    [Test]
    [Arguments("""type="duplicateValues" """, "A1 A2 A4 A5 A6 A9 A11 A13 A14 A15")]
    [Arguments("""type="uniqueValues" """, "A3 A10 A12 A16")]
    public async Task DuplicateAndUnique(string rule, string expected) =>
        await Assert.That(Filled(Column(""" "a" "A" "b" 1 "1" 1 _ _ TRUE "TRUE" TRUE "a " "a*" #N/A #N/A "x" """), "A1:A17", rule)).IsEqualTo(expected);

    [Test]
    public async Task DuplicateAndUnique_CountOverEveryArea()
    {
        var cells = Column("1 2") + Cell("B1", "1") + Column("2 3", 'C');

        await Assert.That(Filled(cells, "A1:A2 C1:C2", """type="duplicateValues" """)).IsEqualTo("A2 C1");
        await Assert.That(Filled(cells, "A1:A2 C1:C2", """type="uniqueValues" """)).IsEqualTo("A1 C2");
    }

    // The formula decides, whatever the text attribute says, and with none nothing does
    [Test]
    [Arguments("""type="containsText" operator="containsText" text="apple" """, """NOT(ISERROR(SEARCH("apple",A1)))""", "A1 A2")]
    [Arguments("""type="containsText" operator="containsText" text="apple" """, """NOT(ISERROR(SEARCH("pear",A1)))""", "A3")]
    [Arguments("""type="containsText" operator="containsText" text="apple" """, null, "")]
    [Arguments("""type="containsText" operator="containsText" text="1" """, """NOT(ISERROR(SEARCH("1",A1)))""", "A4")]
    [Arguments("""type="notContainsText" operator="notContains" text="apple" """, """ISERROR(SEARCH("apple",A1))""", "A3 A4 A5 A6 A7 A8 A9 A10 A11")]
    [Arguments("""type="beginsWith" operator="beginsWith" text="app" """, """LEFT(A1,LEN("app"))="app" """, "A2 A10")]
    [Arguments("""type="endsWith" operator="endsWith" text="le" """, """RIGHT(A1,LEN("le"))="le" """, "A1 A2 A10")]
    [Arguments("""type="containsBlanks" """, "LEN(TRIM(A1))=0", "A5 A6 A7")]
    [Arguments("""type="notContainsBlanks" """, "LEN(TRIM(A1))>0", "A1 A2 A3 A4 A8 A9 A10 A11")]
    [Arguments("""type="containsErrors" """, "ISERROR(A1)", "A8")]
    [Arguments("""type="notContainsErrors" """, "NOT(ISERROR(A1))", "A1 A2 A3 A4 A5 A6 A7 A9 A10 A11")]
    public async Task TextBlanksAndErrors(string rule, string? formula, string expected) =>
        await Assert.That(Filled(Column(words), "A1:A11", rule, formula == null ? [] : [formula])).IsEqualTo(expected);

    // As an array formula, which SUM over a comparison needs
    [Test]
    public async Task AnExpression_IsAnArrayFormula() =>
        await Assert.That(Filled(Column("1 2 3") + Column("1 2 2", 'B'), "A1:A3", """type="expression" """, ["SUM(($B$1:$B$3=2)*1)=A1"])).IsEqualTo("A2");

    [Test]
    [Arguments("A:A", "A2 A3")]
    [Arguments("2:3", "A2 A3")]
    public async Task WholeColumnsAndRows(string areas, string expected) =>
        await Assert.That(Filled(Column("1 2 3"), areas, """type="cellIs" operator="greaterThan" """, ["1"])).IsEqualTo(expected);

    const string stop = """<cfRule type="cellIs" operator="greaterThan" priority="1" stopIfTrue="1"><formula>3</formula></cfRule>""";
    const string fill = """<cfRule type="expression" dxfId="0" priority="2"><formula>TRUE</formula></cfRule>""";

    // A rule that stops keeps those under it from the cells it holds for, with no format of its own and
    // from another block as well, and none above it
    [Test]
    public async Task StopIfTrue_KeepsLowerRulesOut()
    {
        var cells = Column("1 2 3 4 5");

        await Assert.That(Filled(cells, Block("A1:A5", stop + fill))).IsEqualTo("A1 A2 A3");
        await Assert.That(Filled(cells, Block("A1:A5", fill + stop))).IsEqualTo("A1 A2 A3");
        await Assert.That(Filled(cells, Block("A1:A9", fill) + Block("A2:A5", stop))).IsEqualTo("A1 A2 A3");
        await Assert.That(Filled(cells, Block("A1:A5", stop.Replace("priority=\"1\"", "priority=\"3\"") + fill))).IsEqualTo("A1 A2 A3 A4 A5");
        await Assert.That(Filled(cells, Block("A1:A5", stop.Replace(" stopIfTrue=\"1\"", "") + fill))).IsEqualTo("A1 A2 A3 A4 A5");
    }

    [Test]
    public async Task StopIfTrue_KeepsIconsBarsAndScalesOut()
    {
        var cells = Column("1 2 3 4 5");
        const string icons = """<cfRule type="iconSet" priority="2"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>""";
        const string bars = """<cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>""";
        const string scale = """<cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF000000"/></colorScale></cfRule>""";

        await Assert.That(Icons(cells, Block("A1:A5", stop + icons))).IsEqualTo("0 0 1 - -");
        await Assert.That(Look(cells, Block("A1:A5", stop + bars), _ => _.Properties.DataBar != null)).IsEqualTo("A1 A2 A3");
        await Assert.That(Look(cells, Block("A1:A5", stop + scale), _ => _.Properties.BackgroundColorHex != null)).IsEqualTo("A1 A2 A3");
    }

    // 1 to 9 and 1000: a third of them stand under 4, though a third of the way to 1000 is over 300
    [Test]
    [Arguments("percentile", "33", "percentile", "67", "0 0 0 1 1 1 1 2 2 2")]
    [Arguments("percentile", "50", "percentile", "90", "0 0 0 0 0 1 1 1 1 2")]
    [Arguments("percent", "33", "percent", "67", "0 0 0 0 0 0 0 0 0 2")]
    [Arguments("formula", "$C$1", "num", "$C$2", "0 0 0 1 1 1 2 2 2 2")]
    public async Task IconThresholds(string firstType, string first, string secondType, string second, string expected)
    {
        var rule =
            $"""
             <cfRule type="iconSet" priority="1">
               <iconSet iconSet="3Arrows">
                 <cfvo type="percent" val="0"/>
                 <cfvo type="{firstType}" val="{first}"/>
                 <cfvo type="{secondType}" val="{second}"/>
               </iconSet>
             </cfRule>
             """;

        await Assert.That(Icons(Column("1 2 3 4 5 6 7 8 9 1000") + Column("4 7", 'C'), Block("A1:A10", rule))).IsEqualTo(expected);
    }

    [Test]
    [Arguments("1 2 3 4 5 6 7 8 9 1000", """<cfvo type="percentile" val="10"/><cfvo type="percentile" val="90"/>""", "000000 000000 020202 050505 070707 090909 0C0C0C 0E0E0E 111111 FFFFFF")]
    [Arguments("1 2 3 4 5", """<cfvo type="formula" val="$C$1"/><cfvo type="num" val="$C$2"/>""", "000000 000000 7F7F7F FFFFFF FFFFFF")]
    // The lesser stop first, whichever is stated first
    [Arguments("1 2 3 4 5", """<cfvo type="num" val="5"/><cfvo type="num" val="1"/>""", "000000 3F3F3F 7F7F7F BFBFBF FFFFFF")]
    [Arguments("3 3 3", """<cfvo type="min"/><cfvo type="max"/>""", "FFFFFF FFFFFF FFFFFF")]
    public async Task ScaleStops(string cells, string ends, string expected)
    {
        var rule = $"""<cfRule type="colorScale" priority="1"><colorScale>{ends}<color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>""";
        var table = Table(Column(cells) + Column("2 4", 'C'), Block("A1:A10", rule));

        await Assert.That(string.Join(' ', table.Rows.Select(_ => _.Cells[0].Properties.BackgroundColorHex).OfType<string>())).IsEqualTo(expected);
    }

    static string Filled(string cells, string areas, string rule, params string[] formulas) =>
        Filled(cells, Block(areas, $"""<cfRule dxfId="0" priority="1" {rule}>{string.Concat(formulas.Select(_ => $"<formula>{SecurityElement.Escape(_.Trim())}</formula>"))}</cfRule>"""));

    static string Filled(string cells, string rules) =>
        Look(cells, rules, _ => _.Properties.BackgroundColorHex == "FF0000");

    // The cells of the sheet that look so, row by row
    static string Look(string cells, string rules, Func<TableCell, bool> look)
    {
        List<string> found = [];
        var table = Table(cells, rules);
        for (var row = 0; row < table.Rows.Count; row++)
        {
            var column = 1;
            foreach (var cell in table.Rows[row].Cells)
            {
                if (look(cell))
                {
                    found.Add(CellReference.Format(column, row + 1));
                }

                column += cell.Properties.GridSpan;
            }
        }

        return string.Join(' ', found
            .OrderBy(CellReference.ColumnOf)
            .ThenBy(CellReference.RowOf));
    }

    static string Icons(string cells, string rules) =>
        string.Join(' ', Table(cells, rules).Rows.Select(_ => _.Cells[0].Properties.Icon is { } icon ? icon.Id.ToString(CultureInfo.InvariantCulture) : "-"));

    static string Block(string areas, string rules) =>
        $"""<conditionalFormatting sqref="{areas}">{rules}</conditionalFormatting>""";

    static string Column(string cells, char column = 'A', int row = 1) =>
        string.Concat(
            Regex.Matches(cells, "\"[^\"]*\"|\\S+")
                .Select((_, index) => Cell($"{column}{row + index}", _.Value)));

    static string Cell(string reference, string value) =>
        value switch
        {
            "_" => $"""<c r="{reference}"/>""",
            "TRUE" => $"""<c r="{reference}" t="b"><v>1</v></c>""",
            "FALSE" => $"""<c r="{reference}" t="b"><v>0</v></c>""",
            ['#', ..] => $"""<c r="{reference}" t="e"><v>{value}</v></c>""",
            ['"', ..] => $"""<c r="{reference}" t="inlineStr"><is><t xml:space="preserve">{value[1..^1]}</t></is></c>""",
            _ => $"""<c r="{reference}"><v>{value}</v></c>"""
        };

    static TableElement Table(string cells, string rules)
    {
        // Rows in order, each with its cells in order, as a sheet has to hold them
        var rows = Regex.Matches(cells, """<c r="([A-Z]+)(\d+)".*?(?:/>|</c>)""")
            .GroupBy(_ => int.Parse(_.Groups[2].Value, CultureInfo.InvariantCulture))
            .OrderBy(_ => _.Key)
            .Select(_ => $"""<row r="{_.Key}">{string.Concat(_.OrderBy(cell => cell.Groups[1].Value).Select(cell => cell.Value))}</row>""");

        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new(new S.Sheets(new S.Sheet
            {
                Id = "rId1",
                SheetId = 1,
                Name = "Sheet1"
            }));
            workbookPart.AddNewPart<WorkbookStylesPart>("rId2").Stylesheet = new(
                $"""<styleSheet xmlns="{main}"><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs></styleSheet>""");
            workbookPart.AddNewPart<WorksheetPart>("rId1").Worksheet = new(
                $"""<worksheet xmlns="{main}"><sheetData>{string.Concat(rows)}</sheetData>{rules}</worksheet>""");
        }

        stream.Position = 0;
        return ExcelConverter.Parse(stream, null, ProjectFonts.Directory, useLetterPageSize: false, onePagePerSheet: false)
            .Elements.OfType<TableElement>().Single();
    }
}
