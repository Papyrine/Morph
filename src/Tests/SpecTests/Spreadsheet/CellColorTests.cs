using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// The colours a cell's style comes to. Every expectation but a pattern's is Excel's own (16.0 build 20625,
/// 2026-12-24), read over COM with <c>DisplayFormat</c> from workbooks holding these very colours.
/// </summary>
public class CellColorTests
{
    // A palette of the workbook's own, no entry of it one of the default's
    static readonly string[] ownPalette = [.. Enumerable.Range(0, 64).Select(_ => $"{_:X2}{255 - _:X2}40")];

    [Test]
    [Arguments("""rgb="FF4472C4" """, 0, "4472C4")]
    [Arguments("""rgb="FF4472C4" """, 0.3999, "8EA9DB")]
    [Arguments("""rgb="FF4472C4" """, 0.7999, "D9E1F2")]
    [Arguments("""rgb="FF4472C4" """, -0.2499, "305496")]
    [Arguments("""rgb="FF4472C4" """, -0.5, "203764")]
    [Arguments("""rgb="FF7A3B10" """, 0.5, "E9945A")]
    [Arguments("""rgb="FF000000" """, 0.5, "808080")]
    [Arguments("""rgb="FFFFFFFF" """, -0.05, "F2F2F2")]
    [Arguments("""rgb="FFFFFFFF" """, 0.5, "FFFFFF")]
    [Arguments("""rgb="00F5F9FE" """, -0.1, "C7DEFA")]
    [Arguments("""indexed="10" """, 0.7999, "FFCCCC")]
    [Arguments("""indexed="22" """, -0.5, "606060")]
    [Arguments("""indexed="44" """, -0.2499, "3399FF")]
    // The window's background, which takes a tint, and its text, which takes none
    [Arguments("""indexed="65" """, 0, "FFFFFF")]
    [Arguments("""indexed="65" """, -0.2499, "BFBFBF")]
    [Arguments("""indexed="64" """, -0.5, "FFFFFF")]
    public async Task ATint_AppliesToAnyColour(string color, double tint, string expected) =>
        await Near(Fill($"""<patternFill patternType="solid"><fgColor {color} tint="{tint.ToString(CultureInfo.InvariantCulture)}"/><bgColor indexed="64"/></patternFill>"""), expected);

    [Test]
    [Arguments(0, 64)]
    [Arguments(2, 64)]
    [Arguments(10, 64)]
    [Arguments(63, 64)]
    // One that stops short leaves the rest as they were
    [Arguments(19, 20)]
    [Arguments(20, 20)]
    [Arguments(40, 20)]
    public async Task APaletteOfTheWorkbooksOwn(int index, int entries)
    {
        var expected = index < entries ? ownPalette[index] : IndexedPalette.Resolve((uint) index);

        await Assert.That(Fill($"""<patternFill patternType="solid"><fgColor indexed="{index}"/></patternFill>""", Palette(entries))).IsEqualTo(expected);
        await Assert.That(Resolved($"""<fonts count="1"><font><color indexed="{index}"/></font></fonts>""", Palette(entries)).ColorHex).IsEqualTo(expected);
        await Assert.That(Resolved(borders: $"""<border><left style="thin"><color indexed="{index}"/></left></border>""", colors: Palette(entries)).Borders.Left.ColorHex).IsEqualTo(expected);
    }

    // Nothing of the default palette is read through the workbook's own but the index
    [Test]
    public async Task TheAutomaticColours_AreInNoPalette()
    {
        await Assert.That(Resolved("""<fonts count="1"><font><color indexed="64"/></font></fonts>""", Palette(64)).ColorHex).IsNull();
        await Assert.That(Resolved("""<fonts count="1"><font><color indexed="65"/></font></fonts>""", Palette(64)).ColorHex).IsEqualTo("FFFFFF");
    }

    [Test]
    // Named for what they cover
    [Arguments("gray0625", "EFEF10")]
    [Arguments("gray125", "DFDF20")]
    [Arguments("lightGray", "BFBF40")]
    [Arguments("mediumGray", "808080")]
    [Arguments("darkGray", "4040BF")]
    // One line in four, or two
    [Arguments("lightUp", "BFBF40")]
    [Arguments("lightHorizontal", "BFBF40")]
    [Arguments("darkDown", "808080")]
    [Arguments("lightGrid", "8F8F70")]
    [Arguments("darkTrellis", "4040BF")]
    [Arguments("solid", "0000FF")]
    [Arguments("none", null)]
    public async Task APattern_IsItsTwoColoursMixed(string pattern, string? expected) =>
        await Assert.That(Fill($"""<patternFill patternType="{pattern}"><fgColor rgb="FF0000FF"/><bgColor rgb="FFFFFF00"/></patternFill>""")).IsEqualTo(expected);

    // Which colour is which, where a pattern leaves one out, as DisplayFormat gives them: black on white
    [Test]
    [Arguments("", "DFDFDF")]
    [Arguments("""<fgColor rgb="FF00FF00"/>""", "DFFFDF")]
    [Arguments("""<bgColor rgb="FF00FF00"/>""", "00DF00")]
    [Arguments("""<fgColor indexed="64"/><bgColor indexed="65"/>""", "DFDFDF")]
    [Arguments("""<fgColor indexed="64"/><bgColor indexed="64"/>""", "000000")]
    [Arguments("""<fgColor indexed="65"/><bgColor indexed="64"/>""", "202020")]
    [Arguments("""<fgColor rgb="FF0000FF"/><bgColor auto="1"/>""", "DFDFFF")]
    public async Task APattern_WithAColourLeftOut(string colours, string expected) =>
        await Assert.That(Fill($"""<patternFill patternType="gray125">{colours}</patternFill>""")).IsEqualTo(expected);

    // A solid fill is its foreground's, and white with none, though a background is stated
    [Test]
    [Arguments("")]
    [Arguments("""<bgColor rgb="FF00FF00"/>""")]
    [Arguments("""<fgColor auto="1"/><bgColor rgb="FF00FF00"/>""")]
    [Arguments("""<fgColor indexed="64"/><bgColor rgb="FF00FF00"/>""")]
    [Arguments("""<fgColor indexed="65"/><bgColor rgb="FF00FF00"/>""")]
    public async Task ASolidFill_WithNoForeground(string colours) =>
        await Assert.That(Fill($"""<patternFill patternType="solid">{colours}</patternFill>""")).IsEqualTo("FFFFFF");

    // With no pattern named there is no fill, whatever colours it holds
    [Test]
    public async Task AFillWithNoPattern_IsNone() =>
        await Assert.That(Fill("""<patternFill><fgColor rgb="FF00FF00"/><bgColor rgb="FF0000FF"/></patternFill>""")).IsNull();

    // A conditional rule's fill, and a table style's, are of the same colours
    [Test]
    [Arguments("""<patternFill patternType="gray0625"><fgColor rgb="FF0000FF"/><bgColor rgb="FFFFFF00"/></patternFill>""", "EFEF10")]
    [Arguments("""<patternFill><bgColor indexed="10" tint="0.7999"/></patternFill>""", "FFCCCC")]
    [Arguments("""<patternFill patternType="solid"><fgColor rgb="FF0000FF"/><bgColor rgb="FFFFFF00"/></patternFill>""", "FFFF00")]
    public async Task ARulesFill(string fill, string expected)
    {
        using var stream = Workbook(
            $"""<dxfs count="1"><dxf><fill>{fill}</fill></dxf></dxfs>""",
            """
            <row r="1"><c r="A1"><v>1</v></c></row>
            """,
            """<conditionalFormatting sqref="A1"><cfRule type="cellIs" operator="equal" dxfId="0" priority="1"><formula>1</formula></cfRule></conditionalFormatting>""");

        await Near(Cells(stream).Single().Properties.BackgroundColorHex, expected);
    }

    // Under General, text stands at the left, a number at the right, and a logical or an error midway
    // (ECMA-376 §18.18.40)
    [Test]
    [Arguments("""t="b"><v>1</v>""", nameof(TextAlignment.Center))]
    [Arguments("""t="e"><v>#N/A</v>""", nameof(TextAlignment.Center))]
    [Arguments("""><v>1</v>""", nameof(TextAlignment.Right))]
    [Arguments("""t="str"><f>"a"</f><v>a</v>""", nameof(TextAlignment.Left))]
    [Arguments("""t="inlineStr"><is><t>TRUE</t></is>""", nameof(TextAlignment.Left))]
    public async Task GeneralAlignment_IsByWhatTheCellHolds(string cell, string expected)
    {
        using var stream = Workbook("", $"""<row r="1"><c r="A1" {cell}</c></row>""");

        await Assert.That(Cells(stream).Single().Content.OfType<ParagraphElement>().Single().Properties.Alignment.ToString()).IsEqualTo(expected);
    }

    // A logical or an error too wide for its column is filled with # as a number is, however aligned, and
    // never runs on over its neighbours: Excel's Range.Text in columns set to these widths, which a file
    // states with five pixels of padding added
    [Test]
    [Arguments("""t="b"><v>1</v>""", 5, "", "TRUE")]
    [Arguments("""t="b"><v>1</v>""", 4, "", "###")]
    [Arguments("""t="b"><v>0</v>""", 3, "", "##")]
    [Arguments("""t="e"><v>#DIV/0!</v>""", 7, "", "#DIV/0!")]
    [Arguments("""t="e"><v>#DIV/0!</v>""", 6, "", "#####")]
    [Arguments("""t="b"><v>1</v>""", 4, """wrapText="1" """, "###")]
    [Arguments("""t="b"><v>1</v>""", 4, """horizontal="left" """, "###")]
    [Arguments("""t="b"><v>1</v>""", 4, """shrinkToFit="1" """, "TRUE")]
    public async Task ALogicalOrError_TooWideForItsColumn(string cell, int characters, string alignment, string expected)
    {
        using var stream = Workbook(
            $"""
             <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>
             <cellXfs count="2"><xf/><xf applyAlignment="1"><alignment {alignment}/></xf></cellXfs>
             """,
            $"""<row r="1"><c r="B1" s="1" {cell}</c><c r="D1"><v>1</v></c></row>""",
            before: $"""<cols><col min="1" max="3" width="{characters}.7109375" customWidth="1"/></cols>""");
        var shown = Cells(stream).Single(_ => Text(_).Length > 0 && Text(_) != "1");

        await Assert.That(Text(shown)).IsEqualTo(expected);
        await Assert.That(shown.Properties.GridSpan).IsEqualTo(1);
        await Assert.That(shown.Properties.ClipSpillLeftPoints + shown.Properties.ClipSpillRightPoints).IsEqualTo(0);
    }

    static string Text(TableCell cell) =>
        string.Concat(cell.Content.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Select(_ => _.Text));

    // Excel works a tint out in steps of its own, so a level or two either way is the same colour
    static async Task Near(string? actual, string expected)
    {
        await Assert.That(actual?.Length).IsEqualTo(6);
        for (var i = 0; i < 6; i += 2)
        {
            await Assert.That(int.Parse(actual.AsSpan(i, 2), NumberStyles.HexNumber))
                .IsEqualTo(int.Parse(expected.AsSpan(i, 2), NumberStyles.HexNumber))
                .Within(2)
                .Because($"{actual} against {expected}");
        }
    }

    static string Palette(int entries) =>
        $"""<colors><indexedColors>{string.Concat(ownPalette.Take(entries).Select(_ => $"""<rgbColor rgb="00{_}"/>"""))}</indexedColors></colors>""";

    static string? Fill(string fill, string colors = "") =>
        Resolved(fills: $"<fill>{fill}</fill>", colors: colors).BackgroundColorHex;

    static CellStyle Resolved(string fonts = """<fonts count="1"><font/></fonts>""", string colors = "", string fills = "<fill/>", string borders = "<border/>")
    {
        using var stream = Workbook(
            $"""
             {fonts}<fills count="1">{fills}</fills><borders count="1">{borders}</borders>
             <cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>{colors}
             """,
            "");
        using var document = SpreadsheetDocument.Open(stream, false);
        return new CellStyles(document.WorkbookPart!, null).Resolve(0);
    }

    static List<TableCell> Cells(Stream stream) =>
        [
            .. ExcelConverter.Parse(stream, null, ProjectFonts.Directory, useLetterPageSize: false, onePagePerSheet: false)
                .Elements
                .OfType<TableElement>()
                .Single()
                .Rows
                .Single()
                .Cells
        ];

    static MemoryStream Workbook(string styles, string rows, string after = "", string before = "")
    {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new(new S.Sheets(new S.Sheet
            {
                Id = "rId1",
                SheetId = 1,
                Name = "Sheet1"
            }));
            workbookPart.AddNewPart<WorkbookStylesPart>("rId2").Stylesheet = new($"""<styleSheet xmlns="{main}">{styles}</styleSheet>""");
            workbookPart.AddNewPart<WorksheetPart>("rId1").Worksheet = new($"""<worksheet xmlns="{main}">{before}<sheetData>{rows}</sheetData>{after}</worksheet>""");
        }

        stream.Position = 0;
        return stream;
    }
}
