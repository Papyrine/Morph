using static PixelProbe;

/// <summary>
/// Where a table's text, rules and shading start across the page, to the pixel of Word's 120-dpi grid, by
/// compatibility mode, border, alignment and anchor (<c>TableStyleParser.ResolveTableShifts</c>). Every
/// expected number was read off Word's XPS of the same table (2026-12-24).
/// </summary>
public class TablePlacementTests
{
    const string center = """<w:jc w:val="center"/>""";
    const string right = """<w:jc w:val="right"/>""";

    /// <summary>Mode 15 places the outer edge of the first and last rules.</summary>
    [Test]
    [Arguments(0, "", new[] {129d, 288}, new double[0])]
    [Arguments(4, "", new[] {129d, 288}, new[] {119d, 278, 453})]
    [Arguments(24, "", new[] {131d, 290}, new[] {120d, 278, 453})]
    [Arguments(0, center, new[] {352d, 511}, new double[0])]
    [Arguments(4, center, new[] {352d, 511}, new[] {342d, 501, 676})]
    [Arguments(24, center, new[] {352d, 511}, new[] {341d, 499, 674})]
    [Arguments(0, right, new[] {576d, 734}, new double[0])]
    [Arguments(4, right, new[] {575d, 734}, new[] {565d, 724, 899})]
    [Arguments(24, right, new[] {573d, 732}, new[] {562d, 720, 895})]
    public async Task Mode15_PlacesTheRulesOuterEdge(int border, string place, double[] texts, double[] rules)
    {
        var table = Table(border, place: place);
        await Assert.That(Texts(15, table)).IsEquivalentTo(texts);
        await Assert.That(Rules(15, table)).IsEquivalentTo(rules);
    }

    /// <summary>Mode 12 places the first cell's text, and lets a right-aligned table run past the margin.</summary>
    [Test]
    [Arguments(4, "", new[] {129d, 288}, new[] {119d, 278, 452})]
    [Arguments(24, center, new[] {352d, 511}, new[] {340d, 499, 674})]
    [Arguments(0, right, new[] {585d, 743}, new double[0])]
    [Arguments(4, right, new[] {585d, 743}, new[] {575d, 733, 908})]
    [Arguments(24, right, new[] {585d, 743}, new[] {573d, 731, 906})]
    public async Task Mode12_PlacesTheFirstCellsText(int border, string place, double[] texts, double[] rules)
    {
        var table = Table(border, place: place);
        await Assert.That(Texts(12, table)).IsEquivalentTo(texts);
        await Assert.That(Rules(12, table)).IsEquivalentTo(rules);
    }

    /// <summary>
    /// A right-aligned mode 12 table runs over by its first cell's LEFT margin, not its last one's right,
    /// and one at an indent of 0 hangs out by it.
    /// </summary>
    [Test]
    [Arguments(right, new[] {575d, 734}, new[] {570d, 728, 903})]
    [Arguments("""<w:tblInd w:w="0" w:type="dxa"/>""", new[] {120d, 279}, new[] {115d, 273, 448})]
    public async Task Mode12_GoesByTheLeftMargin(string place, double[] texts, double[] rules)
    {
        var table = Table(4, place: place, margins: (50, 200));
        await Assert.That(Texts(12, table)).IsEquivalentTo(texts);
        await Assert.That(Rules(12, table)).IsEquivalentTo(rules);
    }

    /// <summary>With no cell margin, half the rule stands between the text and the grid line instead.</summary>
    [Test]
    public async Task Mode12_WithNoMargin_HangsOutByHalfTheRule()
    {
        var table = Table(24, place: """<w:tblInd w:w="0" w:type="dxa"/>""", margins: (0, 0));

        await Assert.That(Texts(12, table)[0]).IsEqualTo(120);
        await Assert.That(Texts(15, table)[0]).IsEqualTo(125);
    }

    [Test]
    [Arguments(15, 4, "center", new[] {352d, 511}, new[] {342d, 501, 676})]
    [Arguments(15, 24, "center", new[] {352d, 511}, new[] {341d, 499, 674})]
    [Arguments(15, 4, "right", new[] {575d, 734}, new[] {565d, 724, 899})]
    [Arguments(15, 24, "right", new[] {573d, 732}, new[] {562d, 720, 895})]
    [Arguments(15, 4, "left", new[] {129d, 288}, new[] {119d, 278, 453})]
    [Arguments(15, 24, "left", new[] {131d, 290}, new[] {120d, 278, 453})]
    [Arguments(12, 4, "center", new[] {352d, 511}, new[] {342d, 501, 675})]
    [Arguments(12, 24, "center", new[] {352d, 511}, new[] {340d, 499, 673})]
    [Arguments(12, 4, "right", new[] {585d, 743}, new[] {575d, 734, 908})]
    [Arguments(12, 24, "right", new[] {585d, 743}, new[] {573d, 732, 906})]
    [Arguments(12, 4, "left", new[] {120d, 279}, new[] {110d, 269, 443})]
    [Arguments(12, 24, "left", new[] {120d, 279}, new[] {108d, 267, 441})]
    public async Task AFloatingTable_StandsAtTheSideItNames(int mode, int border, string side, double[] texts, double[] rules)
    {
        var table = Table(border, Floating($"""w:tblpXSpec="{side}" """));
        await Assert.That(Texts(mode, table)).IsEquivalentTo(texts);
        await Assert.That(Rules(mode, table)).IsEquivalentTo(rules);
    }

    /// <summary>Its page or its margins, whichever it is anchored to.</summary>
    [Test]
    [Arguments("page", "left", new[] {9d, 168})]
    [Arguments("page", "center", new[] {352d, 511})]
    [Arguments("text", "left", new[] {129d, 288})]
    public async Task AFloatingTablesSide_IsItsAnchors(string anchor, string side, double[] texts) =>
        await Assert.That(Texts(15, Table(4, Floating($"""w:tblpXSpec="{side}" """, anchor)))).IsEquivalentTo(texts);

    /// <summary>The outside of a page is its right on an odd one and its left on an even one.</summary>
    [Test]
    [Arguments("outside", 575d, 129d)]
    [Arguments("inside", 129d, 575d)]
    public async Task TheOutside_ChangesSidesFromPageToPage(string side, double odd, double even)
    {
        var table = Table(4, Floating($"""w:tblpXSpec="{side}" """));
        var texts = Texts(15, $"""{table}<w:p><w:r><w:br w:type="page"/></w:r></w:p>{table}""");

        await Assert.That(texts[0]).IsEqualTo(odd);
        await Assert.That(texts[2]).IsEqualTo(even);
    }

    /// <summary>
    /// The offset is a twip less than it says, a floating table's <c>w:jc</c> outranks it, and its indent
    /// counts in the older modes alone.
    /// </summary>
    [Test]
    [Arguments(15, 24, 1, "", new[] {131d, 290}, new[] {120d, 278, 453})]
    [Arguments(15, 24, 7, "", new[] {132d, 291}, new[] {121d, 279, 454})]
    [Arguments(15, 24, 301, "", new[] {156d, 315}, new[] {145d, 303, 478})]
    [Arguments(15, 24, -301, "", new[] {106d, 265}, new[] {95d, 253, 428})]
    [Arguments(12, 24, 2, "", new[] {120d, 279}, new[] {108d, 267, 441})]
    [Arguments(12, 24, 7, "", new[] {121d, 279}, new[] {109d, 268, 442})]
    [Arguments(12, 24, 301, "", new[] {145d, 304}, new[] {133d, 292, 466})]
    [Arguments(12, 24, -301, "", new[] {95d, 253}, new[] {83d, 242, 416})]
    [Arguments(15, 24, 301, right, new[] {573d, 732}, new[] {562d, 720, 895})]
    [Arguments(12, 24, 301, right, new[] {585d, 743}, new[] {573d, 732, 906})]
    [Arguments(15, 24, 301, """<w:tblInd w:w="200" w:type="dxa"/>""", new[] {156d, 315}, new[] {145d, 303, 478})]
    [Arguments(12, 24, 301, """<w:tblInd w:w="200" w:type="dxa"/>""", new[] {162d, 320}, new[] {150d, 308, 483})]
    public async Task AFloatingTable_StandsAtItsOffset(int mode, int border, int offset, string place, double[] texts, double[] rules)
    {
        var table = Table(border, Floating($"""w:tblpX="{offset}" """), place: place);
        await Assert.That(Texts(mode, table)).IsEquivalentTo(texts);
        await Assert.That(Rules(mode, table)).IsEquivalentTo(rules);
    }

    /// <summary>
    /// A table in a cell puts its first rule's outer edge where the cell's text starts, further in by its
    /// indent, in both modes, and draws that rule a pixel further in than its others.
    /// </summary>
    [Test]
    [Arguments(15, 4, "", 297, new[] {288d, 329, 371})]
    [Arguments(15, 4, """<w:tblInd w:w="100" w:type="dxa"/>""", 306, new[] {297d, 337, 379})]
    [Arguments(15, 24, "", 299, new[] {289d, 329, 371})]
    [Arguments(15, 24, """<w:tblInd w:w="100" w:type="dxa"/>""", 308, new[] {297d, 338, 379})]
    [Arguments(12, 4, "", 297, new[] {288d, 329, 371})]
    [Arguments(12, 24, "", 299, new[] {289d, 329, 371})]
    public async Task ATableInACell_StandsWhereTheCellsTextDoes(int mode, int border, string place, double text, double[] rules)
    {
        var inner = Table(border, place: place, width: """<w:tblW w:w="1000" w:type="dxa"/>""", columns: [500, 500]);
        var table = Table(4, inner: inner);

        await Assert.That(Texts(mode, table)).Contains(text);
        await Assert.That(Rules(mode, table).Where(_ => _ is > 280 and < 400)).IsEquivalentTo(rules);
    }

    /// <summary>
    /// The first row's rule places the table and no other row's does: a 6pt border on the second row's cell
    /// left Word's text at pixel 129, and one on the first row's moved every row's to 134.
    /// </summary>
    [Test]
    [Arguments(0, 134)]
    [Arguments(1, 129)]
    public async Task TheFirstRowsRule_PlacesTheTable(int ruled, double text)
    {
        var rows = Enumerable.Range(0, 3).Select(_ =>
            $"""
             <w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{(_ == ruled ? """<w:tcBorders><w:left w:val="single" w:sz="48" w:space="0" w:color="000000"/></w:tcBorders>""" : "")}</w:tcPr>
             {Line("H")}</w:tc></w:tr>
             """);
        var table =
            $"""
             <w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>
             <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>{string.Concat(rows)}</w:tbl>
             """;

        await Assert.That(Texts(15, table)).IsEquivalentTo([text, text, text]);
    }

    /// <summary>
    /// A cell's shading stops at its rules' inner faces, each put on a pixel by itself, while the rules go by
    /// their distance from the table's edge: at some widths a pixel of paper shows between the two.
    /// </summary>
    [Test]
    public async Task Shading_RunsBetweenTheRulesInnerFaces()
    {
        // The grid lines are at pixels 122.5, 281.08 and 455.83, and the 3pt rules reach 2.5 either side
        var fills = Fills(15, Table(24));

        await Assert.That(fills).IsEquivalentTo([(125d, 279d), (284d, 453d)]);
        await Assert.That(Rules(15, Table(24))).IsEquivalentTo([120d, 278d, 453d]);
    }

    /// <summary>
    /// A cell's text edge and the indent from it are each put on a pixel, and only then added up. labels/01's
    /// cells begin their text at pixel 136.58 of the page, and Word draws lines indented 95 and 101 twips
    /// (7.92 and 8.42 pixels) at 145 alike: the first comes to 144.5, which is pixel 144.
    /// </summary>
    [Test]
    [Arguments(0, 137)]
    [Arguments(95, 145)]
    [Arguments(101, 145)]
    [Arguments(103, 146)]
    public async Task ACellsEdgeAndItsIndent_AreEachOnAPixel(int indent, double text)
    {
        var line = Line("N", $"""<w:ind w:left="{indent}"/>""");
        var table = Table(place: """<w:tblInd w:w="-15" w:type="dxa"/>""", columns: [1365, 2422], margins: (15, 15), inner: line);

        await Assert.That(Texts(15, table, margin: 274)[1]).IsEqualTo(text);
    }

    /// <summary>
    /// The room a line is aligned in is a width in whole pixels, not what lies between its ends' pixels: a cell
    /// of 200.75 pixels from 220.58 is 201 from 221, and a right-aligned line in it ends at 422, not at the 421
    /// its right edge is nearest (letters/05, newsletters/02).
    /// </summary>
    [Test]
    public async Task ARightAlignedLineInACell_EndsItsRoundedWidthIn()
    {
        await Assert.That(Start(1207, 2409) - Start(1200, 2400)).IsEqualTo(2);

        static double Start(int first, int second) =>
            Texts(15, Table(columns: [first, second], margins: (0, 0), inner: Line("R", """<w:jc w:val="right"/>""")))[1];
    }

    /// <summary>
    /// cards/08's two cells are 630.5 and 630 pixels wide, 631 and 630 of them whole, and centre one text at
    /// pixels 181 and 810: 629 apart, though the cells are 630. A text an even number of pixels wide is 630.
    /// </summary>
    [Test]
    public async Task ACentredLineInACell_GoesByItsRoundedWidth()
    {
        var apart = new[] {"C", "Ca", "Car", "Card", "Cards"}.Select(Apart).Distinct().Order();

        await Assert.That(apart).IsEquivalentTo([629d, 630]);

        static double Apart(string text)
        {
            var line = Line(text, """<w:jc w:val="center"/>""");
            var cells = string.Concat(new[] {7566, 7560}.Select(_ => $"""<w:tc><w:tcPr><w:tcW w:w="{_}" w:type="dxa"/></w:tcPr>{line}</w:tc>"""));
            var texts = Texts(
                15,
                $"""
                 <w:tbl><w:tblPr><w:tblW w:w="15126" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
                 <w:tblGrid><w:gridCol w:w="7566"/><w:gridCol w:w="7560"/></w:tblGrid><w:tr>{cells}</w:tr></w:tbl>
                 """,
                margin: 357);
            return texts[1] - texts[0];
        }
    }
}
