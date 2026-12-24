/// <summary>
/// A shape in what the layout turns whole, here a cell whose text runs up it (<see cref="PlacedRotatedGroup"/>):
/// every painter turns it with that, however it draws it. ImageSharp's drew an inline group, a shape's contours
/// and a shape turned by itself as if nothing round them were turned.
/// </summary>
public class TurnedShapePaintTests
{
    static readonly Rgba32 red = new(255, 0, 0);
    static readonly Rgba32 blue = new(0, 0, 255);

    const string line = """<a:ln w="76200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>""";

    // Red to red, which has the shape placed as one that floats is, and not as a part of its group
    const string gradient = """<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FF0000"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>""";
    const string solid = """<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>""";

    // A cell 120pt wide and 240pt tall in the corner of the margins, 20pt in, of a shape of 100 by 40pt
    static ParsedDocument Document(string geometry, int turn, string fill)
    {
        const int emu = 12700;
        return RawDocx.Parse(RawDocx.Build(
            $"""
             <w:tbl><w:tblPr><w:tblW w:w="2400" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
             <w:tr><w:trPr><w:trHeight w:val="4800" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:textDirection w:val="btLr"/></w:tcPr>
             <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:drawing><wp:inline><wp:extent cx="{100 * emu}" cy="{40 * emu}"/><wp:docPr id="1" name="Shape"/>
             <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr>
             <a:xfrm rot="{turn * 60000}"><a:off x="0" y="0"/><a:ext cx="{100 * emu}" cy="{40 * emu}"/></a:xfrm><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>{fill}{line}
             </wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:tc></w:tr></w:tbl>
             <w:p/><w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>
             """));
    }

    [Test]
    [Arguments("rect", 0, solid)]
    [Arguments("ellipse", 0, solid)]
    [Arguments("hexagon", 0, solid)]
    [Arguments("rect", 0, gradient)]
    [Arguments("hexagon", 0, gradient)]
    [Arguments("rect", 180, gradient)]
    [Arguments("ellipse", 180, gradient)]
    [Arguments("hexagon", 180, gradient)]
    public async Task Every_painter_turns_it_with_its_cell(string geometry, int turn, string fill)
    {
        // Its line begins at the foot of the cell, at 260, and is as tall as the shape, from the cell's left: the
        // shape stands on its side from 160 down, its middle at 40, 210
        foreach (var (painter, page) in PicturePainters.Draw(Document(geometry, turn, fill)))
        {
            foreach (var (x, y, color) in new[] {(40, 210, red), (40, 180, red), (40, 240, red), (40, 162, blue), (40, 258, blue), (22, 210, blue), (58, 210, blue)})
            {
                var pixel = page[x, y];
                var off = Math.Max(Math.Abs(pixel.R - color.R), Math.Max(Math.Abs(pixel.G - color.G), Math.Abs(pixel.B - color.B)));
                await Assert.That(off).IsLessThanOrEqualTo(40).Because($"{painter} at {x}, {y} is {pixel} for {color}");
            }

            await Assert.That(page[100, 100]).IsEqualTo(new(255, 255, 255)).Because(painter);
            await Assert.That(page[90, 210]).IsEqualTo(new(255, 255, 255)).Because(painter);
        }
    }
}
