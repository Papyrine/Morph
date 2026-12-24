/// <summary>
/// The anchored drawings of the 2026-12-25 wrapping probes (<see cref="WrapProbe"/>), sizes and places in
/// points: from the left margin and from the top of the paragraph they are anchored in.
/// </summary>
static class WrapDrawing
{
    /// <summary>A one-pixel picture, <see cref="WrapProbe.Build"/> giving it its part.</summary>
    public const string PictureId = "picture";

    public static readonly byte[] Pixel = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    static int identity;

    static string Emu(double points) =>
        Math.Round(points * 12700).ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// A picture. <paramref name="distances"/> are its clearances, left, top, right and bottom, on the anchor,
    /// where Word reads them, and <paramref name="wrapAttributes"/> what else the wrap says.
    /// </summary>
    public static string Picture(double width, double height, double x = 0, double y = 0, string wrap = "square", string side = "bothSides", (double Left, double Top, double Right, double Bottom) distances = default, string wrapAttributes = "", string horizontal = "margin", string vertical = "paragraph") =>
        Anchor(
            $"""
             <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr>
             <pic:blipFill><a:blip r:embed="{PictureId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{Frame(width, height)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>
             """,
            width, height, x, y, wrap, side, distances, wrapAttributes, horizontal, vertical);

    static string Frame(double width, double height) =>
        $"""<a:xfrm><a:off x="0" y="0"/><a:ext cx="{Emu(width)}" cy="{Emu(height)}"/></a:xfrm>""";

    static string Anchor(string graphic, double width, double height, double x, double y, string wrap, string side, (double Left, double Top, double Right, double Bottom) distances, string wrapAttributes, string horizontal, string vertical)
    {
        var id = Interlocked.Increment(ref identity);
        var name = char.ToUpperInvariant(wrap[0]) + wrap[1..];
        var sides = wrap is "topAndBottom" or "none" ? "" : $"""wrapText="{side}" """;
        return
            $"""
             <w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" distT="{Emu(distances.Top)}" distB="{Emu(distances.Bottom)}" distL="{Emu(distances.Left)}" distR="{Emu(distances.Right)}" simplePos="0" relativeHeight="{id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
             <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="{horizontal}"><wp:posOffset>{Emu(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="{vertical}"><wp:posOffset>{Emu(y)}</wp:posOffset></wp:positionV>
             <wp:extent cx="{Emu(width)}" cy="{Emu(height)}"/><wp:wrap{name} {sides}{wrapAttributes}/><wp:docPr id="{id}" name="D{id}"/><a:graphic>{graphic}</a:graphic></wp:anchor></w:drawing></w:r>
             """;
    }
}
