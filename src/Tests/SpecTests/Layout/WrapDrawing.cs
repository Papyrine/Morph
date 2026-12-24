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
    /// How a drawing is anchored. <see cref="Distances"/> are its clearances, left, top, right and bottom, on the
    /// anchor, where Word reads them, <see cref="WrapAttributes"/> what else the wrap says,
    /// <see cref="Effect"/> what its effects take beyond it, left, top, right and bottom, and
    /// <see cref="Rotation"/> degrees.
    /// </summary>
    public sealed record Place
    {
        public double X { get; init; }

        public double Y { get; init; }

        public string Wrap { get; init; } = "square";

        public string Side { get; init; } = "bothSides";

        public (double Left, double Top, double Right, double Bottom) Distances { get; init; }

        public string WrapAttributes { get; init; } = "";

        public string Horizontal { get; init; } = "margin";

        public string Vertical { get; init; } = "paragraph";

        public (double Left, double Top, double Right, double Bottom) Effect { get; init; }

        public double Rotation { get; init; }

        public bool Behind { get; init; }

        public bool FlipHorizontal { get; init; }

        public bool FlipVertical { get; init; }

        /// <summary>The corners of a tight or through wrap, in 21600ths of the drawing.</summary>
        public (long X, long Y)[]? Polygon { get; init; }
    }

    public static string Picture(double width, double height, double x = 0, double y = 0, string wrap = "square", string side = "bothSides", (double Left, double Top, double Right, double Bottom) distances = default, string wrapAttributes = "", string horizontal = "margin", string vertical = "paragraph") =>
        Picture(
            width,
            height,
            new()
            {
                X = x,
                Y = y,
                Wrap = wrap,
                Side = side,
                Distances = distances,
                WrapAttributes = wrapAttributes,
                Horizontal = horizontal,
                Vertical = vertical
            });

    public static string Picture(double width, double height, Place place) =>
        Anchor(
            $"""
             <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr>
             <pic:blipFill><a:blip r:embed="{PictureId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{Frame(width, height, place)}{box}</pic:spPr></pic:pic></a:graphicData>
             """,
            width, height, place);

    /// <summary>A filled rectangle, or a text box where there is <paramref name="text"/>.</summary>
    public static string Shape(double width, double height, Place place, string? text = null)
    {
        var held = text == null ? "" : $"<wps:txbx><w:txbxContent>{WrapProbe.Paragraph(text)}</w:txbxContent></wps:txbx>";
        return Anchor(
            $"""<a:graphicData uri="{shapes}"><wps:wsp xmlns:wps="{shapes}"><wps:cNvSpPr/><wps:spPr>{Frame(width, height, place)}{box}{fill}</wps:spPr>{held}<wps:bodyPr/></wps:wsp></a:graphicData>""",
            width, height, place);
    }

    /// <summary>A group of two rectangles, at the top left and the bottom right quarter of it.</summary>
    public static string Group(double width, double height, Place place)
    {
        string Quarter(double x, double y) =>
            $"""<wps:wsp xmlns:wps="{shapes}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="{Emu(x)}" y="{Emu(y)}"/><a:ext cx="{Emu(width / 2)}" cy="{Emu(height / 2)}"/></a:xfrm>{box}{fill}</wps:spPr><wps:bodyPr/></wps:wsp>""";

        var size = $"""cx="{Emu(width)}" cy="{Emu(height)}" """;
        return Anchor(
            $"""
             <a:graphicData uri="{groups}"><wpg:wgp xmlns:wpg="{groups}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext {size}/><a:chOff x="0" y="0"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr>
             {Quarter(0, 0)}{Quarter(width / 2, height / 2)}</wpg:wgp></a:graphicData>
             """,
            width, height, place);
    }

    const string shapes = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    const string groups = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    const string box = """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";
    const string fill = """<a:solidFill><a:srgbClr val="99CCFF"/></a:solidFill><a:ln><a:noFill/></a:ln>""";

    static string Frame(double width, double height, Place place)
    {
        var turned = place.Rotation == 0 ? "" : $""" rot="{Math.Round(place.Rotation * 60000)}" """;
        turned += place.FlipHorizontal ? " flipH=\"1\"" : "";
        turned += place.FlipVertical ? " flipV=\"1\"" : "";
        return $"""<a:xfrm{turned}><a:off x="0" y="0"/><a:ext cx="{Emu(width)}" cy="{Emu(height)}"/></a:xfrm>""";
    }

    static string Polygon(Place place)
    {
        if (place is not {Wrap: "tight" or "through", Polygon: [var first, .. var others]})
        {
            return "";
        }

        var lines = string.Concat(others.Select(_ => $"""<wp:lineTo x="{_.X}" y="{_.Y}"/>"""));
        return $"""<wp:wrapPolygon edited="0"><wp:start x="{first.X}" y="{first.Y}"/>{lines}</wp:wrapPolygon>""";
    }

    static string Anchor(string graphic, double width, double height, Place place)
    {
        var id = Interlocked.Increment(ref identity);
        var name = char.ToUpperInvariant(place.Wrap[0]) + place.Wrap[1..];
        var sides = place.Wrap is "topAndBottom" or "none" ? "" : $"""wrapText="{place.Side}" """;
        var (left, top, right, bottom) = place.Distances;
        var effect = place.Effect == default
            ? ""
            : $"""<wp:effectExtent l="{Emu(place.Effect.Left)}" t="{Emu(place.Effect.Top)}" r="{Emu(place.Effect.Right)}" b="{Emu(place.Effect.Bottom)}"/>""";
        return
            $"""
             <w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" distT="{Emu(top)}" distB="{Emu(bottom)}" distL="{Emu(left)}" distR="{Emu(right)}" simplePos="0" relativeHeight="{id}" behindDoc="{(place.Behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1">
             <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="{place.Horizontal}"><wp:posOffset>{Emu(place.X)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="{place.Vertical}"><wp:posOffset>{Emu(place.Y)}</wp:posOffset></wp:positionV>
             <wp:extent cx="{Emu(width)}" cy="{Emu(height)}"/>{effect}<wp:wrap{name} {sides}{place.WrapAttributes}>{Polygon(place)}</wp:wrap{name}><wp:docPr id="{id}" name="D{id}"/><a:graphic>{graphic}</a:graphic></wp:anchor></w:drawing></w:r>
             """;
    }
}
