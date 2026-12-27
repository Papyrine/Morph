using static ChartXml;

/// <summary>
/// 3-D charts written the way their tests need them. What a chart is is said in words, "stacked area" or "across
/// clustered bar", and its view as "rotX rotY perspective rAngAx hPercent depthPercent", with a dash for what the
/// file leaves out. Its series are grey, and are named S1 on; its categories, C1 on. Its three axes each have a line
/// in a colour of its own and no marks.
/// </summary>
static class ChartDepthXml
{
    public const string Grey = "808080";

    public const string CategoryLine = "111111";

    public const string ValueLine = "222222";

    public const string SeriesLine = "333333";

    /// <summary>A contour plot's view: from straight above, and not in perspective.</summary>
    public static readonly string FromAbove = View("90 0 0 0 - -");

    /// <summary>The view Office gives a new 3-D chart, tilted and turned with its axes at right angles.</summary>
    public static readonly string AtRightAngles = View("15 20 30 1 - -");

    // Walls and a floor that are not seen
    const string nothing = "<c:thickness val=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>";

    public static string View(string view)
    {
        var said = view.Split(' ');
        return $"""
                <c:view3D>{Said("rotX", said[0])}{Said("hPercent", said[4])}{Said("rotY", said[1])}{Said("depthPercent", said[5])}{Said("rAngAx", said[3])}{Said("perspective", said[2])}</c:view3D>
                <c:floor>{nothing}</c:floor>
                <c:sideWall>{nothing}</c:sideWall>
                <c:backWall>{nothing}</c:backWall>
                """;

        static string Said(string name, string value) =>
            value == "-" ? "" : $"<c:{name} val=\"{value}\"/>";
    }

    /// <summary>
    /// The plot, its gaps as "gapWidth gapDepth". Each series is its space-parted points, and its colour where that
    /// is not grey.
    /// </summary>
    public static string Plot(string kind, IReadOnlyList<string> series, string gaps = "150 150", string color = Grey, string extra = "")
    {
        var words = kind.Split(' ');
        var names = Categories(Enumerable.Range(1, series.Max(_ => _.Split(' ').Length)).Select(_ => $"C{_}"));
        var written = string.Concat(series.Select((points, index) =>
            Series(index, points, "<c:invertIfNegative val=\"0\"/>", Solid(color), names).Replace($"<c:v>S{index}<", $"<c:v>S{index + 1}<")));
        if (words[^1] is "surface" or "contour")
        {
            var element = words[^1] == "contour" ? "surfaceChart" : "surface3DChart";
            var bands = string.Concat(Enumerable.Range(0, 30).Select(_ => $"<c:bandFmt><c:idx val=\"{_}\"/>{Properties(Solid(color))}</c:bandFmt>"));
            return $"<c:{element}><c:wireframe val=\"0\"/>{written}<c:bandFmts>{bands}</c:bandFmts>{Ids(true)}</c:{element}>";
        }

        var gap = gaps.Split(' ');
        var grouping = words.FirstOrDefault(_ => _ is "clustered" or "stacked") ?? "standard";
        var own = words[^1] == "bar" ? $"<c:gapWidth val=\"{gap[0]}\"/>" : "";
        var direction = words[^1] == "bar" ? $"<c:barDir val=\"{(words[0] == "across" ? "bar" : "col")}\"/>" : "";
        return $"""
                <c:{words[^1]}3DChart>
                  {direction}
                  <c:grouping val="{grouping}"/>
                  <c:varyColors val="0"/>
                  {written}
                  {extra}
                  {own}
                  <c:gapDepth val="{gap[1]}"/>
                  {Ids(grouping == "standard")}
                </c:{words[^1]}3DChart>
                """;

        static string Ids(bool deep) =>
            $"<c:axId val=\"1\"/><c:axId val=\"2\"/>{(deep ? "<c:axId val=\"3\"/>" : "")}";
    }

    /// <summary>Its axes, the values' from one bound to the other, and labels of a size where one is given.</summary>
    public static string Axes(string kind, int size = 0, string bounds = "0 4", string between = "between")
    {
        var across = kind.StartsWith("across", StringComparison.Ordinal);
        var bound = bounds.Split(' ');
        var scaling = $"<c:max val=\"{bound[1]}\"/><c:min val=\"{bound[0]}\"/>";
        return Axis("catAx", 1, across ? "l" : "b", CategoryLine) +
               Axis("valAx", 2, across ? "b" : "l", ValueLine, scaling, $"<c:crossBetween val=\"{between}\"/><c:majorUnit val=\"1\"/>") +
               (kind.Contains("clustered") || kind.Contains("stacked") ? "" : Axis("serAx", 3, "b", SeriesLine));

        string Axis(string element, int id, string position, string color, string scale = "", string extra = "") =>
            $"""
             <c:{element}>
               <c:axId val="{id}"/>
               <c:scaling><c:orientation val="minMax"/>{scale}</c:scaling>
               <c:delete val="0"/>
               <c:axPos val="{position}"/>
               {Marks()}
               <c:tickLblPos val="{(size > 0 ? "nextTo" : "none")}"/>
               <c:spPr><a:ln w="9525">{Solid(color)}</a:ln></c:spPr>
               <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{Math.Max(size, 9) * 100}"><a:latin typeface="Calibri"/></a:defRPr></a:pPr></a:p></c:txPr>
               <c:crossAx val="{(id == 2 ? 1 : 2)}"/>
               {extra}
             </c:{element}>
             """;
    }

    /// <summary>So many series of so many categories, their values between 1 and 4.</summary>
    public static List<string> Rows(int rows, int categories) =>
    [
        .. Enumerable.Range(0, rows).Select(row => string.Join(' ', Enumerable.Range(0, categories).Select(_ => 1 + (row + _) % 4)))
    ];

    /// <summary>The places PowerPoint has things at that nothing here is near: each given as numbers, a comma between.</summary>
    public static string Missing(string expected, IEnumerable<string> actual, double within)
    {
        var found = actual.ToList();
        var missing = expected
            .Split(", ", StringSplitOptions.RemoveEmptyEntries)
            .Where(place => !found.Any(_ => Near(place, _, within)))
            .ToList();
        return missing.Count == 0 ? "" : $"{string.Join(", ", missing)} not in {string.Join(", ", found)}";
    }

    static bool Near(string expected, string actual, double within) =>
        expected
            .Split(' ')
            .Zip(actual.Split(' '))
            .All(_ => double.TryParse(_.First, out var place) && double.TryParse(_.Second, out var other)
                ? Math.Abs(place - other) < within
                : _.First == _.Second);

    /// <summary>The ends of the axes' lines, "x y x y", the front or left one first, as PowerPoint draws them.</summary>
    public static List<string> Lines(ChartDrawing drawing) =>
    [
        .. new[] {SeriesLine, ValueLine, CategoryLine}
            .SelectMany(drawing.Strokes)
            .Select(_ => $"{_.From.X:0.0} {_.From.Y:0.0} {_.To.X:0.0} {_.To.Y:0.0}")
    ];
}
