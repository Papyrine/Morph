using C = OfficeOpenXml.Drawing.Charts;

/// <summary>
/// Chart parts written the way the chart tests need them, and drawn through the reader and the composer
/// as every document's charts are. The plot's inner box is 400pt square at 50, 50 of a chart 500pt square,
/// so with the axis fixed at 0 to 4 a unit is 100pt; the axes draw neither line nor gridlines, and the
/// chart and its plot no background, so every shape is a series'. The series are red, green and blue in turn.
/// All of that is said in the parts, since a chart that says nothing of itself has it by its style
/// (<see cref="ChartStyleTests"/>).
/// </summary>
static class ChartXml
{
    public static readonly string[] Colors = ["FF0000", "00FF00", "0000FF"];

    public const string NoFill = "<a:noFill/>";

    public const string NoMarker = "<c:marker><c:symbol val=\"none\"/></c:marker>";

    const string straight = "<c:smooth val=\"0\"/>";

    const string noLine = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>";

    /// <summary>A marker filled with a colour, and outlined with nothing.</summary>
    public static string Marker(string symbol, int size, string color) =>
        $"<c:marker><c:symbol val=\"{symbol}\"/><c:size val=\"{size}\"/>{Properties($"{Solid(color)}<a:ln>{NoFill}</a:ln>")}</c:marker>";

    // Whether some parts have one of that name among them, not counting what is in them
    static bool Has(string parts, string name) =>
        XElement.Parse($"<x xmlns:c=\"c\" xmlns:a=\"a\">{parts}</x>").Elements(XName.Get(name, "c")).Any();

    public static string Solid(string hex) => $"<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>";

    public static string Properties(string content) => $"<c:spPr>{content}</c:spPr>";

    /// <summary>
    /// A cache of space-parted points: <c>-</c> leaves its point out, as a blank cell does, and anything
    /// that is not a number (<c>#N/A</c>) is written as it stands.
    /// </summary>
    public static string Cache(string points, string format = "General")
    {
        var values = points.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var written = values
            .Index()
            .Where(_ => _.Item != "-")
            .Select(_ => $"<c:pt idx=\"{_.Index}\"><c:v>{_.Item}</c:v></c:pt>");
        return $"<c:formatCode>{format}</c:formatCode><c:ptCount val=\"{values.Length}\"/>{string.Concat(written)}";
    }

    public static string Values(string points, string format = "General") =>
        $"<c:val><c:numRef><c:numCache>{Cache(points, format)}</c:numCache></c:numRef></c:val>";

    public static string Categories(IEnumerable<string> names)
    {
        var points = names.Select((_, index) => $"<c:pt idx=\"{index}\"><c:v>{SecurityElement.Escape(_)}</c:v></c:pt>").ToList();
        return $"<c:cat><c:strRef><c:strCache><c:ptCount val=\"{points.Count}\"/>{string.Concat(points)}</c:strCache></c:strRef></c:cat>";
    }

    /// <summary>
    /// A series in its own colour, or in <paramref name="properties"/>, with <paramref name="extra"/> — points,
    /// labels, an explosion — before its values.
    /// </summary>
    public static string Series(int index, string points, string extra = "", string? properties = null, string categories = "", string after = "")
    {
        properties ??= Solid(Colors[index]);
        return $"""
                <c:ser>
                  <c:idx val="{index}"/>
                  <c:order val="{index}"/>
                  <c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>S{index}</c:v></c:pt></c:strCache></c:strRef></c:tx>
                  {Properties(properties)}
                  {extra}
                  {categories}
                  {Values(points)}
                  {after}
                </c:ser>
                """;
    }

    /// <summary>A line series: a 2pt line in its own colour, and no marker unless <paramref name="extra"/> gives one.</summary>
    public static string LineSeries(int index, string points, string extra = "", string categories = "", string smooth = straight) =>
        Series(index, points, (Has(extra, "marker") ? "" : NoMarker) + extra, $"<a:ln w=\"25400\">{Solid(Colors[index])}</a:ln>", categories, smooth);

    /// <summary>A scatter series: its points as space-parted x,y pairs, the x or the y of one left out with <c>-</c>.</summary>
    public static string ScatterSeries(int index, string points, string smooth = straight)
    {
        var pairs = points.Split(' ').Select(_ => _.Split(',')).ToList();
        return $"""
                <c:ser>
                  <c:idx val="{index}"/>
                  <c:order val="{index}"/>
                  {Properties($"<a:ln w=\"25400\">{Solid(Colors[index])}</a:ln>")}
                  {NoMarker}
                  <c:xVal><c:numRef><c:numCache>{Cache(string.Join(' ', pairs.Select(_ => _[0])))}</c:numCache></c:numRef></c:xVal>
                  <c:yVal><c:numRef><c:numCache>{Cache(string.Join(' ', pairs.Select(_ => _[1])))}</c:numCache></c:numRef></c:yVal>
                  {smooth}
                </c:ser>
                """;
    }

    public static string Bars(string series, string grouping = "clustered", string direction = "col") =>
        $"""
         <c:barChart>
           <c:barDir val="{direction}"/>
           <c:grouping val="{grouping}"/>
           <c:varyColors val="0"/>
           {series}
           <c:gapWidth val="0"/>
           <c:overlap val="{(grouping == "clustered" ? 0 : 100)}"/>
           <c:axId val="1"/>
           <c:axId val="2"/>
         </c:barChart>
         """;

    public static string Lines(string series, string grouping = "standard") =>
        $"<c:lineChart><c:grouping val=\"{grouping}\"/><c:varyColors val=\"0\"/>{series}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:lineChart>";

    public static string Areas(string series, string grouping = "standard") =>
        $"<c:areaChart><c:grouping val=\"{grouping}\"/><c:varyColors val=\"0\"/>{series}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:areaChart>";

    public static string Scatter(string series) =>
        $"<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>{series}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:scatterChart>";

    public static string Pie(string series, string kind = "pieChart", string extra = "") =>
        $"<c:{kind}><c:varyColors val=\"1\"/>{series}<c:firstSliceAng val=\"0\"/>{extra}</c:{kind}>";

    /// <summary>An axis's marks, which one that does not say has on both sides.</summary>
    public static string Marks(string major = "none", string minor = "none") =>
        $"<c:majorTickMark val=\"{major}\"/><c:minorTickMark val=\"{minor}\"/>";

    /// <summary>The category axis, along the bottom or, under bars that run across, up the side.</summary>
    public static string CategoryAxis(string scaling = "", string extra = "", bool labels = false, string position = "b") =>
        $"""
         <c:catAx>
           <c:axId val="1"/>
           <c:scaling>{scaling}<c:orientation val="minMax"/></c:scaling>
           <c:delete val="0"/>
           <c:axPos val="{position}"/>
           {(extra.Contains("majorTickMark") ? "" : Marks())}
           <c:tickLblPos val="{(labels ? "nextTo" : "none")}"/>
           {(Has(extra, "spPr") ? "" : noLine)}
           {extra}
           <c:crossAx val="2"/>
         </c:catAx>
         """;

    /// <summary>A value axis over its bounds: 0 to 4 unless told otherwise, and automatic where empty.</summary>
    public static string ValueAxis(string scaling = "<c:max val=\"4\"/><c:min val=\"0\"/>", string extra = "", bool labels = false, string id = "2", string position = "l") =>
        $"""
         <c:valAx>
           <c:axId val="{id}"/>
           <c:scaling>{scaling}</c:scaling>
           <c:delete val="0"/>
           <c:axPos val="{position}"/>
           {(extra.Contains("majorTickMark") ? "" : Marks())}
           <c:tickLblPos val="{(labels ? "nextTo" : "none")}"/>
           {(Has(extra, "spPr") ? "" : noLine)}
           {extra}
           <c:crossAx val="1"/>
         </c:valAx>
         """;

    /// <summary>A chart of such plots, whose own box has no look unless <paramref name="plot"/> is its shape properties.</summary>
    public static string Space(string plots, string? axes = null, string chart = "", string view = "", bool automaticLayout = false, string? plot = null)
    {
        var layout = automaticLayout
            ? ""
            : "<c:layout><c:manualLayout><c:layoutTarget val=\"inner\"/><c:xMode val=\"edge\"/><c:yMode val=\"edge\"/><c:x val=\"0.1\"/><c:y val=\"0.1\"/><c:w val=\"0.8\"/><c:h val=\"0.8\"/></c:manualLayout></c:layout>";
        return $"""
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <c:chart>
                    <c:autoTitleDeleted val="1"/>
                    {view}
                    <c:plotArea>
                      {layout}
                      {plots}
                      {axes ?? CategoryAxis() + ValueAxis()}
                      {plot ?? Properties(NoFill)}
                    </c:plotArea>
                    {chart}
                  </c:chart>
                  <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
                  <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr></a:p></c:txPr>
                </c:chartSpace>
                """;
    }

    public static ChartModel Read(string chartSpace) =>
        new ChartReader(null, null).Read(new C.ChartSpace(chartSpace))!;

    /// <summary>The chart read and drawn 500pt square, or at a size of its own.</summary>
    public static ChartDrawing Draw(string chartSpace, float width = 500, float height = 500) =>
        ChartDrawing.Of(Read(chartSpace), width, height);
}
