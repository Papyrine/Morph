/// <summary>
/// A chart (<c>c:chartSpace</c>) as <see cref="ChartComposer"/> draws it: the plot's kind, the cached
/// series values, and the look of its axes, legend, title and labels. <see cref="ChartReader"/> builds it
/// from a chart part; the chart is drawn at layout time, where label widths can be measured.
/// </summary>
sealed record ChartModel
{
    public required ChartKind Kind { get; init; }

    /// <summary>
    /// <c>c:date1904</c>: the day the chart's cached date values count from, for labels formatted as
    /// dates. A chart keeps its own, apart from its workbook's.
    /// </summary>
    public DateSystem DateSystem { get; init; }

    /// <summary><c>c:barDir="bar"</c>: bars run across from a vertical category axis.</summary>
    public bool Horizontal { get; init; }

    public ChartGrouping Grouping { get; init; }

    public ChartBlanks Blanks { get; init; }

    /// <summary><c>c:gapWidth</c>: the gap between category groups, as a percent of one bar.</summary>
    public double GapWidthPercent { get; init; } = 150;

    /// <summary><c>c:overlap</c>: how far the bars of one category overlap, as a percent of one bar.</summary>
    public double OverlapPercent { get; init; }

    /// <summary><c>c:holeSize</c>: a doughnut's hole, as a percent of its diameter. One that names none has none.</summary>
    public double HolePercent { get; init; }

    /// <summary><c>c:firstSliceAng</c>: where a pie's first slice starts, clockwise from twelve.</summary>
    public double FirstSliceDegrees { get; init; }

    /// <summary>
    /// A <c>c:ofPieChart</c>'s second plot — a pie of pie or a bar of pie — or null for any other chart.
    /// </summary>
    public OfPieSplit? OfPie { get; init; }

    /// <summary>
    /// <c>c:crossBetween="midCat"</c> on the value axis of a line or area chart: its points sit on the
    /// category axis's ticks, the first at the plot's edge, rather than in the middle of each category.
    /// </summary>
    public bool PointsOnTicks { get; init; }

    /// <summary><c>c:radarStyle="filled"</c>: each radar series is a filled polygon rather than a line.</summary>
    public bool RadarFilled { get; init; }

    /// <summary>
    /// The legend lists the first series' points, by their categories and each in its own look, and not the
    /// series: in a pie, in a chart whose colours vary by point, and in one of a single series that gives a point
    /// a look of its own.
    /// </summary>
    public bool ListsPoints { get; init; }

    /// <summary>
    /// The plots after the first in a combination chart (a column chart with a line over it), each drawn
    /// over this one's categories in the order the plot area lists them. An overlay keeps its own kind,
    /// grouping and series, and its own value axis where it is <see cref="Secondary"/>.
    /// </summary>
    public IReadOnlyList<ChartModel> Overlays { get; init; } = [];

    /// <summary>An overlay plotted against the secondary value axis, which stands at the plot's right.</summary>
    public bool Secondary { get; init; }

    /// <summary>A 3-D chart's view (<c>c:view3D</c> with <c>c:floor</c>, <c>c:sideWall</c>, <c>c:backWall</c>); null for a flat one.</summary>
    public ChartView3D? View3D { get; init; }

    /// <summary>A 3-D chart's depth axis (<c>c:serAx</c>), which labels the series front to back.</summary>
    public ChartAxis? SeriesAxis { get; init; }

    /// <summary><c>c:wireframe</c>: a surface chart draws its mesh's lines, not its bands.</summary>
    public bool Wireframe { get; init; }

    /// <summary>A surface chart's band colours (<c>c:bandFmts</c>), by band from the lowest; a band not listed takes the theme's accents in turn.</summary>
    public IReadOnlyDictionary<int, string> BandFills { get; init; } = new Dictionary<int, string>();

    /// <summary>
    /// <c>c:bubbleScale</c>: the largest bubble's size, as a percent of Office's default, which makes its
    /// diameter a quarter of the plot's shorter side.
    /// </summary>
    public double BubbleScalePercent { get; init; } = 100;

    /// <summary><c>c:sizeRepresents="w"</c>: a bubble's size is its diameter rather than its area.</summary>
    public bool BubbleSizeIsWidth { get; init; }

    /// <summary><c>c:bubble3D</c>: bubbles are shaded as spheres.</summary>
    public bool Bubble3D { get; init; }

    /// <summary>
    /// <c>c:showNegBubbles</c>: a bubble whose size is below 0 is drawn, as large as one as far above it and with its
    /// colours turned about. One that says nothing of them draws them (PowerPoint 16, 2026-12-27).
    /// </summary>
    public bool ShowNegativeBubbles { get; init; } = true;

    /// <summary>
    /// The high-low lines of a line or stock chart (<c>c:hiLowLines</c>), from each category's highest value to its
    /// lowest.
    /// </summary>
    public ChartStroke? HighLowLines { get; init; }

    /// <summary>The up-down bars of a line or stock chart (<c>c:upDownBars</c>), from its first series to its last.</summary>
    public ChartUpDownBars? UpDownBars { get; init; }

    /// <summary>
    /// The drop lines of a line, area or stock chart (<c>c:dropLines</c>), from each category's highest value to the
    /// category axis.
    /// </summary>
    public ChartStroke? DropLines { get; init; }

    /// <summary>
    /// The categories' names, no more than there are values, and their numbers where the file has no names. One of
    /// several levels is all of them, the outmost first: "2024 Q1", as a pie's legend, a radar's spokes and a data
    /// label have it. The points of a scatter or bubble chart have their x, which is what its legend calls them.
    /// </summary>
    public required IReadOnlyList<string> Categories { get; init; }

    /// <summary>
    /// What a category axis has for each: of several levels the innermost name, or with
    /// <c>c:noMultiLvlLbl</c> that and under it those of the other levels that start there.
    /// </summary>
    public IReadOnlyList<string> AxisCategories { get => field ?? Categories; init; } = null!;

    /// <summary>The outer levels of the categories that the axis has in tiers of their own, the nearest first.</summary>
    public IReadOnlyList<IReadOnlyList<ChartCategoryGroup>> CategoryLevels { get; init; } = [];

    public required IReadOnlyList<ChartSeries> Series { get; init; }

    /// <summary>The category axis; for a scatter chart, the horizontal value axis that carries the x values.</summary>
    public ChartAxis? CategoryAxis { get; init; }

    public ChartAxis? ValueAxis { get; init; }

    public ChartLegend? Legend { get; init; }

    public ChartText? Title { get; init; }

    /// <summary>The plot area's manual layout, as fractions of the chart; null lays it out automatically.</summary>
    public ChartRect? PlotLayout { get; init; }

    /// <summary><c>c:layoutTarget="inner"</c>: <see cref="PlotLayout"/> is the axes' box, not the box with their labels.</summary>
    public bool PlotLayoutIsInner { get; init; }

    public ChartFill Area { get; init; } = new(null, null);

    public ChartFill Plot { get; init; } = new(null, null);

    /// <summary>The chart's own text defaults (<c>c:chartSpace/c:txPr</c>), under every label.</summary>
    public required ChartTextStyle Text { get; init; }

    /// <summary>What the chart was read in, which colours a surface's bands that name no colour: how many there are goes by its axis.</summary>
    public ChartStyle Style { get; init; } = new(ChartStyle.Default, null, false);
}

enum ChartKind
{
    Bar,
    Line,
    Pie,
    Doughnut,
    Area,
    Scatter,
    Radar,
    Bubble,
    Stock,
    Surface
}

/// <summary>
/// A 3-D chart's view (<c>c:view3D</c>): its tilt back (<c>c:rotX</c>, degrees) and turn (<c>c:rotY</c>),
/// its perspective's field of view (<c>c:perspective</c>, half-degrees), and whether its axes stay at
/// right angles (<c>c:rAngAx</c>), which projects it obliquely without perspective. Depth and height are
/// percents of the plot's width (<c>c:depthPercent</c>, <c>c:hPercent</c>); the gap between series rows
/// (<c>c:gapDepth</c>) a percent of a bar. Clustered 3-D bars stand in one row; standard ones (and lines,
/// areas and surfaces) stand one row per series, front to back.
/// </summary>
sealed record ChartView3D
{
    public double RotateX { get; init; } = 15;

    public double RotateY { get; init; } = 20;

    public double Perspective { get; init; } = 30;

    public bool RightAngleAxes { get; init; } = true;

    public double DepthPercent { get; init; } = 100;

    public double? HeightPercent { get; init; }

    public double GapDepthPercent { get; init; } = 150;

    /// <summary>Series stand in rows, one behind another (a standard 3-D chart, and every 3-D line, area or surface).</summary>
    public bool SeriesInRows { get; init; }

    public ChartFill Floor { get; init; } = new(null, null);

    public ChartFill SideWall { get; init; } = new(null, null);

    public ChartFill BackWall { get; init; } = new(null, null);
}

sealed record ChartUpDownBars(double GapWidthPercent, ChartFill Up, ChartFill Down);

enum ChartGrouping
{
    Clustered,
    Stacked,
    PercentStacked
}

sealed record ChartSeries
{
    public string? Name { get; init; }

    /// <summary>The cached values by point index; null where the cache has no point.</summary>
    public required IReadOnlyList<double?> Values { get; init; }

    /// <summary>
    /// The points whose cell held an error (<c>#N/A</c>), null among the <see cref="Values"/>: a line runs
    /// straight past them, whatever the chart draws for a blank cell.
    /// </summary>
    public IReadOnlySet<int> Unavailable { get; init; } = new HashSet<int>();

    /// <summary>A scatter series' x values (<c>c:xVal</c>); empty where they are not numbers, which plots the points at 1, 2, 3…</summary>
    public IReadOnlyList<double?> XValues { get; init; } = [];

    /// <summary><c>c:smooth</c>: a line, scatter or stock series' line is a curve through its points (<see cref="SmoothedLine"/>).</summary>
    public bool Smooth { get; init; }

    /// <summary>The marker drawn at each point of a line, scatter or radar series; null draws none.</summary>
    public ChartMarker? Marker { get; init; }

    /// <summary>The format the values are cached in (<c>c:numCache/c:formatCode</c>), which a source-linked label shows them in.</summary>
    public string? FormatCode { get; init; }

    /// <summary>The format a scatter series' x values are cached in, which their axis shows them in where it has none.</summary>
    public string? XFormatCode { get; init; }

    /// <summary>A bubble series' sizes (<c>c:bubbleSize</c>), by point. It has no more points than it has of these.</summary>
    public IReadOnlyList<double?> BubbleSizes { get; init; } = [];

    /// <summary>The format the sizes are cached in, which a label shows them in where it has none of its own.</summary>
    public string? SizeFormatCode { get; init; }

    /// <summary>
    /// The series' place in the chart (<c>c:idx</c>), which picks its colour and its marker where it names none of
    /// its own (<see cref="ChartStyle"/>). A combination chart's line plot numbers its series on from the column
    /// plot's, so its first line takes the second accent, not the first.
    /// </summary>
    public int? Index { get; init; }

    /// <summary>
    /// The colour its place in the chart brings it, which stands for a picture where only one colour can be drawn.
    /// </summary>
    public string ColorHex { get; init; } = ChartStyle.OfficeAccents[0];

    /// <summary>
    /// What the series is filled with, by itself or by the chart's style. Null for nothing, as for the base of a
    /// waterfall chart, which holds its place in the stack all the same; and for a series that is a line.
    /// </summary>
    public ChartPaint? Fill { get; init; }

    /// <summary>
    /// What the series is outlined with or, where it is a line, that line. Null for nothing: a scatter series of
    /// markers alone.
    /// </summary>
    public ChartStroke? Line { get; init; }

    /// <summary>
    /// The points that do not look as their series does, with all that they look like: those the file gives a look
    /// of their own (<c>c:dPt</c>), every point where the colours vary, and bars under the axis that are inverted.
    /// </summary>
    public IReadOnlyDictionary<int, ChartPoint> Points { get; init; } = new Dictionary<int, ChartPoint>();

    /// <summary>What a point looks like.</summary>
    public ChartPoint Look(int point) =>
        Points.GetValueOrDefault(point) ?? new(Fill, Line, Marker);

    /// <summary>
    /// How far a pie's or doughnut's slices are pulled out of it, as a percent of its radius
    /// (<c>c:explosion</c>, <see cref="PieExplosion"/>).
    /// </summary>
    public double ExplosionPercent { get; init; }

    /// <summary>The points pulled out by a percent of their own (<c>c:dPt/c:explosion</c>).</summary>
    public IReadOnlyDictionary<int, double> PointExplosions { get; init; } = new Dictionary<int, double>();

    /// <summary>How far a point's slice is pulled out: by its own percent, else the series'.</summary>
    public double Explosion(int point) =>
        PointExplosions.GetValueOrDefault(point, ExplosionPercent);

    public ChartDataLabels? Labels { get; init; }
}

/// <summary>
/// What one point looks like: its fill, its outline or, in a series that is a line, the stretch of it that ends
/// at the point, and its marker. Each is null where there is none.
/// </summary>
sealed record ChartPoint(ChartPaint? Fill, ChartStroke? Line, ChartMarker? Marker);

/// <summary>
/// A point's marker (<c>c:marker</c>): its <c>c:symbol</c> (circle, square, diamond, triangle, x, plus,
/// star, dash or dot), its size in points, and its fill and outline, null for none. The three that are strokes
/// alone (x, plus and star) have a fill where the file gives them one, and stand on a square of it.
/// </summary>
sealed record ChartMarker(string Symbol, double SizePoints, ChartPaint? Fill, ChartStroke? Line);

/// <summary>
/// A series' data labels (<c>c:dLbls</c>), and under them those of the points that have one of their own
/// (<c>c:dLbl</c>), whose settings are theirs alone: <see cref="For"/> gives the ones a point goes by.
/// </summary>
sealed record ChartDataLabels
{
    public bool ShowValue { get; init; }

    public bool ShowPercent { get; init; }

    public bool ShowCategory { get; init; }

    public bool ShowSeries { get; init; }

    /// <summary>
    /// <c>c:showBubbleSize</c>. A chart with no bubbles has no size to show, but its labels are set out as if there were
    /// something beside what else they show (PowerPoint 16, 2026-12-27).
    /// </summary>
    public bool ShowBubbleSize { get; init; }

    public string? FormatCode { get; init; }

    /// <summary>
    /// What stands between the parts of a label (<c>c:separator</c>); null is a comma and a space, or a line
    /// break between a pie's category and its percent.
    /// </summary>
    public string? Separator { get; init; }

    /// <summary>
    /// Where a label stands against its point (<c>c:dLblPos</c>: t, b, l, r, ctr, outEnd, inEnd, inBase,
    /// bestFit); null takes the kind's own place — right of a line or scatter point, centred in an area's
    /// band, out along a radar's spoke, past a bar's end or in the middle of a stacked one.
    /// </summary>
    public string? Position { get; init; }

    public required ChartTextStyle Text { get; init; }

    /// <summary>What its box is filled and outlined with (<c>c:spPr</c>); null for neither.</summary>
    public ChartFill? Shape { get; init; }

    /// <summary>How far a label is turned, in degrees clockwise (<c>a:bodyPr/@rot</c>, or <c>@vert</c>).</summary>
    public double Rotation { get; init; }

    /// <summary>Whether a long label is broken into lines, or goes on in one (<c>a:bodyPr/@wrap="none"</c>).</summary>
    public bool Wraps { get; init; } = true;

    /// <summary>What a label's box leaves round its text, in points: 3 at its sides and 1.5 over and under it.</summary>
    public (float Left, float Top, float Right, float Bottom) Insets { get; init; } = (3, 1.5f, 3, 1.5f);

    /// <summary>
    /// The text typed over a point's label (<c>c:dLbl/c:tx/c:rich</c>), in pieces: text as it is, or a field
    /// (<c>a:fld/@type</c>) that stands for one of the point's parts. Null shows the parts asked for.
    /// </summary>
    public IReadOnlyList<(string? Field, string Text)>? Typed { get; init; }

    /// <summary>The points with a label of their own.</summary>
    public IReadOnlyDictionary<int, ChartDataLabels> Points { get; init; } = new Dictionary<int, ChartDataLabels>();

    public bool ShowsAnything =>
        ShowValue ||
        ShowPercent ||
        ShowCategory ||
        ShowSeries ||
        ShowBubbleSize ||
        Typed != null;

    /// <summary>Whether a label is its series' name and nothing else.</summary>
    public bool NameAlone => this is {ShowSeries: true, ShowValue: false, ShowPercent: false, ShowCategory: false, ShowBubbleSize: false, Typed: null};

    /// <summary>What a point's label goes by, or null where the point has none.</summary>
    public ChartDataLabels? For(int point)
    {
        var labels = Points.GetValueOrDefault(point, this);
        if (Deleted.Contains(point) || !labels.ShowsAnything)
        {
            return null;
        }

        return labels;
    }

    /// <summary>Points whose label is deleted (<c>c:dLbl/c:delete</c>).</summary>
    public IReadOnlySet<int> Deleted { get; init; } = new HashSet<int>();

    /// <summary>A point's label moved off its default place, as fractions of the chart (<c>c:dLbl/c:layout</c>).</summary>
    public IReadOnlyDictionary<int, (double X, double Y)> Offsets { get; init; } = new Dictionary<int, (double X, double Y)>();

    /// <summary>
    /// A point's label given a box of its own, as fractions of the chart (<c>c15:layout</c> in the
    /// label's extension list, Office 2013's resizable labels). The text is centred in the box.
    /// </summary>
    public IReadOnlyDictionary<int, (double Width, double Height)> Sizes { get; init; } = new Dictionary<int, (double Width, double Height)>();
}

sealed record ChartAxis
{
    /// <summary><c>c:delete</c>: the axis draws nothing, though it still scales the plot.</summary>
    public bool Deleted { get; init; }

    /// <summary><c>c:orientation="maxMin"</c>.</summary>
    public bool Reversed { get; init; }

    public double? Minimum { get; init; }

    public double? Maximum { get; init; }

    public double? MajorUnit { get; init; }

    /// <summary><c>c:minorUnit</c>: how far apart its minor marks are. Null for a fifth of the step.</summary>
    public double? MinorUnit { get; init; }

    /// <summary><c>c:majorTickMark</c>: the marks at each step, or between two categories.</summary>
    public ChartTickMark MajorTicks { get; init; }

    /// <summary><c>c:minorTickMark</c>: those between them.</summary>
    public ChartTickMark MinorTicks { get; init; }

    /// <summary><c>c:tickMarkSkip</c>: how many categories there are from one mark to the next.</summary>
    public int MarkSkip { get; init; } = 1;

    /// <summary>
    /// <c>c:scaling/c:logBase</c>: the axis is logarithmic, a power of this to each step, and its
    /// <see cref="MajorUnit"/> is the factor between ticks. Null for an ordinary axis.
    /// </summary>
    public double? LogBase { get; init; }

    /// <summary><c>c:crosses</c>: where on the other axis this one stands.</summary>
    public ChartCrossing Crosses { get; init; }

    /// <summary>
    /// <c>c:crossesAt</c>, in place of <see cref="Crosses"/>: the value on the other axis this one stands at, or
    /// the category it stands before, counted from 1.
    /// </summary>
    public double? CrossesAt { get; init; }

    /// <summary>Whether tick labels are drawn (<c>c:tickLblPos</c> other than none).</summary>
    public bool ShowLabels { get; init; } = true;

    /// <summary>Where <c>c:tickLblPos</c> stands them.</summary>
    public ChartLabelPlace LabelPlace { get; init; }

    /// <summary>
    /// <c>c:tickLblSkip</c>: every how many categories one is labelled, from the first. Null leaves it to the
    /// room there is.
    /// </summary>
    public int? LabelSkip { get; init; }

    /// <summary>
    /// How far the labels are turned (<c>c:txPr/a:bodyPr/@rot</c>), in degrees clockwise from upright. Null
    /// leaves it to the room there is, which is what Office's <c>-60000000</c> says.
    /// </summary>
    public double? LabelRotation { get; init; }

    public string? FormatCode { get; init; }

    public required ChartTextStyle Text { get; init; }

    /// <summary><c>c:title</c>, at the axis's side of the plot and turned up the side of an upright one.</summary>
    public ChartText? Title { get; init; }

    /// <summary><c>c:dispUnits</c>: what the axis's values are divided by where they are written.</summary>
    public double Unit { get; init; } = 1;

    /// <summary>What <c>c:dispUnitsLbl</c> names that unit; null where the file does not have it shown.</summary>
    public ChartText? UnitName { get; init; }

    public ChartStroke? Line { get; init; }

    public ChartStroke? MajorGridlines { get; init; }

    public ChartStroke? MinorGridlines { get; init; }
}

/// <summary>
/// Where a chart's legend stands (<c>c:legendPos</c>) or where the file puts it (<c>c:layout</c>), as
/// fractions of the chart, and the look of its text. <see cref="LegendLayout"/> sets it.
/// </summary>
sealed record ChartLegend(ChartLegendPosition Position, ChartRect? Layout, ChartTextStyle Text)
{
    /// <summary>It stands beside the plot, one entry over another, and not over it or under it.</summary>
    public bool Beside => Position is not (ChartLegendPosition.Top or ChartLegendPosition.Bottom);

    /// <summary>
    /// The layout gives a width and a height for the entries to share, and not only a place for a legend of
    /// its own size.
    /// </summary>
    public bool Sized { get; init; }

    /// <summary><c>c:overlay</c>: it stands over the plot, which gives it no room.</summary>
    public bool Overlay { get; init; }

    /// <summary>What its box is filled and outlined with (<c>c:spPr</c>); null for neither.</summary>
    public ChartFill? Shape { get; init; }

    /// <summary>
    /// The entries taken out of it (<c>c:legendEntry</c> with <c>c:delete</c>), counted from 0 in the order it
    /// lists them.
    /// </summary>
    public IReadOnlySet<int> Deleted { get; init; } = new HashSet<int>();
}

enum ChartLegendPosition
{
    Right,
    Left,
    Top,
    Bottom,

    /// <summary>Beside the plot, in the corner, and over it too where it is short enough.</summary>
    TopRight
}

/// <summary>
/// A title's text, run by run, and where its manual layout puts it (<c>c:title/c:layout</c>): its box's
/// top-left as fractions of the chart, null where the title sits in its own place above the plot.
/// </summary>
sealed record ChartText(IReadOnlyList<ChartTextRun> Runs, ChartRect? Layout = null)
{
    public ChartText(string text, ChartTextStyle style, ChartRect? layout = null) :
        this([new(text, style)], layout)
    {
    }

    /// <summary><c>c:overlay</c>: it stands over the plot, which gives it no room.</summary>
    public bool Overlay { get; init; }

    /// <summary>What its box is filled and outlined with (<c>c:spPr</c>); null for neither.</summary>
    public ChartFill? Shape { get; init; }

    /// <summary>How its lines are set beside each other.</summary>
    public TextAlignment Alignment { get; init; } = TextAlignment.Center;

    /// <summary>How far it is turned, in degrees clockwise; null where the file leaves it as it stands.</summary>
    public double? Rotation { get; init; }
}

/// <summary>A stretch of a chart's text that looks the same throughout; a line's end in it is a line feed.</summary>
sealed record ChartTextRun(string Text, ChartTextStyle Style);

sealed record ChartTextStyle(string FontFamily, double SizePoints, string ColorHex, bool Bold, bool Italic)
{
    public bool Underline { get; init; }
}

/// <summary>
/// A chart line's colour, width and opacity; <c>RoundCap</c> when its ends are round (<c>a:ln cap="rnd"</c>,
/// which Office's chart styles write for a line series) rather than cut square. One that names no join is round,
/// whatever the theme's lines are and whichever preset a marker is, and so is one the chart leaves to its style
/// (Word 16's XPS, 2026-12-28).
/// </summary>
sealed record ChartStroke(string ColorHex, double WidthPoints, double Alpha, bool RoundCap = false, StrokeJoin Join = default)
{
    /// <summary>The width of a line that says none (<c>a:ln/@w</c>), in points.</summary>
    public const double PlainWidth = 0.75;
}

sealed record ChartFill(ChartPaint? Fill, ChartStroke? Line)
{
    public string? FillHex => Fill?.ColorHex;
}

/// <summary>A layout's place in the chart (<c>c:manualLayout</c>), as fractions of it.</summary>
readonly record struct ChartRect(double X, double Y, double Width, double Height)
{
    /// <summary>
    /// It says how far its element is moved from its usual place (<c>c:xMode</c> other than <c>edge</c>), and not
    /// where that is.
    /// </summary>
    public bool Moves { get; init; }
}
