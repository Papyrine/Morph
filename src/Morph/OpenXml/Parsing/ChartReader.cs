using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Reads a chart part (<c>c:chartSpace</c>) into a <see cref="ChartModel"/>: the first plot of its plot
/// area (any flat or 3-D kind in <see cref="plotKinds"/>), with any bar, line or area plots after it as
/// overlays, the series' cached values and categories, and the look of the axes, legend, title and data
/// labels. Elements are found by local name, so a chart written with literals
/// (<c>c:numLit</c>) reads as one written with references, and one Excel wraps in
/// <c>mc:AlternateContent</c> as one it does not.
///
/// A chart that says nothing of its text has it in the theme's minor font at 10pt, in black, and its titles
/// bold; one that gives a size has its own title a fifth larger than that (PowerPoint 16 and Word 16,
/// 2026-12-24).
/// </summary>
sealed class ChartReader(ThemeColors? themeColors, ThemeFonts? themeFonts, CultureInfo? culture = null)
{
    const string defaultTextColor = "000000";

    // How much larger than the chart's text its title is
    const double titleSize = 1.2;

    // A title written by hand that gives its first paragraph no properties stands in what DrawingML has
    // where nothing is said, whatever the chart's own text is
    static readonly ChartTextStyle plainText = new("Arial", 18, defaultTextColor, false, false);

    // Office 2013's chart extensions, where a resized data label keeps its box (c15:layout).
    const string c15Namespace = "http://schemas.microsoft.com/office/drawing/2012/chart";

    // A format code as the culture shows it: the system short date in its own order (NumberFormat.Localize).
    string? Localize(string? code) =>
        NumberFormat.Localize(code, culture ?? CultureInfo.InvariantCulture);

    // The units an axis can be in, and what PowerPoint calls each on it: it names no power of ten that has no
    // word of its own
    static readonly Dictionary<string, (double Unit, string Name)> units = new()
    {
        ["hundreds"] = (1e2, "Hundreds"),
        ["thousands"] = (1e3, "Thousands"),
        ["tenThousands"] = (1e4, "x 10000"),
        ["hundredThousands"] = (1e5, "x 100000"),
        ["millions"] = (1e6, "Millions"),
        ["tenMillions"] = (1e7, "x 10000000"),
        ["hundredMillions"] = (1e8, "x 100000000"),
        ["billions"] = (1e9, "Billions"),
        ["trillions"] = (1e12, "Trillions")
    };

    // What the axes' titles and units of the chart being read are written in
    ChartTextStyle axisTitleText = plainText;

    // c:date1904 of the chart being read, which its category labels and every plot's model take.
    DateSystem dateSystem;

    // The part of the chart being read, whose relationships its pictures are named by
    OpenXmlPart? chartPart;
    readonly Dictionary<OpenXmlPart, byte[]> pictures = [];

    // How many places a chart's caches may keep empty: so many each and some for every point it has, and past
    // those an allowance for the whole chart. A range is often taken beyond the end of its data, and Office
    // keeps a category for each of its cells; but ptCount and idx are only numbers in a file, and a chart
    // naming two billion of them asked for 32GB before a point was read.
    const int freePlaces = 100;
    const int sharedPlaces = 20_000;
    int placesLeft;

    // The Office theme's accents, for a package with no theme.
    static readonly string[] defaultPalette = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

    // The plots a plot area can hold, by element name, each read as the kind it draws as.
    static readonly Dictionary<string, ChartKind> plotKinds = new()
    {
        ["barChart"] = ChartKind.Bar,
        ["bar3DChart"] = ChartKind.Bar,
        ["lineChart"] = ChartKind.Line,
        ["line3DChart"] = ChartKind.Line,
        ["pieChart"] = ChartKind.Pie,
        ["pie3DChart"] = ChartKind.Pie,
        ["ofPieChart"] = ChartKind.Pie,
        ["doughnutChart"] = ChartKind.Doughnut,
        ["areaChart"] = ChartKind.Area,
        ["area3DChart"] = ChartKind.Area,
        ["scatterChart"] = ChartKind.Scatter,
        ["radarChart"] = ChartKind.Radar,
        ["bubbleChart"] = ChartKind.Bubble,
        ["stockChart"] = ChartKind.Stock,
        ["surfaceChart"] = ChartKind.Surface,
        ["surface3DChart"] = ChartKind.Surface
    };

    /// <summary>
    /// A chart part's root, or null where its XML cannot be read: a damaged chart leaves its place empty,
    /// and the slide, sheet or page it is on converts without it.
    /// </summary>
    public static OpenXmlPartRootElement? Root(OpenXmlPart part)
    {
        try
        {
            return part.RootElement;
        }
        catch (Exception exception)
            when (exception is XmlException or InvalidDataException)
        {
            return null;
        }
    }

    public ChartModel? Read(OpenXmlElement? chartSpace)
    {
        var chart = Child(chartSpace, "chart");
        var plotArea = Child(chart, "plotArea");
        if (chartSpace == null || plotArea == null)
        {
            return null;
        }

        placesLeft = sharedPlaces;
        chartPart = (chartSpace as OpenXmlPartRootElement)?.OpenXmlPart;
        dateSystem = DateSystem.From1900;
        if (On(Child(chartSpace, "date1904")))
        {
            dateSystem = DateSystem.From1904;
        }

        var chartText = Child(chartSpace, "txPr");
        var text = TextStyle(chartText, new(themeFonts?.MinorFont ?? "Calibri", 10, defaultTextColor, false, false));

        axisTitleText = Titled(chartText, text);
        var axes = plotArea.Elements().Where(_ => _.LocalName is "catAx" or "valAx" or "dateAx" or "serAx").ToList();
        var palette = Enumerable.Range(1, 6).Select(_ => themeColors?.ResolveColor($"accent{_}") ?? defaultPalette[_ - 1]).ToList();
        var plots = new List<ChartModel>();
        OpenXmlElement? primaryValueAxis = null;
        foreach (var plot in plotArea.Elements().Where(_ => plotKinds.ContainsKey(_.LocalName)))
        {
            var model = Plot(chart!, plot, axes, text, palette, ref primaryValueAxis);
            if (model != null)
            {
                plots.Add(model);
            }
        }

        if (plots.Count == 0)
        {
            return null;
        }

        if (plots.Count > 1)
        {
            plots =
            [
                .. plots.Select(_ => _ with
                {
                    Combined = true
                })
            ];
        }

        var first = plots[0];
        var layout = Child(Child(plotArea, "layout"), "manualLayout");
        var autoTitleDeleted = On(Child(chart, "autoTitleDeleted"));

        // A plot after the first draws over the first's categories, so only one that shares its axes'
        // kind of geometry can: bars, lines and areas over each other, never a pie under a line.
        IReadOnlyList<ChartModel> overlays = first is {Kind: ChartKind.Bar or ChartKind.Line or ChartKind.Area, View3D: null}
            ? [.. plots.Skip(1).Where(_ => _ is {Kind: ChartKind.Bar or ChartKind.Line or ChartKind.Area, View3D: null})]
            : [];

        return first with
        {
            Overlays = overlays,
            Legend = Child(chart, "legend") is { } legend ? Legend(legend, text) : null,
            Title = Child(chart, "title") is { } title &&
                    !autoTitleDeleted
                ? Title(
                    title,
                    axisTitleText with
                    {
                        SizePoints = text.SizePoints * (Attribute(FirstDefaults(chartText), "sz") == null ? 1 : titleSize)
                    },
                    plots.SelectMany(_ => _.Series).Take(2).ToList() is [var only]
                        ? only.Name
                        : "Chart Title")
                : null,
            PlotLayout = Rect(layout),
            PlotLayoutIsInner = Attribute(Child(layout, "layoutTarget"), "val") == "inner",
            Area = Fill(Child(chartSpace, "spPr"), defaultFill: new("FFFFFF"), defaultLine: new("D9D9D9", 0.75, 1)),
            Plot = Fill(Child(plotArea, "spPr"), defaultFill: null, defaultLine: null)
        };
    }

    // One plot of the plot area: its kind, series and the axes its c:axId elements name. The first
    // plot's value axis is the primary one; a later plot on another is on the secondary axis.
    ChartModel? Plot(
        OpenXmlElement chart,
        OpenXmlElement plot,
        List<OpenXmlElement> allAxes,
        ChartTextStyle text,
        IReadOnlyList<string> palette,
        ref OpenXmlElement? primaryValueAxis)
    {
        var kind = plotKinds[plot.LocalName];
        var grouping = Attribute(Child(plot, "grouping"), "val") switch
        {
            "stacked" => ChartGrouping.Stacked,
            "percentStacked" => ChartGrouping.PercentStacked,
            _ => ChartGrouping.Clustered
        };

        // Office 2017's setting to show #N/A as an empty cell (c16r3:dispNaAsBlank)
        var errorsAreBlank = Child(chart, "extLst")?.Descendants().Any(_ => _.LocalName == "dispNaAsBlank" && On(_)) == true;
        var series = new List<ChartSeries>();
        IReadOnlyList<string> categories = [];
        List<List<ChartCategoryGroup>> levels = [];
        foreach (var ser in plot.Elements().Where(_ => _.LocalName == "ser"))
        {
            if (categories.Count == 0)
            {
                var named = Child(ser, "cat");
                categories = Categories(named);
                levels = OuterLevels(named, categories.Count);
            }

            // A series that does not say is smoothed, in PowerPoint 16 (probed 2026-12-24). A radar's never is
            series.Add(Series(ser, text, AutoMarker(kind, plot), Child(plot, "dLbls")) with
            {
                Smooth = kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Stock &&
                         (Child(ser, "smooth") is not { } smooth || On(smooth)),
                Unavailable = errorsAreBlank ? new HashSet<int>() : Errors(Child(ser, "val") ?? Child(ser, "yVal"))
            });
        }

        if (series.Count == 0)
        {
            return null;
        }

        var ids = plot.Elements()
            .Where(_ => _.LocalName == "axId")
            .Select(_ => Attribute(_, "val"))
            .ToHashSet();
        var axes = allAxes.Where(_ => ids.Contains(Attribute(Child(_, "axId"), "val"))).ToList();
        if (axes.Count == 0)
        {
            axes = allAxes;
        }

        // A scatter or bubble chart has two value axes: the one along the bottom or top carries the x
        // values, and stands where a category axis would.
        var valueAxes = axes.Where(_ => _.LocalName == "valAx").ToList();
        var horizontalValueAxis = kind is ChartKind.Scatter or ChartKind.Bubble
            ? valueAxes.FirstOrDefault(_ => Attribute(Child(_, "axPos"), "val") is "b" or "t") ?? valueAxes.FirstOrDefault()
            : null;
        var categoryAxisElement = horizontalValueAxis ?? axes.FirstOrDefault(_ => _.LocalName is "catAx" or "dateAx");
        var valueAxisElement = valueAxes.FirstOrDefault(_ => _ != horizontalValueAxis);
        var secondary = primaryValueAxis != null &&
                        valueAxisElement != null &&
                        valueAxisElement != primaryValueAxis;
        primaryValueAxis ??= valueAxisElement;

        // An axis that does not say keeps every level in one label, in PowerPoint 16 (probed 2026-12-25)
        var tiered = levels.Count > 0 &&
                     Child(categoryAxisElement, "noMultiLvlLbl") is { } together &&
                     !On(together);

        // A surface that is not a 3-D one is that seen from above, as a contour plot
        var is3D = kind == ChartKind.Surface || plot.LocalName.Contains("3D", StringComparison.Ordinal);
        var bubble3D = series.Count > 0 &&
                       plot.Descendants().Any(_ => _.LocalName == "bubble3D" && On(_));

        return new()
        {
            Kind = kind,
            DateSystem = dateSystem,
            Horizontal = Attribute(Child(plot, "barDir"), "val") == "bar",
            Grouping = grouping,
            Blanks = Attribute(Child(chart, "dispBlanksAs"), "val") switch
            {
                "gap" => ChartBlanks.Gap,
                "span" => ChartBlanks.Span,
                _ => ChartBlanks.Zero
            },
            GapWidthPercent = Within(Child(plot, "gapWidth"), 0, 500) ?? 150,
            OverlapPercent = Within(Child(plot, "overlap"), -100, 100) ?? (grouping == ChartGrouping.Clustered ? 0 : 100),
            HolePercent = Child(plot, "holeSize") is { } hole ? Within(hole, 0, 90) ?? 10 : 0,
            FirstSliceDegrees = Within(Child(plot, "firstSliceAng"), -360, 360) ?? 0,
            OfPie = plot.LocalName == "ofPieChart" ? OfPie(plot, series) : null,
            VaryColors = Child(plot, "varyColors") is not { } vary || On(vary),
            Categories = Joined(categories, levels),
            AxisCategories = tiered ? categories : Stacked(categories, levels),
            CategoryLevels = tiered ? levels : [],
            Series = series,
            Secondary = secondary,
            PointsOnTicks = !tiered &&
                            kind is ChartKind.Line or ChartKind.Area or ChartKind.Stock or ChartKind.Surface &&
                            Attribute(Child(valueAxisElement, "crossBetween"), "val") == "midCat",
            RadarFilled = Attribute(Child(plot, "radarStyle"), "val") == "filled",
            CategoryAxis = categoryAxisElement != null ? Axis(categoryAxisElement, text) : null,
            ValueAxis = valueAxisElement != null
                ? Axis(valueAxisElement, text) with
                {
                    // Across dates it is a date, which the categories are not read as
                    CrossesAt = categoryAxisElement?.LocalName == "dateAx" ? null : Value(Child(valueAxisElement, "crossesAt"))
                }
                : null,
            SeriesAxis = is3D && axes.FirstOrDefault(_ => _.LocalName == "serAx") is { } seriesAxis ? Axis(seriesAxis, text) : null,
            View3D = is3D ? View3D(chart, plot, kind, grouping) : null,
            Wireframe = On(Child(plot, "wireframe")),
            BubbleScalePercent = Within(Child(plot, "bubbleScale"), 0, 300) ?? 100,
            BubbleSizeIsWidth = Attribute(Child(plot, "sizeRepresents"), "val") == "w",
            Bubble3D = bubble3D,
            HighLowLines = Child(plot, "hiLowLines") is { } highLow
                ? Stroke(Child(Child(highLow, "spPr"), "ln")) ?? new ChartStroke("404040", 0.75, 1)
                : null,
            UpDownBars = Child(plot, "upDownBars") is { } upDown ? UpDownBars(upDown) : null,
            BandFills = BandFills(plot),
            Text = text,
            Palette = palette
        };
    }

    // A 3-D chart's view, with Office's defaults for what it leaves out: a pie tilts back 30 degrees and
    // turns not at all, a contour plot is seen from straight above, anything else tilts 15 and turns 20; axes stay
    // at right angles unless rAngAx says otherwise.
    ChartView3D View3D(OpenXmlElement chart, OpenXmlElement plot, ChartKind kind, ChartGrouping grouping)
    {
        var view = Child(chart, "view3D");
        var pie = kind == ChartKind.Pie;
        var contour = plot.LocalName == "surfaceChart";
        var rows = plot.LocalName switch
        {
            "bar3DChart" => Attribute(Child(plot, "grouping"), "val") == "standard",
            "area3DChart" or "line3DChart" => grouping == ChartGrouping.Clustered,
            "surface3DChart" or "surfaceChart" => true,
            _ => false
        };

        return new()
        {
            RotateX = Within(Child(view, "rotX"), -90, 90) ?? (pie ? 30 : contour ? 90 : 15),
            RotateY = Within(Child(view, "rotY"), -360, 360) ?? (pie || contour ? 0 : 20),
            Perspective = Within(Child(view, "perspective"), 0, 240) ?? (contour ? 0 : 30),
            RightAngleAxes = Child(view, "rAngAx") is { } rightAngles ? On(rightAngles) : !pie && !contour,
            DepthPercent = Within(Child(view, "depthPercent"), 20, 2000) ?? 100,
            HeightPercent = Within(Child(view, "hPercent"), 5, 500),
            GapDepthPercent = Within(Child(plot, "gapDepth"), 0, 500) ?? 150,
            SeriesInRows = rows,
            Floor = Fill(Child(Child(chart, "floor"), "spPr"), defaultFill: null, defaultLine: null),
            Walls = Fill(Child(Child(chart, "backWall"), "spPr"), defaultFill: null, defaultLine: null)
        };
    }

    ChartUpDownBars UpDownBars(OpenXmlElement upDown)
    {
        var up = Child(Child(upDown, "upBars"), "spPr");
        var down = Child(Child(upDown, "downBars"), "spPr");
        return new(
            Within(Child(upDown, "gapWidth"), 0, 500) ?? 150,
            up == null ? new(new("FFFFFF"), new("404040", 0.75, 1)) : Fill(up, null, null),
            down == null ? new(new("404040"), new("404040", 0.75, 1)) : Fill(down, null, null));
    }

    // A surface chart's band colours (c:bandFmts), by band from the lowest.
    Dictionary<int, string> BandFills(OpenXmlElement plot)
    {
        var fills = new Dictionary<int, string>();
        foreach (var band in Child(plot, "bandFmts")?.Elements().Where(_ => _.LocalName == "bandFmt") ?? [])
        {
            if (Value(Child(band, "idx")) is { } index &&
                Paint(Child(band, "spPr"))?.ColorHex is { } fill)
            {
                fills[(int) index] = fill;
            }
        }

        return fills;
    }

    // The marker a series with no c:marker of its own takes: Office's automatic circle where the chart
    // marks its points (a scatter chart's marker styles, a radar chart's marker style, a line chart's
    // c:marker), none elsewhere.
    static ChartMarker? AutoMarker(ChartKind kind, OpenXmlElement plot)
    {
        var marks = kind switch
        {
            ChartKind.Scatter => Attribute(Child(plot, "scatterStyle"), "val") is null or "lineMarker" or "marker" or "smoothMarker",
            ChartKind.Radar => Attribute(Child(plot, "radarStyle"), "val") == "marker",
            ChartKind.Line => On(Child(plot, "marker")),
            _ => false
        };

        if (marks)
        {
            return new ChartMarker("circle", 5, null, null);
        }

        return null;
    }

    ChartMarker? Marker(OpenXmlElement? marker, ChartMarker? automatic)
    {
        if (marker == null)
        {
            return automatic;
        }

        var symbol = Attribute(Child(marker, "symbol"), "val");
        if (symbol == "none" ||
            symbol is null or "auto" && automatic == null)
        {
            return null;
        }

        var properties = Child(marker, "spPr");
        return new(
            symbol is null or "auto" ? automatic!.Symbol : symbol,
            Within(Child(marker, "size"), 0, 72) ?? 5,
            Paint(properties),
            Stroke(Child(properties, "ln")));
    }

    // The text of the cells a series' labels are taken from (Excel 2013's Value From Cells), by point.
    static Dictionary<int, string> CellTexts(OpenXmlElement ser)
    {
        var texts = new Dictionary<int, string>();
        var cache = Child(ser, "extLst")?
            .Descendants()
            .FirstOrDefault(_ => _ is
            {
                LocalName: "dlblRangeCache",
                NamespaceUri: c15Namespace
            });
        foreach (var point in cache?.Elements().Where(_ => _.LocalName == "pt") ?? [])
        {
            if (Index(point) is { } index &&
                Child(point, "v")?.InnerText is { } text)
            {
                texts[index] = text;
            }
        }

        return texts;
    }

    // A series without a dLbls of its own takes the plot's (c:barChart/c:dLbls and its kin), which is
    // where a chart's Data Labels switch writes them: chart-3d-labels' value labels are only there.
    ChartSeries Series(OpenXmlElement ser, ChartTextStyle text, ChartMarker? automaticMarker, OpenXmlElement? plotLabels = null)
    {
        var properties = Child(ser, "spPr");
        var points = new Dictionary<int, ChartPoint>();
        var pointExplosions = new Dictionary<int, double>();
        foreach (var point in ser.Elements().Where(_ => _.LocalName == "dPt"))
        {
            if (Value(Child(point, "idx")) is not { } index)
            {
                continue;
            }

            if (Value(Child(point, "explosion")) is { } explosion)
            {
                pointExplosions[(int) index] = PieExplosion.Percent(explosion);
            }

            if (Child(point, "spPr") is { } look)
            {
                points[(int) index] = new(Paint(look), Child(look, "noFill") != null, Stroke(Child(look, "ln")));
            }
        }

        return new()
        {
            Name = Child(ser, "tx") is { } name ? CachedStrings(name).FirstOrDefault() ?? Child(name, "v")?.InnerText : null,
            Values = Numbers(Child(ser, "val") ?? Child(ser, "yVal")),
            XValues = Numbers(Child(ser, "xVal")),
            BubbleSizes = Numbers(Child(ser, "bubbleSize")),
            PaletteIndex = Value(Child(ser, "idx")) is >= 0 and var order ? (int) order : null,
            NoLine = Child(Child(properties, "ln"), "noFill") != null,
            Marker = Marker(Child(ser, "marker"), automaticMarker),
            FormatCode = Localize((Child(ser, "val") ?? Child(ser, "yVal"))?.Descendants().FirstOrDefault(_ => _.LocalName == "formatCode")?.InnerText),
            Fill = Paint(properties),
            NoFill = Child(properties, "noFill") != null,
            Line = Stroke(Child(properties, "ln")),
            Points = points,
            ExplosionPercent = PieExplosion.Percent(Value(Child(ser, "explosion"))),
            PointExplosions = pointExplosions,
            Labels = (Child(ser, "dLbls") ?? plotLabels) is { } labels ? DataLabels(labels, text, CellTexts(ser)) : null
        };
    }

    ChartDataLabels? DataLabels(OpenXmlElement labels, ChartTextStyle text, Dictionary<int, string> cellTexts)
    {
        if (On(Child(labels, "delete")))
        {
            return null;
        }

        var plain = new ChartDataLabels
        {
            Text = text
        };
        var block = LabelSettings(labels, plain);
        var points = new Dictionary<int, ChartDataLabels>();
        var deleted = new HashSet<int>();
        var offsets = new Dictionary<int, (double X, double Y)>();
        var sizes = new Dictionary<int, (double Width, double Height)>();
        foreach (var label in labels.Elements().Where(_ => _.LocalName == "dLbl"))
        {
            if (Value(Child(label, "idx")) is not { } index)
            {
                continue;
            }

            if (On(Child(label, "delete")))
            {
                deleted.Add((int) index);
                continue;
            }

            // It takes the series' separator where it has none, but not its place, and its format, shape and look only
            // where it has none of the three (PowerPoint 16, 2026-12-25)
            var apart = label.Elements().Any(_ => _.LocalName is "numFmt" or "spPr" or "txPr");
            var own = LabelSettings(label, apart ? plain with {Separator = block.Separator} : block, !apart);
            var cells = label
                .Descendants()
                .Any(_ => _ is
                          {
                              LocalName: "showDataLabelsRange",
                              NamespaceUri: c15Namespace
                          } &&
                          On(_));
            points[(int) index] = own with
            {
                Separator = own.Separator ?? ", ",
                Typed = own.ShowsAnything || cells
                    ? TypedText(Child(Child(label, "tx"), "rich"), cellTexts.GetValueOrDefault((int) index))
                    : null
            };

            if (Child(Child(label, "layout"), "manualLayout") is { } manual)
            {
                offsets[(int) index] = (Fraction(Child(manual, "x")) ?? 0, Fraction(Child(manual, "y")) ?? 0);
            }

            var sized = Child(label, "extLst")?
                .Elements()
                .SelectMany(_ => _.Elements())
                .FirstOrDefault(_ => _ is
                {
                    LocalName: "layout",
                    NamespaceUri: c15Namespace
                });
            if (Child(sized, "manualLayout") is { } size &&
                Fraction(Child(size, "w")) is > 0 and var width &&
                Fraction(Child(size, "h")) is > 0 and var height)
            {
                sizes[(int) index] = (width, height);
            }
        }

        if (!block.ShowsAnything &&
            !points.Values.Any(_ => _.ShowsAnything))
        {
            return null;
        }

        return block with
        {
            Points = points,
            Deleted = deleted,
            Offsets = offsets,
            Sizes = sizes
        };
    }

    // What a c:dLbls, or one point's c:dLbl, says of its labels. A part it leaves unsaid is shown: PowerPoint
    // 16 reads an empty c:dLbls as series, category and value (probed 2026-12-24).
    // What a c:dLbls or a c:dLbl says of its labels. In one that shares its series' look, the text typed over it says
    // only what its runs do: neither what its paragraph gives them nor how it is turned is read.
    ChartDataLabels LabelSettings(OpenXmlElement labels, ChartDataLabels inherited, bool shares = false)
    {
        bool Shown(string flag) =>
            Child(labels, flag) is not { } element || On(element);

        var typed = Child(Child(labels, "tx"), "rich");
        var look = typed ?? Child(labels, "txPr");
        var body = shares ? null : Child(look, "bodyPr");
        var text = shares ? inherited.Text : Written(look, inherited.Text);
        var kept = inherited.Insets;

        // An inset out of all proportion leaves the text no room, which is all it can do
        float Inset(string side, float otherwise) =>
            Attribute(body, side) is { } said && Number(said) / 12700 is >= 0 and <= 1000 and var points ? (float) points : otherwise;

        return new()
        {
            ShowValue = Shown("showVal"),
            ShowPercent = Shown("showPercent"),
            ShowCategory = Shown("showCatName"),
            ShowSeries = Shown("showSerName"),
            FormatCode = Localize(Attribute(Child(labels, "numFmt"), "formatCode")) ?? inherited.FormatCode,
            Separator = Child(labels, "separator")?.InnerText ?? inherited.Separator,
            Position = Attribute(Child(labels, "dLblPos"), "val"),
            Text = (typed != null ? RichText(typed, text).FirstOrDefault()?.Style : null) ?? text,
            Shape = Shape(labels) ?? inherited.Shape,
            Rotation = Turned(body) ?? inherited.Rotation,
            Wraps = Attribute(body, "wrap") is { } wrap ? wrap != "none" : inherited.Wraps,
            Insets = (Inset("lIns", kept.Left), Inset("tIns", kept.Top), Inset("rIns", kept.Right), Inset("bIns", kept.Bottom))
        };
    }

    // A label's typed text, a line to each paragraph. Null for none, and for text that comes from cells the
    // file does not hold, which leaves the label the parts it asks for.
    static List<(string? Field, string Text)>? TypedText(OpenXmlElement? rich, string? cellText)
    {
        if (rich == null)
        {
            return null;
        }

        var pieces = new List<(string? Field, string Text)>();
        foreach (var paragraph in rich.Elements().Where(_ => _.LocalName == "p"))
        {
            if (pieces.Count > 0)
            {
                pieces.Add((null, "\n"));
            }

            foreach (var piece in paragraph.Elements())
            {
                var text = Child(piece, "t")?.InnerText ?? "";
                switch (piece.LocalName)
                {
                    case "br":
                        pieces.Add((null, "\n"));
                        break;
                    case "r":
                        pieces.Add((null, text));
                        break;
                    case "fld" when Attribute(piece, "type") == "CELLRANGE":
                        if (cellText == null)
                        {
                            return null;
                        }

                        pieces.Add((null, cellText));
                        break;
                    case "fld":
                        pieces.Add((Attribute(piece, "type"), text));
                        break;
                }
            }
        }

        return pieces;
    }

    ChartAxis Axis(OpenXmlElement axis, ChartTextStyle text)
    {
        var scaling = Child(axis, "scaling");
        var shown = Child(axis, "dispUnits");
        var (unit, unitName) = (1d, "");
        if (Attribute(Child(shown, "builtInUnit"), "val") is { } known &&
            units.TryGetValue(known, out var named))
        {
            (unit, unitName) = named;
        }
        else if (Value(Child(shown, "custUnit")) is > 0 and < double.PositiveInfinity and var custom)
        {
            (unit, unitName) = (custom, "x " + NumberFormat.Format(custom, "General", dateSystem).Text);
        }

        return new()
        {
            Deleted = On(Child(axis, "delete")),
            Reversed = Attribute(Child(scaling, "orientation"), "val") == "maxMin",
            Minimum = Value(Child(scaling, "min")),
            Maximum = Value(Child(scaling, "max")),
            MajorUnit = Value(Child(axis, "majorUnit")),
            MinorUnit = Value(Child(axis, "minorUnit")),
            MajorTicks = TickMark(axis, "majorTickMark"),
            MinorTicks = TickMark(axis, "minorTickMark"),
            MarkSkip = Value(Child(axis, "tickMarkSkip")) is >= 1 and var marks ? (int) Math.Min(marks, int.MaxValue) : 1,
            LogBase = Value(Child(scaling, "logBase")) is >= 2 and <= 1000 and var logBase ? logBase : null,
            Crosses = Attribute(Child(axis, "crosses"), "val") switch
            {
                "min" => ChartCrossing.Minimum,
                "max" => ChartCrossing.Maximum,
                _ => ChartCrossing.Zero
            },
            CrossesAt = Value(Child(axis, "crossesAt")),
            ShowLabels = Attribute(Child(axis, "tickLblPos"), "val") != "none",
            LabelPlace = Attribute(Child(axis, "tickLblPos"), "val") switch
            {
                "low" => ChartLabelPlace.Low,
                "high" => ChartLabelPlace.High,
                _ => ChartLabelPlace.Beside
            },
            LabelSkip = Value(Child(axis, "tickLblSkip")) is >= 1 and var skip ? (int) Math.Min(skip, int.MaxValue) : null,
            LabelRotation = Number(Attribute(Child(Child(axis, "txPr"), "bodyPr"), "rot")) / 60000 is >= -90 and <= 90 and var rotation ? rotation : null,
            FormatCode = Localize(Attribute(Child(axis, "numFmt"), "formatCode")),
            Text = TextStyle(Child(axis, "txPr"), text),
            Title = Child(axis, "title") is { } title ? Title(title, axisTitleText, "Axis Title") : null,
            Unit = unit,
            UnitName = unit != 1 && Child(shown, "dispUnitsLbl") is { } label ? Title(label, axisTitleText, unitName) : null,
            Line = Stroke(Child(Child(axis, "spPr"), "ln")),
            MajorGridlines = Gridlines(Child(axis, "majorGridlines"), new("D9D9D9", 0.75, 1)),
            MinorGridlines = Gridlines(Child(axis, "minorGridlines"), new("BCBCBC", 0.5, 1))
        };
    }

    // The stroke of an axis's gridlines, automatic where the file gives them no line. One that has no fill is not
    // that but none: personal-budget's minor ones, which Excel does not draw.
    ChartStroke? Gridlines(OpenXmlElement? lines, ChartStroke automatic)
    {
        var line = Child(Child(lines, "spPr"), "ln");
        return lines == null || Child(line, "noFill") != null ? null : Stroke(line) ?? automatic;
    }

    // Which way an axis's marks go. PowerPoint 16 draws those of an axis that does not say both ways (2026-12-25)
    static ChartTickMark TickMark(OpenXmlElement axis, string name) =>
        Attribute(Child(axis, name), "val") switch
        {
            "none" => ChartTickMark.None,
            "in" => ChartTickMark.Inside,
            "out" => ChartTickMark.Outside,
            _ => ChartTickMark.Cross
        };

    ChartLegend Legend(OpenXmlElement legend, ChartTextStyle text)
    {
        var position = Attribute(Child(legend, "legendPos"), "val") switch
        {
            "l" => ChartLegendPosition.Left,
            "t" => ChartLegendPosition.Top,
            "b" => ChartLegendPosition.Bottom,
            "tr" => ChartLegendPosition.TopRight,
            _ => ChartLegendPosition.Right
        };
        var layout = Child(Child(legend, "layout"), "manualLayout");
        return new(position, Rect(layout), TextStyle(Child(legend, "txPr"), text))
        {
            Sized = Fraction(Child(layout, "w")) is > 0 && Fraction(Child(layout, "h")) is > 0,
            Overlay = Overlaid(legend),
            Shape = Shape(legend),
            Deleted = legend
                .ChildElements
                .Where(_ => _.LocalName == "legendEntry" && Child(_, "delete") is { } delete && On(delete))
                .Select(_ => int.TryParse(Attribute(Child(_, "idx"), "val"), out var index) ? index : -1)
                .ToHashSet()
        };
    }

    // Whether a title or a legend stands over the plot rather than beside it. One that does not say does, in
    // PowerPoint 16 (probed 2026-12-24).
    static bool Overlaid(OpenXmlElement element) =>
        Child(element, "overlay") is not { } overlay || On(overlay);

    // The chart's text made bold, as its titles are unless it says that it is not
    static ChartTextStyle Titled(OpenXmlElement? chartText, ChartTextStyle text) =>
        text with
        {
            Bold = Attribute(FirstDefaults(chartText), "b") == null || text.Bold
        };

    // A title written by hand, run by run, or one that shows a cell or `automatic` in one look. Null for one
    // that has nothing to say.
    ChartText? Title(OpenXmlElement title, ChartTextStyle text, string? automatic)
    {
        var source = Child(title, "tx");
        var body = Child(source, "rich");
        IReadOnlyList<ChartTextRun> runs;
        if (body != null)
        {
            runs = RichText(body, Written(body, text));
        }
        else
        {
            body = Child(title, "txPr");
            var content = Child(source, "strRef") is { } reference
                ? Child(Child(reference, "strCache")?.Elements().FirstOrDefault(_ => _.LocalName == "pt"), "v")?.InnerText
                : automatic;
            runs = [new(content ?? "", Written(body, text))];
        }

        if (runs.All(_ => string.IsNullOrWhiteSpace(_.Text)))
        {
            return null;
        }

        return new(runs, Rect(Child(Child(title, "layout"), "manualLayout")))
        {
            Overlay = Overlaid(title),
            Shape = Shape(title),
            Alignment = Attribute(Child(body?.Elements().FirstOrDefault(_ => _.LocalName == "p"), "pPr"), "algn") switch
            {
                "l" or "just" => TextAlignment.Left,
                "r" => TextAlignment.Right,
                _ => TextAlignment.Center
            },
            Rotation = Turned(Child(body, "bodyPr"))
        };
    }

    // How far a text body turns its text, and null where it says nothing: neither an angle (-1000 degrees is
    // what Office writes for none) nor which way the text runs
    static double? Turned(OpenXmlElement? body)
    {
        var angle = Number(Attribute(body, "rot")) / 60000 is > -360 and < 360 and var turn ? turn : (double?) null;
        var direction = Attribute(body, "vert") switch
        {
            "vert" or "eaVert" => 90,
            "vert270" => -90,
            "horz" => 0,
            _ => (double?) null
        };
        if (Attribute(body, "rot") != null &&
            angle == null)
        {
            return null;
        }

        return angle + (direction ?? 0) ?? direction;
    }

    // Every run of a text body over what they have in common
    List<ChartTextRun> RichText(OpenXmlElement body, ChartTextStyle look)
    {
        var runs = new List<ChartTextRun>();
        var written = new StringBuilder();
        var current = look;
        var first = true;
        foreach (var paragraph in body.Elements().Where(_ => _.LocalName == "p"))
        {
            if (!first)
            {
                written.Append('\n');
            }

            first = false;
            foreach (var piece in paragraph.Elements())
            {
                if (piece.LocalName == "br")
                {
                    written.Append('\n');
                }
                else if (piece.LocalName is "r" or "fld")
                {
                    var style = Child(piece, "rPr") is { } properties ? RunStyle(properties, look) : look;
                    if (style != current)
                    {
                        Close();
                        current = style;
                    }

                    written.Append(Child(piece, "t")?.InnerText);
                }
            }
        }

        Close();
        return runs;

        void Close()
        {
            if (written.Length > 0)
            {
                runs.Add(new(written.ToString(), current));
                written.Clear();
            }
        }
    }

    // The default run properties of a text body's first paragraph
    static OpenXmlElement? FirstDefaults(OpenXmlElement? body) =>
        Child(Child(body?.Elements().FirstOrDefault(_ => _.LocalName == "p"), "pPr"), "defRPr");

    // What a title's or a label's text body says of all its runs in its first paragraph, over what it inherits. Later
    // paragraphs do not say it again: PowerPoint 16 and Word 16 pass over theirs. One whose first says nothing of
    // them inherits nothing either, and is in PowerPoint's plain text (2026-12-24).
    ChartTextStyle Written(OpenXmlElement? body, ChartTextStyle inherited)
    {
        if (body == null)
        {
            return inherited;
        }

        return FirstDefaults(body) is { } defaults ? RunStyle(defaults, inherited) : plainText;
    }

    // What the box of a title, a legend or a label is painted with; null for nothing
    ChartFill? Shape(OpenXmlElement element) =>
        Child(element, "spPr") is { } properties ? Fill(properties, null, null) : null;

    // The default run properties of a text body (c:txPr) over what the label inherits.
    ChartTextStyle TextStyle(OpenXmlElement? body, ChartTextStyle inherited) =>
        FirstDefaults(body) is { } defaults ? RunStyle(defaults, inherited) : inherited;

    // What run properties (a:rPr or a:defRPr) say over what they stand in
    ChartTextStyle RunStyle(OpenXmlElement properties, ChartTextStyle inherited)
    {
        // 1 to 4000pt (ST_TextFontSize). An endless size lost a PDF its whole document, and cost
        // ImageSharp its memory.
        var size = Number(Attribute(properties, "sz")) is >= 100 and <= 400_000 and var hundredths
            ? hundredths / 100
            : inherited.SizePoints;
        var family = Attribute(Child(properties, "latin"), "typeface") switch
        {
            null or "" => inherited.FontFamily,
            "+mn-lt" => themeFonts?.MinorFont ?? inherited.FontFamily,
            "+mj-lt" => themeFonts?.MajorFont ?? inherited.FontFamily,
            { } named => named
        };

        return new(
            family,
            size,
            SolidColor(properties) ?? inherited.ColorHex,
            Attribute(properties, "b") is { } bold ? Truth(bold) : inherited.Bold,
            Attribute(properties, "i") is { } italic ? Truth(italic) : inherited.Italic)
        {
            Underline = Attribute(properties, "u") is { } underline ? underline != "none" : inherited.Underline
        };
    }

    ChartFill Fill(OpenXmlElement? properties, ChartPaint? defaultFill, ChartStroke? defaultLine)
    {
        if (properties == null)
        {
            return new(defaultFill, defaultLine);
        }

        return new(Paint(properties), Stroke(Child(properties, "ln")));
    }

    // What something is filled with; null where it names no fill, or one that cannot be read.
    ChartPaint? Paint(OpenXmlElement? properties)
    {
        foreach (var fill in properties?.Elements() ?? [])
        {
            switch (fill)
            {
                case A.SolidFill when ShapeParser.ExtractSolidFillColor(fill, themeColors) is { } color:
                    return new(color)
                    {
                        Alpha = ShapeParser.ExtractSolidFillAlpha(fill)
                    };
                case A.GradientFill gradFill when ShapeParser.ExtractGradientFill(gradFill, themeColors) is { } gradient:
                    return new(gradient.Average().ColorHex)
                    {
                        Gradient = gradient
                    };
                case A.PatternFill pattFill:
                    var pattern = ShapeParser.ExtractPatternFill(pattFill, themeColors);
                    return new(pattern.Average())
                    {
                        Pattern = pattern
                    };
                case A.BlipFill blipFill when Picture(blipFill) is { } picture:
                    return new((string?) null)
                    {
                        Picture = picture
                    };
            }
        }

        return null;
    }

    // A picture the painters can draw; null for one of another kind, or one the chart does not hold
    PictureFill? Picture(A.BlipFill fill)
    {
        if (chartPart == null ||
            ShapeParser.ExtractBlipFillImage(fill, chartPart, Bytes) is not ({ } data, var contentType) ||
            !ImageHeader.TryRead(data, out _, out _, out _, out _))
        {
            return null;
        }

        return new(data, contentType)
        {
            Crop = BlipReader.ReadCrop(fill),
            Tile = BlipReader.ReadTile(fill, data),
            Opacity = BlipReader.ReadBlipOpacity(fill.Blip)
        };

        // Each point can name the picture its series is filled with
        byte[] Bytes(OpenXmlPart part)
        {
            if (!pictures.TryGetValue(part, out var bytes))
            {
                using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
                using var memory = new MemoryStream();
                stream.CopyTo(memory);
                bytes = pictures[part] = memory.ToArray();
            }

            return bytes;
        }
    }

    // An outline's colour and width; null when it draws nothing. One painted with a gradient or a pattern
    // takes the one colour that stands for it.
    ChartStroke? Stroke(OpenXmlElement? line)
    {
        if (line == null ||
            Child(line, "noFill") != null ||
            Paint(line) is not {ColorHex: { } color} paint)
        {
            return null;
        }

        // Up to 1584pt (ST_LineWidth)
        var width = int.TryParse(Attribute(line, "w"), out var emus) &&
                    emus is >= 0 and <= 20_116_800
            ? emus / OoxmlUnits.EmusPerPoint
            : 0.75;
        return new(color, width, paint.Alpha, Attribute(line, "cap") == "rnd");
    }

    string? SolidColor(OpenXmlElement? properties)
    {
        if (Child(properties, "solidFill") is { } solid)
        {
            return ShapeParser.ExtractSolidFillColor(solid, themeColors);
        }

        return null;
    }

    IReadOnlyList<double?> Numbers(OpenXmlElement? values)
    {
        var cache = values?.Descendants().FirstOrDefault(_ => _.LocalName is "numCache" or "numLit");
        if (cache == null)
        {
            return [];
        }

        var points = new SortedDictionary<int, double?>();
        foreach (var point in cache.Elements().Where(_ => _.LocalName == "pt"))
        {
            if (Index(point) is { } index &&
                Number(Child(point, "v")?.InnerText) is { } number)
            {
                points[index] = number;
            }
        }

        return Places(cache, points, null);
    }

    // The points of a cache that hold an error, as Excel writes one it could not work out: #N/A
    static HashSet<int> Errors(OpenXmlElement? values) =>
    [
        .. (values?.Descendants() ?? [])
            .Where(_ => _.LocalName == "pt" && Child(_, "v")?.InnerText.StartsWith('#') == true)
            .Select(Index)
            .OfType<int>()
    ];

    // A cache's points in their places, the places between and after them empty, as far as its ptCount says
    // or its last point stands. The empty ones past a few to each point come out of the chart's allowance,
    // of which the end of a cache takes no more than half, so that points still to come find some left.
    List<T> Places<T>(OpenXmlElement cache, SortedDictionary<int, T> points, T empty)
    {
        var free = freePlaces + 8 * points.Count;
        var places = new List<T>();

        bool Extend(int length, int allowance)
        {
            var added = length - places.Count;
            var charged = Math.Max(0, added - free);
            if (charged > allowance)
            {
                return false;
            }

            free -= added - charged;
            placesLeft -= charged;
            places.AddRange(Enumerable.Repeat(empty, added));
            return true;
        }

        foreach (var (index, value) in points)
        {
            if (!Extend(index, placesLeft))
            {
                break;
            }

            places.Add(value);
        }

        var count = (int) Math.Clamp(Value(Child(cache, "ptCount")) ?? 0, 0, places.Count + free + placesLeft / 2);
        if (count > places.Count)
        {
            Extend(count, placesLeft);
        }

        return places;
    }

    // A point's place in its cache; one before the first is a damaged file's.
    static int? Index(OpenXmlElement point)
    {
        if (int.TryParse(Attribute(point, "idx"), out var index) &&
            index >= 0)
        {
            return index;
        }

        return null;
    }

    // A category axis's labels: cached strings, or cached numbers in their own format.
    List<string> Categories(OpenXmlElement? categories)
    {
        if (categories == null)
        {
            return [];
        }

        var strings = CachedStrings(categories);
        if (strings.Count > 0)
        {
            return strings;
        }

        var cache = categories.Descendants().FirstOrDefault(_ => _.LocalName is "numCache" or "numLit");
        var format = Localize(Child(cache, "formatCode")?.InnerText);
        return
        [
            .. Numbers(categories)
                .Select(_ => _ is { } number ? NumberFormat.Format(number, format, dateSystem).Text : "")
        ];
    }

    // The names of the levels past the innermost, each over the categories from its own place to the next's. One
    // that is empty starts nothing (PowerPoint 16, 2026-12-25).
    static List<List<ChartCategoryGroup>> OuterLevels(OpenXmlElement? categories, int count)
    {
        var levels = new List<List<ChartCategoryGroup>>();
        var cache = categories?.Descendants().FirstOrDefault(_ => _.LocalName == "multiLvlStrCache");
        foreach (var level in (cache?.Elements() ?? []).Where(_ => _.LocalName == "lvl").Skip(1))
        {
            var names = new SortedDictionary<int, string>();
            foreach (var point in level.Elements().Where(_ => _.LocalName == "pt"))
            {
                if (Index(point) is { } index &&
                    index < count &&
                    Child(point, "v")?.InnerText is {Length: > 0} text)
                {
                    names[index] = text;
                }
            }

            if (names.Count > 0)
            {
                levels.Add([.. names.Select(_ => new ChartCategoryGroup(_.Key, _.Value))]);
            }
        }

        return levels;
    }

    // Each category's names in every level, the outmost first: "2024 Q1". A long name over many categories is
    // written for each, so past a million characters they keep their innermost alone.
    static IReadOnlyList<string> Joined(IReadOnlyList<string> categories, List<List<ChartCategoryGroup>> levels)
    {
        if (levels.Count == 0)
        {
            return categories;
        }

        const int mostCharacters = 1_000_000;
        var joined = new List<string>(categories.Count);
        var at = new int[levels.Count];
        var written = 0;
        for (var category = 0; category < categories.Count && written < mostCharacters; category++)
        {
            var names = new List<string>();
            for (var level = levels.Count - 1; level >= 0; level--)
            {
                var groups = levels[level];
                while (at[level] < groups.Count &&
                       groups[at[level]].Start <= category)
                {
                    at[level]++;
                }

                if (at[level] > 0)
                {
                    names.Add(groups[at[level] - 1].Text);
                }
            }

            names.Add(categories[category]);
            joined.Add(string.Join(' ', names.Where(_ => _.Length > 0)));
            written += joined[^1].Length;
        }

        return [.. joined, .. categories.Skip(joined.Count)];
    }

    // Each category's innermost name, over those of the other levels that start at it
    static IReadOnlyList<string> Stacked(IReadOnlyList<string> categories, List<List<ChartCategoryGroup>> levels)
    {
        if (levels.Count == 0)
        {
            return categories;
        }

        var stacked = categories.ToArray();
        foreach (var (start, text) in levels.SelectMany(_ => _))
        {
            stacked[start] += $"\n{text}";
        }

        return stacked;
    }

    List<string> CachedStrings(OpenXmlElement holder)
    {
        var cache = holder.Descendants().FirstOrDefault(_ => _.LocalName is "strCache" or "strLit" or "multiLvlStrCache");
        if (cache == null)
        {
            return [];
        }

        // A multi-level cache lists its innermost level first; the others are OuterLevels
        var level = cache.LocalName == "multiLvlStrCache" ? Child(cache, "lvl") ?? cache : cache;
        var points = new SortedDictionary<int, string>();
        foreach (var point in level.Elements().Where(_ => _.LocalName == "pt"))
        {
            if (Index(point) is { } index)
            {
                points[index] = Child(point, "v")?.InnerText ?? "";
            }
        }

        return Places(cache, points, "");
    }

    // A place outside the chart is none: PowerPoint 16 then leaves the element where it would be (2026-12-25)
    static ChartRect? Rect(OpenXmlElement? manual)
    {
        var moves = Attribute(Child(manual, "xMode"), "val") != "edge";
        if (manual == null ||
            Fraction(Child(manual, "x")) is not { } x ||
            Fraction(Child(manual, "y")) is not { } y ||
            !moves && (x is < 0 or > 1 || y is < 0 or > 1))
        {
            return null;
        }

        return new(x, y, Fraction(Child(manual, "w")) ?? 1 - x, Fraction(Child(manual, "h")) ?? 1 - y)
        {
            Moves = moves
        };
    }

    // A manual layout's fraction of the chart. One a hundred charts away puts nothing in sight, and further
    // out the place overflows and a PDF refuses the whole document.
    static double? Fraction(OpenXmlElement? element) =>
        Value(element) is >= -100 and <= 100 and var fraction ? fraction : null;

    // A CT_Boolean: present with no val means on.
    static bool Truth(string value) =>
        value is "1" or "true";

    static bool On(OpenXmlElement? element) =>
        element != null &&
        (Value(element) ?? 1) == 1;

    static OpenXmlElement? Child(OpenXmlElement? parent, string localName) =>
        parent?.Elements().FirstOrDefault(_ => _.LocalName == localName);

    /// <summary>
    /// A pie of pie's or bar of pie's second plot (ECMA-376 §21.2.2.126): by position, the last
    /// <c>splitPos</c> points; by value, those under it; by percent, those under that share of the
    /// total; custom, the points <c>custSplit</c> names. <c>auto</c> is position, and a split by
    /// position that names no count takes the last two, as PowerPoint's chart-pie-of-pie fixture
    /// does. Probed against PowerPoint for position only.
    /// </summary>
    OfPieSplit OfPie(OpenXmlElement plot, List<ChartSeries> series)
    {
        var values = series.Count > 0 ? series[0].Values : [];
        var splitType = Attribute(Child(plot, "splitType"), "val") ?? "auto";
        var splitPosition = Value(Child(plot, "splitPos"));
        var last = (int) Math.Clamp(splitPosition ?? 2, 0, values.Count);
        var total = values.Sum(_ => _ is > 0 ? _.Value : 0);
        var second = splitType switch
        {
            "val" => Enumerable.Range(0, values.Count).Where(_ => values[_] is { } value && value < (splitPosition ?? 0)).ToList(),
            "percent" => Enumerable.Range(0, values.Count).Where(_ => values[_] is { } value && total > 0 && value / total * 100 < (splitPosition ?? 0)).ToList(),
            "cust" => (Child(plot, "custSplit")?.Elements()
                    .Where(_ => _.LocalName == "secondPiePt")
                    .Select(_ => (int) (Value(_) ?? -1)) ?? [])
                .Where(_ => _ >= 0 && _ < values.Count)
                .Order()
                .ToList(),
            _ => Enumerable.Range(values.Count - last, last).ToList()
        };

        return new(
            Attribute(Child(plot, "ofPieType"), "val") == "bar",
            second.Distinct().ToList(),
            Within(Child(plot, "secondPieSize"), 5, 200) ?? 75,
            Within(Child(plot, "gapWidth"), 0, 500) ?? 150,
            Child(plot, "serLines") is { } join
                ? Stroke(Child(Child(join, "spPr"), "ln")) ?? new ChartStroke("000000", 0.75, 1)
                : null);
    }

    static string? Attribute(OpenXmlElement? element, string localName)
    {
        if (element == null)
        {
            return null;
        }

        foreach (var attribute in element.GetAttributes())
        {
            if (attribute.LocalName == localName)
            {
                return attribute.Value;
            }
        }

        return null;
    }

    static double? Value(OpenXmlElement? element)
    {
        if (Attribute(element, "val") is not { } text)
        {
            return null;
        }

        if (text is "true")
        {
            return 1;
        }

        if (text is "false")
        {
            return 0;
        }

        return Number(text);
    }

    // A setting taken no further than the schema lets it go: a bubble scale of 1E299 drew a bubble without
    // end, and a PDF refuses the whole document.
    static double? Within(OpenXmlElement? element, double low, double high) =>
        Value(element) is { } value ? Math.Clamp(value, low, high) : null;

    // A number the chart can be drawn from. Not a number, an infinity, and a number so near the end of what
    // a double holds that an axis over it is infinite, are none: each left the axis without ticks, or with
    // no end of them.
    static double? Number(string? text)
    {
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
            Math.Abs(number) < 1e300)
        {
            return number;
        }

        return null;
    }
}
