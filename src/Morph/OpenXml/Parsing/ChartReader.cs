using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Reads a chart part (<c>c:chartSpace</c>) into a <see cref="ChartModel"/>: the first plot of its plot
/// area (any flat or 3-D kind in <see cref="plotKinds"/>), with any bar, line or area plots after it as
/// overlays, the series' cached values and categories, and the look of the axes, legend, title and data
/// labels. Elements are found by local name, so a chart written with literals
/// (<c>c:numLit</c>) reads as one written with references, and one Excel wraps in
/// <c>mc:AlternateContent</c> as one it does not.
///
/// Absent text formatting takes Excel's chart style defaults: the theme's minor font, 9pt labels and
/// 14pt titles, in 65% black (595959).
/// </summary>
sealed class ChartReader(ThemeColors? themeColors, ThemeFonts? themeFonts, CultureInfo? culture = null)
{
    const string defaultTextColor = "595959";

    // Office 2013's chart extensions, where a resized data label keeps its box (c15:layout).
    const string c15Namespace = "http://schemas.microsoft.com/office/drawing/2012/chart";

    // A format code as the culture shows it: the system short date in its own order (NumberFormat.Localize).
    string? Localize(string? code) =>
        NumberFormat.Localize(code, culture ?? CultureInfo.InvariantCulture);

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

        var text = TextStyle(Child(chartSpace, "txPr"), new(themeFonts?.MinorFont ?? "Calibri", 10, defaultTextColor, false, false));
        var labelText = text with
        {
            SizePoints = Child(chartSpace, "txPr") == null ? 9 : text.SizePoints
        };

        var axes = plotArea.Elements().Where(_ => _.LocalName is "catAx" or "valAx" or "dateAx" or "serAx").ToList();
        var palette = Enumerable.Range(1, 6).Select(_ => themeColors?.ResolveColor($"accent{_}") ?? defaultPalette[_ - 1]).ToList();
        var plots = new List<ChartModel>();
        OpenXmlElement? primaryValueAxis = null;
        foreach (var plot in plotArea.Elements().Where(_ => plotKinds.ContainsKey(_.LocalName)))
        {
            var model = Plot(chart!, plot, axes, labelText, text, palette, ref primaryValueAxis);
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
            Legend = Child(chart, "legend") is { } legend ? Legend(legend, labelText) : null,
            Title = Child(chart, "title") is { } title &&
                    !autoTitleDeleted
                ? Title(title, text, [.. plots.SelectMany(_ => _.Series)])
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
        ChartTextStyle labelText,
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
        foreach (var ser in plot.Elements().Where(_ => _.LocalName == "ser"))
        {
            if (categories.Count == 0)
            {
                categories = Categories(Child(ser, "cat"));
            }

            // A series that does not say is smoothed, in PowerPoint 16 (probed 2026-12-24). A radar's never is
            series.Add(Series(ser, labelText, AutoMarker(kind, plot), Child(plot, "dLbls")) with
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

        var is3D = plot.LocalName.Contains("3D", StringComparison.Ordinal);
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
            Categories = categories,
            Series = series,
            Secondary = secondary,
            PointsOnTicks = kind is ChartKind.Line or ChartKind.Area or ChartKind.Stock &&
                            Attribute(Child(valueAxisElement, "crossBetween"), "val") == "midCat",
            RadarFilled = Attribute(Child(plot, "radarStyle"), "val") == "filled",
            CategoryAxis = categoryAxisElement != null ? Axis(categoryAxisElement, labelText) : null,
            ValueAxis = valueAxisElement != null
                ? Axis(valueAxisElement, labelText) with
                {
                    // Across dates it is a date, which the categories are not read as
                    CrossesAt = categoryAxisElement?.LocalName == "dateAx" ? null : Value(Child(valueAxisElement, "crossesAt"))
                }
                : null,
            SeriesAxis = is3D && axes.FirstOrDefault(_ => _.LocalName == "serAx") is { } seriesAxis ? Axis(seriesAxis, labelText) : null,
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
    // turns not at all, anything else 15 and 20; axes stay at right angles unless rAngAx says otherwise.
    ChartView3D View3D(OpenXmlElement chart, OpenXmlElement plot, ChartKind kind, ChartGrouping grouping)
    {
        var view = Child(chart, "view3D");
        var pie = kind == ChartKind.Pie;
        var rows = plot.LocalName switch
        {
            "bar3DChart" => Attribute(Child(plot, "grouping"), "val") == "standard",
            "area3DChart" or "line3DChart" => grouping == ChartGrouping.Clustered,
            "surface3DChart" => true,
            _ => false
        };

        return new()
        {
            RotateX = Within(Child(view, "rotX"), -90, 90) ?? (pie ? 30 : 15),
            RotateY = Within(Child(view, "rotY"), -360, 360) ?? (pie ? 0 : 20),
            Perspective = Within(Child(view, "perspective"), 0, 240) ?? 30,
            RightAngleAxes = Child(view, "rAngAx") is { } rightAngles ? On(rightAngles) : !pie,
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
    ChartSeries Series(OpenXmlElement ser, ChartTextStyle labelText, ChartMarker? automaticMarker, OpenXmlElement? plotLabels = null)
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
            Labels = (Child(ser, "dLbls") ?? plotLabels) is { } labels ? DataLabels(labels, labelText, CellTexts(ser)) : null
        };
    }

    ChartDataLabels? DataLabels(OpenXmlElement labels, ChartTextStyle labelText, Dictionary<int, string> cellTexts)
    {
        if (On(Child(labels, "delete")))
        {
            return null;
        }

        var block = LabelSettings(
            labels,
            new()
            {
                Text = labelText
            });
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

            // It takes the series' format, look and separator where it has none, but not its place
            var own = LabelSettings(label, block);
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
    ChartDataLabels LabelSettings(OpenXmlElement labels, ChartDataLabels inherited)
    {
        bool Shown(string flag) =>
            Child(labels, flag) is not { } element || On(element);

        return new()
        {
            ShowValue = Shown("showVal"),
            ShowPercent = Shown("showPercent"),
            ShowCategory = Shown("showCatName"),
            ShowSeries = Shown("showSerName"),
            FormatCode = Localize(Attribute(Child(labels, "numFmt"), "formatCode")) ?? inherited.FormatCode,
            Separator = Child(labels, "separator")?.InnerText ?? inherited.Separator,
            Position = Attribute(Child(labels, "dLblPos"), "val"),
            Text = TextStyle(Child(labels, "txPr") ?? Child(Child(labels, "tx"), "rich"), inherited.Text)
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

    ChartAxis Axis(OpenXmlElement axis, ChartTextStyle labelText)
    {
        var scaling = Child(axis, "scaling");
        return new()
        {
            Deleted = On(Child(axis, "delete")),
            Reversed = Attribute(Child(scaling, "orientation"), "val") == "maxMin",
            Minimum = Value(Child(scaling, "min")),
            Maximum = Value(Child(scaling, "max")),
            MajorUnit = Value(Child(axis, "majorUnit")),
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
            Text = TextStyle(Child(axis, "txPr"), labelText),
            Line = Stroke(Child(Child(axis, "spPr"), "ln")),
            MajorGridlines = Child(axis, "majorGridlines") is { } gridlines
                ? Stroke(Child(Child(gridlines, "spPr"), "ln")) ?? new ChartStroke("D9D9D9", 0.75, 1)
                : null
        };
    }

    ChartLegend Legend(OpenXmlElement legend, ChartTextStyle labelText)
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
        return new(position, Rect(layout), TextStyle(Child(legend, "txPr"), labelText))
        {
            Sized = Fraction(Child(layout, "w")) is > 0 && Fraction(Child(layout, "h")) is > 0,
            Overlay = Overlaid(legend)
        };
    }

    // Whether a title or a legend stands over the plot rather than beside it. One that does not say does, in
    // PowerPoint 16 (probed 2026-12-24).
    static bool Overlaid(OpenXmlElement element) =>
        Child(element, "overlay") is not { } overlay || On(overlay);

    ChartText? Title(OpenXmlElement title, ChartTextStyle text, List<ChartSeries> series)
    {
        var rich = Child(Child(title, "tx"), "rich");
        var style = TextStyle(Child(title, "txPr") ?? rich, text with
        {
            SizePoints = 14
        });
        // A title with no text of its own reads as its one series' name, or as Office's placeholder
        // "Chart Title" over several series, which PowerPoint, Word and Excel all draw.
        string? content;
        if (rich == null)
        {
            content = series.Count == 1
                ? series[0].Name
                : "Chart Title";
        }
        else
        {
            content = string.Join(
                '\n',
                rich.Elements()
                    .Where(_ => _.LocalName == "p")
                    .Select(_ => string.Concat(_.Descendants<A.Text>()
                        .Select(_ => _.Text))));
        }

        if (string.IsNullOrWhiteSpace(content))
        {
            return null;
        }

        return new(content, style, Rect(Child(Child(title, "layout"), "manualLayout")))
        {
            Overlay = Overlaid(title)
        };
    }

    // The default run properties of a text body (c:txPr, or a rich title's first paragraph) over what the
    // label inherits.
    ChartTextStyle TextStyle(OpenXmlElement? body, ChartTextStyle inherited)
    {
        var defaults = body?.Descendants().FirstOrDefault(_ => _.LocalName == "defRPr");
        if (defaults == null)
        {
            return inherited;
        }

        // 1 to 4000pt (ST_TextFontSize). An endless size lost a PDF its whole document, and cost
        // ImageSharp its memory.
        var size = Number(Attribute(defaults, "sz")) is >= 100 and <= 400_000 and var hundredths
            ? hundredths / 100
            : inherited.SizePoints;
        var family = Attribute(Child(defaults, "latin"), "typeface") switch
        {
            null or "" => inherited.FontFamily,
            "+mn-lt" => themeFonts?.MinorFont ?? inherited.FontFamily,
            "+mj-lt" => themeFonts?.MajorFont ?? inherited.FontFamily,
            { } named => named
        };

        return new(
            family,
            size,
            SolidColor(defaults) ?? inherited.ColorHex,
            Attribute(defaults, "b") is { } bold ? bold == "1" : inherited.Bold,
            Attribute(defaults, "i") is { } italic ? italic == "1" : inherited.Italic);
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

    List<string> CachedStrings(OpenXmlElement holder)
    {
        var cache = holder.Descendants().FirstOrDefault(_ => _.LocalName is "strCache" or "strLit" or "multiLvlStrCache");
        if (cache == null)
        {
            return [];
        }

        // A multi-level cache lists its innermost level first, which is the one the axis labels.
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

    static ChartRect? Rect(OpenXmlElement? manual)
    {
        if (manual == null ||
            Fraction(Child(manual, "x")) is not { } x ||
            Fraction(Child(manual, "y")) is not { } y)
        {
            return null;
        }

        return new(x, y, Fraction(Child(manual, "w")) ?? 1 - x, Fraction(Child(manual, "h")) ?? 1 - y);
    }

    // A manual layout's fraction of the chart. One a hundred charts away puts nothing in sight, and further
    // out the place overflows and a PDF refuses the whole document.
    static double? Fraction(OpenXmlElement? element) =>
        Value(element) is >= -100 and <= 100 and var fraction ? fraction : null;

    // A CT_Boolean: present with no val means on.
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
    static OfPieSplit OfPie(OpenXmlElement plot, List<ChartSeries> series)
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
            Within(Child(plot, "gapWidth"), 0, 500) ?? 150);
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
