/// <summary>
/// Where Word and PowerPoint stand the parts of a chart whose layout is their own to choose: the plot 11pt
/// inside whatever the title and the legend leave, the legend in a box 6pt from the edge, the axis's labels
/// out of the plot's margin. The numbers were read off PowerPoint 16's pictures at 4px a point and off Word
/// 16's PDFs of the same charts (2026-12-24), which agree to 0.25pt; those given to a hundredth are the
/// PDFs'. The chart is 840 by 460pt unless a test says otherwise.
/// </summary>
public class ChartMarginTests
{
    const string plotColor = "FF00FF";
    const string seriesColor = "0000FF";

    static ChartTextStyle Text(double size, string face = "Calibri") => new(face, size, "000000", false, false);

    static ChartModel Pie(params string[] categories) => new()
    {
        Kind = ChartKind.Pie,
        Categories = categories.Length == 0 ? ["HH", "HH", "HH", "HH"] : categories,
        Series =
        [
            new()
            {
                Values = [.. Enumerable.Repeat<double?>(1, Math.Max(4, categories.Length))]
            }
        ],
        Text = Text(12),
        Palette = [seriesColor]
    };

    // Values to 5 on an axis that is given no bounds, so it is labelled 0 to 6
    static ChartModel Columns(double? labels) => new()
    {
        Kind = ChartKind.Bar,
        Categories = ["HH", "HH", "HH", "HH"],
        Series =
        [
            new()
            {
                Name = "HH",
                Values = [4.3, 2.5, 3.5, 5]
            }
        ],
        Text = Text(12),
        Palette = [seriesColor],
        Plot = new(new ChartPaint(plotColor), null),
        CategoryAxis = Axis(labels),
        ValueAxis = Axis(labels)
    };

    static ChartAxis Axis(double? labels) => new()
    {
        Deleted = labels == null,
        Text = Text(labels ?? 12)
    };

    static (float Left, float Top, float Right, float Bottom) Round(IEnumerable<PlacedShape> shapes, float width, float height)
    {
        // A rectangle is drawn as its box, with no outline of its own
        var points = shapes
            .SelectMany(_ => _.Shape.Subpaths == null
                ? [(_.X, _.Y), (X: _.X + _.Width, Y: _.Y + _.Height)]
                : ChartDrawing.Outline(_))
            .ToList();
        return (points.Min(_ => _.X), points.Min(_ => _.Y), width - points.Max(_ => _.X), height - points.Max(_ => _.Y));
    }

    static (float Left, float Top, float Right, float Bottom) PlotOf(ChartModel chart, float width = 840, float height = 460)
    {
        var plot = ChartDrawing.Of(chart, width, height).Filled(plotColor).Single();
        return (plot.X, plot.Y, width - plot.X - plot.Width, height - plot.Y - plot.Height);
    }

    static List<PlacedShape> KeysOf(ChartModel chart, float width = 840, float height = 460) =>
        [.. ChartDrawing.Of(chart, width, height).Shapes.Where(_ => _.Shape.FillColorHex == seriesColor && _.Width < 40 && _.Height < 40)];

    static async Task Are((float Left, float Top, float Right, float Bottom) margins, double left, double top, double right, double bottom, float within = 0.3f)
    {
        await Assert.That(margins.Left).IsEqualTo((float) left).Within(within);
        await Assert.That(margins.Top).IsEqualTo((float) top).Within(within);
        await Assert.That(margins.Right).IsEqualTo((float) right).Within(within);
        await Assert.That(margins.Bottom).IsEqualTo((float) bottom).Within(within);
    }

    [Test]
    [Arguments(840, 460, 201, 11)]
    [Arguments(420, 230, 106, 11)]
    [Arguments(300, 460, 11, 91)]
    public async Task APie_StandsElevenPointsInside(int width, int height, double left, double top)
    {
        foreach (var hole in new[]
                 {
                     0d, 50
                 })
        {
            var pie = Pie() with
            {
                Kind = hole > 0 ? ChartKind.Doughnut : ChartKind.Pie,
                HolePercent = hole
            };
            await Are(Round(ChartDrawing.Of(pie, width, height).Shapes, width, height), left, top, left, top);
        }
    }

    [Test]
    public async Task APlotWithNoLabels_StandsElevenPointsInside() =>
        await Are(PlotOf(Columns(null)), 11, 11, 11, 11, 0.01f);

    [Test]
    [Arguments("Calibri", 18, 41.97)]
    [Arguments("Calibri", 48, 78.59)]
    [Arguments("Arial", 18, 40.7)]
    [Arguments("Arial", 48, 75.19)]
    [Arguments("Batang", 18, 43.4)]
    [Arguments("Batang", 48, 82.4)]
    public async Task ATitle_TakesItsLineAndNinePoints(string face, double size, double top)
    {
        var plot = PlotOf(Columns(null) with
        {
            Title = new("HH", Text(size, face))
        });

        await Are(plot, 11, top, 11, 11, 0.1f);
    }

    // Under what the title takes the plot stands as it does in a chart without one, and so does the legend
    [Test]
    public async Task ATitle_LeavesTheRestAChartOfItsOwn()
    {
        var alone = PlotOf(Columns(12));
        var titled = Columns(12) with
        {
            Title = new("HH", Text(18)),
            Legend = new(ChartLegendPosition.Right, null, Text(12))
        };
        var under = PlotOf(titled);

        await Assert.That(under.Top - alone.Top).IsEqualTo(30.97f).Within(0.1f);
        await Assert.That(under.Bottom).IsEqualTo(alone.Bottom);

        var key = KeysOf(titled).Single();
        await Assert.That(key.Y + key.Height / 2).IsEqualTo(230 + 30.97f / 2).Within(0.1f);
    }

    [Test]
    [Arguments(12, 23.71, 12.32, 11, 28.77)]
    [Arguments(24, 40.93, 19.65, 11, 51.03)]
    public async Task AnAxissLabels_ComeOutOfTheMargin(double size, double left, double top, double right, double bottom) =>
        await Are(PlotOf(Columns(size)), left, top, right, bottom, 0.15f);

    [Test]
    [Arguments(12, 32.58, 14.04, 28.77)]
    [Arguments(24, 58.67, 17.09, 51.03)]
    public async Task ABarsLabels_ComeOutOfTheMargin(double size, double left, double right, double bottom) =>
        await Are(
            PlotOf(Columns(size) with
            {
                Horizontal = true
            }),
            left,
            11,
            right,
            bottom,
            0.15f);

    // Half a label over each end of the axis, the foot's as the top's
    [Test]
    [Arguments(12, 12.25)]
    [Arguments(24, 19.75)]
    public async Task ValueLabelsAlone_HangOverBothEnds(double size, double over)
    {
        var plot = PlotOf(Columns(size) with
        {
            CategoryAxis = Axis(null)
        });

        await Assert.That(plot.Top).IsEqualTo((float) over).Within(0.15f);
        await Assert.That(plot.Bottom).IsEqualTo((float) over).Within(0.15f);
    }

    // The box is its widest entry's, whatever the chart's size
    [Test]
    [Arguments(12, "HH", 51.25, 11.5)]
    [Arguments(18, "HH", 65.25, 13.25)]
    [Arguments(24, "HH", 79.25, 14.75)]
    [Arguments(36, "HH", 107.5, 18.25)]
    [Arguments(12, "HHHHHH", 81, 11.5)]
    public async Task ASideLegend_TakesItsBoxAndSixPoints(double size, string text, double taken, double key)
    {
        foreach (var (width, height) in new[]
                 {
                     (840, 460), (300, 460)
                 })
        {
            foreach (var position in new[]
                     {
                         ChartLegendPosition.Left, ChartLegendPosition.Right
                     })
            {
                var chart = Columns(null) with
                {
                    Legend = new(position, null, Text(size)),
                    Series =
                    [
                        new()
                        {
                            Name = text,
                            Values = [1, 2, 3, 4]
                        }
                    ]
                };
                var plot = PlotOf(chart, width, height);
                var swatch = KeysOf(chart, width, height).Single();
                if (position == ChartLegendPosition.Left)
                {
                    await Are(plot, taken, 11, 11, 11);
                    await Assert.That(swatch.X).IsEqualTo((float) key).Within(0.3f);
                }
                else
                {
                    await Are(plot, 11, 11, taken, 11);
                    await Assert.That(swatch.X).IsEqualTo((float) (width - taken + 5 + key)).Within(0.3f);
                }

                await Assert.That(swatch.Y + swatch.Height / 2).IsEqualTo(height / 2f).Within(0.01f);
            }
        }
    }

    // 0.45 of the face's ascent and descent, square
    [Test]
    [Arguments("Calibri", 0.5493)]
    [Arguments("Arial", 0.5027)]
    [Arguments("Aptos", 0.5493)]
    [Arguments("Batang", 0.45)]
    [Arguments("Impact", 0.5489)]
    public async Task ASquareKey_GoesByItsFace(string face, double size)
    {
        foreach (var key in KeysOf(Pie() with
                 {
                     Legend = new(ChartLegendPosition.Right, null, Text(48, face))
                 }))
        {
            await Assert.That(key.Width / 48).IsEqualTo((float) size).Within(0.001f);
            await Assert.That(key.Height).IsEqualTo(key.Width);
        }
    }

    // A legend that keys a line gives every key a stroke's room, the same at any size
    [Test]
    [Arguments(12, 62)]
    [Arguments(24, 77)]
    public async Task ALineKeyedLegend_TakesAStrokesRoom(double size, double taken)
    {
        var chart = Columns(null) with
        {
            Kind = ChartKind.Line,
            Legend = new(ChartLegendPosition.Left, null, Text(size))
        };

        await Are(PlotOf(chart), taken, 11, 11, 11);
        await Assert.That(KeysOf(chart).Min(_ => _.X)).IsEqualTo(9.5f).Within(0.1f);
    }

    [Test]
    [Arguments(12, 37.5, 16.25)]
    [Arguments(24, 52.1, 23.5)]
    public async Task ALegendAcross_TakesItsLineAndTwelvePoints(double size, double taken, double middle)
    {
        var top = Columns(null) with
        {
            Legend = new(ChartLegendPosition.Top, null, Text(size))
        };
        var foot = top with
        {
            Legend = new(ChartLegendPosition.Bottom, null, Text(size))
        };
        await Are(PlotOf(top), 11, taken, 11, 11);
        await Are(PlotOf(foot), 11, 11, 11, taken);

        var above = KeysOf(top).Single();
        var under = KeysOf(foot).Single();
        await Assert.That(above.Y + above.Height / 2).IsEqualTo((float) middle).Within(0.1f);
        await Assert.That(460 - under.Y - under.Height / 2).IsEqualTo((float) middle).Within(0.1f);
    }

    // The first key's left and the distance from each key to the next. The gaps are all the same in one
    // legend, and wider for more entries and for longer ones.
    [Test]
    [Arguments("Calibri", 24, "HH HH", 367.31, 63.78)]
    [Arguments("Calibri", 24, "HH HH HH HH HH", 267.89, 65.66)]
    [Arguments("Calibri", 24, "HHHH HHHH", 335.5, 97.5)]
    [Arguments("Calibri", 24, "H HHHH HH HHHHHH", 259.5, 73.25)]
    [Arguments("Calibri", 12, "HHHHHHHHH HHHHHHHHH HHHHHHHHH HHHHHHHHH", 243.75, 93.33)]
    [Arguments("Calibri", 12, "HH HH HH HH HH HH HH HH", 294, 33.14)]
    [Arguments("Arial", 24, "HH HH", 364.07, 66.63)]
    [Arguments("Arial", 24, "HH HH HH HH HH", 260.21, 68.59)]
    public async Task ALegendsRow_IsSpacedByAllItsEntries(string face, double size, string entries, double first, double pitch)
    {
        var keys = KeysOf(Pie(entries.Split(' ')) with
        {
            Legend = new(ChartLegendPosition.Bottom, null, Text(size, face))
        });

        await Assert.That(keys[0].X).IsEqualTo((float) first).Within(0.6f);
        await Assert.That((keys[^1].X - keys[0].X) / (keys.Count - 1)).IsEqualTo((float) pitch).Within(0.25f);
    }

    // A chart printed smaller than life has everything smaller with it
    [Test]
    public async Task TheMargins_ShrinkWithTheChart()
    {
        var chart = Columns(12) with
        {
            Title = new("HH", Text(18)),
            Legend = new(ChartLegendPosition.Right, null, Text(12))
        };
        var life = ChartDrawing.Of(chart, 840, 460).Filled(plotColor).Single();
        var half = ChartDrawing.Of(chart, 420, 230, 0.5).Filled(plotColor).Single();

        await Assert.That(half.X).IsEqualTo(life.X / 2).Within(0.1f);
        await Assert.That(half.Y).IsEqualTo(life.Y / 2).Within(0.1f);
        await Assert.That(half.Width).IsEqualTo(life.Width / 2).Within(0.2f);
        await Assert.That(half.Height).IsEqualTo(life.Height / 2).Within(0.2f);
    }

    // The web's five spokes, the first straight up
    [Test]
    [Arguments(null, 11, 211.5)]
    [Arguments(12, 23.86, 223.93)]
    [Arguments(24, 42.31, 241.48)]
    public async Task ARadar_LeavesALabelOverItsFirstSpoke(int? labels, double top, double left)
    {
        const string web = "00FF00";
        var chart = Columns(labels) with
        {
            Kind = ChartKind.Radar,
            Categories = ["HH", "HH", "HH", "HH", "HH"],
            Series =
            [
                new()
                {
                    Values = [1, 2, 3, 4, 5]
                }
            ],
            ValueAxis = new()
            {
                Deleted = true,
                Text = Text(12),
                MajorGridlines = new(web, 0.25, 1)
            }
        };
        var spokes = ChartDrawing.Of(chart, 840, 460).Strokes(web).SelectMany(_ => new[]
        {
            _.From, _.To
        }).ToList();

        await Assert.That(spokes.Min(_ => _.Y)).IsEqualTo((float) top).Within(0.3f);
        await Assert.That(spokes.Min(_ => _.X)).IsEqualTo((float) left).Within(0.3f);
    }

    // Two thirds of the second plot's width at a gap of 100%
    [Test]
    [Arguments(false, 0.5)]
    [Arguments(true, 0.25)]
    public async Task ASplitPie_StandsItsSecondPlotOff(bool bar, double gap)
    {
        var chart = Pie("One", "Two", "Three", "Four", "Five") with
        {
            OfPie = new(bar, [3, 4], 75, 100)
        };
        var shapes = ChartDrawing.Of(chart, 840, 460).Shapes.Where(_ => _.Shape.FillColorHex != null).ToList();
        var parts = shapes.Select(_ => Round([_], 840, 460)).ToList();
        var second = parts.TakeLast(2).Min(_ => _.Left);
        var first = parts.SkipLast(2).ToList();
        var right = 840 - first.Min(_ => _.Right);
        var diameter = right - first.Min(_ => _.Left);

        await Assert.That((second - right) / diameter).IsEqualTo((float) gap).Within(0.01f);
    }
}
