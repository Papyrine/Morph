/// <summary>
/// A chart part damaged, or made to hurt, costs its document no more than the chart: the slide, sheet or
/// page still converts, with the rest of what is on it.
/// </summary>
public class DamagedChartTests
{
    static readonly string fonts = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    static readonly string[] files =
    [
        "powerpoint/chart-bar-column/input.pptx",
        "powerpoint/chart-3d-column/input.pptx",
        "powerpoint/chart-scatter/input.pptx",
        "powerpoint/chart-bubble/input.pptx",
        "excel/to-do-list/input.xlsx",
        "word/chart_column_line/input.docx",
        "word/chart_anchored/input.docx"
    ];

    static readonly Dictionary<string, Func<string, string>> damages = new()
    {
        ["ptCount of two billion"] = _ => Regex.Replace(_, "(ptCount val)=\"\\d+\"", "$1=\"2147483647\""),
        ["ptCount below zero"] = _ => Regex.Replace(_, "(ptCount val)=\"\\d+\"", "$1=\"-5\""),
        ["a point at -1"] = _ => _.Replace("<c:pt idx=\"0\">", "<c:pt idx=\"-1\">"),
        ["a point at two billion"] = _ => _.Replace("<c:pt idx=\"1\">", "<c:pt idx=\"2147483647\">"),
        ["points that are not finite"] = _ => Regex.Replace(_, "<c:v>[\\d.]+</c:v>", "<c:v>1E999</c:v>"),
        ["text of no end"] = _ => Regex.Replace(_, " sz=\"\\d+\"", " sz=\"Infinity\""),
        ["text of a size past the schema's"] = _ => Regex.Replace(_, " sz=\"\\d+\"", " sz=\"2147483647\""),
        ["lines of a width past the schema's"] = _ => Regex.Replace(_, "<a:ln w=\"\\d+\"", "<a:ln w=\"9223372036854775807\""),
        ["scales past the schema's"] = _ => Regex.Replace(_, "(<c:(?:gapWidth|overlap|bubbleScale|gapDepth|depthPercent|hPercent|rotX|rotY|perspective|size) val)=\"-?\\d+\"", "$1=\"1E299\""),
        ["a layout past the chart"] = _ => _.Replace("<c:plotArea><c:layout/>", "<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val=\"inner\"/><c:x val=\"1E299\"/><c:y val=\"-1E299\"/><c:w val=\"1E299\"/><c:h val=\"1E299\"/></c:manualLayout></c:layout>"),
        ["a unit that never arrives"] = _ => Regex.Replace(_, "(<c:valAx>.*?)(<c:crossAx )", "$1<c:majorUnit val=\"1E-300\"/>$2", RegexOptions.Singleline),
        ["xml cut short"] = _ => _[..(_.Length * 2 / 3)],
        ["not xml at all"] = _ => "not xml"
    };

    public static IEnumerable<(string File, string Damage)> Cases() =>
        files.SelectMany(file => damages.Keys.Select(_ => (file, _)));


    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task ADamagedChart_LeavesItsDocument(string file, string damage)
    {
        var bytes = ChartPackage.Change(file, damages[damage]);
        var options = new ImageExportOptions
        {
            Dpi = 24,
            FontDirectory = fonts
        };
        var pages = await Task
            .Run(() => Path.GetExtension(file) switch
            {
                ".pptx" => new SkiaPowerPointConverter().ConvertToImageData(new MemoryStream(bytes), options),
                ".xlsx" => new SkiaExcelConverter().ConvertToImageData(new MemoryStream(bytes), options),
                _ => new SkiaDocumentConverter().ConvertToImageData(new MemoryStream(bytes), options)
            })
            .WaitAsync(TimeSpan.FromSeconds(60));

        await Assert.That(pages.Count).IsGreaterThan(0);
    }

    // Skia passes over an infinite size; Krilla refuses one, and the whole document with it
    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task ADamagedChart_LeavesItsPdf(string file, string damage)
    {
        var bytes = ChartPackage.Change(file, damages[damage]);
        var options = new PdfExportOptions
        {
            FontDirectory = fonts
        };
        var pdf = await Task
            .Run(() => Path.GetExtension(file) switch
            {
                ".pptx" => PdfPowerPointConverter.ConvertToPdf(new MemoryStream(bytes), options),
                ".xlsx" => PdfExcelConverter.ConvertToPdf(new MemoryStream(bytes), options),
                _ => PdfDocumentConverter.ConvertToPdf(new MemoryStream(bytes), options)
            })
            .WaitAsync(TimeSpan.FromSeconds(60));

        await Assert.That(pdf.Length).IsGreaterThan(0);
    }

    // ST_TextFontSize runs from 1 to 4000 points, ST_LineWidth to 1584
    [Test]
    [Arguments("Infinity")]
    [Arguments("-Infinity")]
    [Arguments("NaN")]
    [Arguments("-900")]
    [Arguments("0")]
    [Arguments("2147483647")]
    public async Task ATextSizePastTheSchema_IsNotTaken(string size)
    {
        var text = ChartXml.ValueAxis(extra: $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size}\"/></a:pPr></a:p></c:txPr>");
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2 3")), ChartXml.CategoryAxis() + text));

        await Assert.That(chart.ValueAxis!.Text.SizePoints).IsEqualTo(9);
    }

    [Test]
    [Arguments("9223372036854775807")]
    [Arguments("1E-300")]
    [Arguments("-12700")]
    [Arguments("20116801")]
    public async Task ALineWidthPastTheSchema_IsNotTaken(string width)
    {
        var line = ChartXml.Series(0, "1 2 3", properties: $"<a:ln w=\"{width}\">{ChartXml.Solid("FF0000")}</a:ln>");
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Lines(line)));

        // As wide as one that does not say
        await Assert.That(chart.Series[0].Line!.WidthPoints).IsEqualTo(1.5);
    }

    [Test]
    [Arguments("1E299", 500)]
    [Arguments("-1E299", 0)]
    [Arguments("Infinity", 150)]
    [Arguments("80", 80)]
    public async Task AGapWidthPastTheSchema_StopsAtItsEnd(string gap, double expected)
    {
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2 3")))
            .Replace("<c:gapWidth val=\"0\"/>", $"<c:gapWidth val=\"{gap}\"/>"));

        await Assert.That(chart.GapWidthPercent).IsEqualTo(expected);
    }

    // Measured before the bound: a ptCount of 100 million cost 1.6GB for the values and as much again for
    // the names, from 900 bytes of XML.
    [Test]
    public async Task APointCount_BuysNoMemory()
    {
        var chart = ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2 3", categories: ChartXml.Categories(["a", "b", "c"]))))
            .Replace("<c:ptCount val=\"3\"/>", "<c:ptCount val=\"100000000\"/>");
        var before = GC.GetAllocatedBytesForCurrentThread();
        var model = ChartXml.Read(chart);
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        await Assert.That(allocated).IsLessThan(5_000_000);
        await Assert.That(model.Series[0].Values.Take(3)).IsEquivalentTo(new double?[] {1, 2, 3});
    }

    // A chart of many series, each claiming a count of its own, is bounded as a whole
    [Test]
    public async Task ManySeriesPointCounts_BuyNoMemoryBetweenThem()
    {
        var series = string.Concat(Enumerable.Repeat(ChartXml.Series(0, "1 2 3"), 500));
        var chart = ChartXml.Space(ChartXml.Bars(series))
            .Replace("<c:ptCount val=\"3\"/>", "<c:ptCount val=\"100000\"/>");
        var model = ChartXml.Read(chart);

        await Assert.That(model.Series.Sum(_ => _.Values.Count)).IsLessThan(100_000);
        await Assert.That(model.Series.All(_ => _.Values.Count >= 3)).IsTrue();
    }

    // The range runs on past its data: PowerPoint keeps the places of the blank cells
    [Test]
    public async Task BlankPlacesAfterTheLastPoint_AreKept()
    {
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2 3 - -"))));

        await Assert.That(chart.Series[0].Values.Count).IsEqualTo(5);
    }

    [Test]
    public async Task APointBeforeTheFirst_IsLeftOut()
    {
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2 3")))
            .Replace("<c:pt idx=\"0\"><c:v>1<", "<c:pt idx=\"-1\"><c:v>1<"));

        await Assert.That(chart.Series[0].Values).IsEquivalentTo(new double?[] {null, 2, 3});
    }

    // A pie gives each of its points a colour of its own
    [Test]
    public async Task TheLookOfAPointBeforeTheFirst_IsLeftOut()
    {
        var look = $"<c:dPt><c:idx val=\"-1\"/><c:spPr>{ChartXml.Solid("00B050")}</c:spPr></c:dPt>";
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Pie(ChartXml.Series(0, "1 2 3", extra: look)), axes: ""));

        await Assert.That(chart.Series[0].Points.Keys).IsEquivalentTo([0, 1, 2]);
    }
}
