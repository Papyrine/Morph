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
        ["a unit that never arrives"] = _ => Regex.Replace(_, "(<c:valAx>.*?)(<c:crossAx )", "$1<c:majorUnit val=\"1E-300\"/>$2", RegexOptions.Singleline),
        ["xml cut short"] = _ => _[..(_.Length * 2 / 3)],
        ["not xml at all"] = _ => "not xml"
    };

    public static IEnumerable<(string File, string Damage)> Cases() =>
        files.SelectMany(file => damages.Keys.Select(_ => (file, _)));

    static byte[] Damaged(string file, Func<string, string> damage)
    {
        using var source = new ZipArchive(File.OpenRead(ProjectFiles.ProjectDirectory + "Inputs" + file), ZipArchiveMode.Read);
        var buffer = new MemoryStream();
        using (var target = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in source.Entries)
            {
                using var from = entry.Open();
                using var to = target.CreateEntry(entry.FullName).Open();
                if (Regex.IsMatch(entry.FullName, "charts/chart\\d+\\.xml$"))
                {
                    using var reader = new StreamReader(from);
                    using var writer = new StreamWriter(to);
                    writer.Write(damage(reader.ReadToEnd()));
                }
                else
                {
                    from.CopyTo(to);
                }
            }
        }

        return buffer.ToArray();
    }

    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task ADamagedChart_LeavesItsDocument(string file, string damage)
    {
        var bytes = Damaged(file, damages[damage]);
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
}
