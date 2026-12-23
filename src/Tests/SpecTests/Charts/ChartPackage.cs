/// <summary>A corpus file with the XML of its charts changed, and nothing else in it.</summary>
static class ChartPackage
{
    public static byte[] Change(string file, Func<string, string> change)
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
                    writer.Write(change(reader.ReadToEnd()));
                }
                else
                {
                    from.CopyTo(to);
                }
            }
        }

        return buffer.ToArray();
    }

    /// <summary>
    /// The slices the HTML exporter draws business-plans/12's inline doughnut with, its chart's XML changed.
    /// </summary>
    public static IReadOnlyList<GroupShape> Slices(Func<string, string> change)
    {
        var bytes = Change("word/business-plans/12/input.docx", change);
        return Runs(DocumentConverter.Parse(new MemoryStream(bytes), null).Elements)
            .Single(_ => _.InlineChart != null)
            .InlineShapeGroup!
            .Shapes;
    }

    static IEnumerable<Run> Runs(IEnumerable<DocumentElement> elements) =>
        elements.SelectMany(_ => _ switch
        {
            ParagraphElement paragraph => paragraph.Runs,
            TableElement table => table.Rows.SelectMany(row => row.Cells).SelectMany(cell => Runs(cell.Content)),
            _ => []
        });
}
