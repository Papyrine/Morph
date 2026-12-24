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
}
