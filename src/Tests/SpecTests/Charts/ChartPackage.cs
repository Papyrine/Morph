/// <summary>
/// A corpus file with the XML of its charts changed, and nothing else in it, unless the charts are given a
/// picture to fill something with: a PNG they each know as <c>rIdFill</c>.
/// </summary>
static class ChartPackage
{
    const string relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    const string image = "<Relationship Id=\"rIdFill\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"/media/fill.png\"/>";

    public static byte[] Change(string file, Func<string, string> change, byte[]? picture = null)
    {
        using var source = new ZipArchive(File.OpenRead(ProjectFiles.ProjectDirectory + "Inputs" + file), ZipArchiveMode.Read);
        var buffer = new MemoryStream();
        using (var target = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in source.Entries)
            {
                if (Regex.IsMatch(entry.FullName, "charts/chart\\d+\\.xml$"))
                {
                    Write(entry.FullName, change(Read(entry)));
                }
                else if (picture != null && Regex.IsMatch(entry.FullName, "charts/_rels/chart\\d+\\.xml\\.rels$"))
                {
                    Write(entry.FullName, Read(entry).Replace("</Relationships>", image + "</Relationships>"));
                }
                else if (picture != null && entry.FullName == "[Content_Types].xml")
                {
                    var types = Regex.Replace(Read(entry), "<Default Extension=\"png\"[^>]*>", "");
                    Write(entry.FullName, types.Replace("</Types>", "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>"));
                }
                else
                {
                    using var from = entry.Open();
                    using var to = target.CreateEntry(entry.FullName).Open();
                    from.CopyTo(to);
                }
            }

            if (picture != null)
            {
                using (var stream = target.CreateEntry("media/fill.png").Open())
                {
                    stream.Write(picture);
                }

                foreach (var chart in source.Entries.Where(_ => Regex.IsMatch(_.FullName, "charts/chart\\d+\\.xml$")))
                {
                    var name = chart.FullName.Replace("charts/", "charts/_rels/") + ".rels";
                    if (source.GetEntry(name) == null)
                    {
                        Write(name, $"<Relationships xmlns=\"{relationships}\">{image}</Relationships>");
                    }
                }
            }

            void Write(string name, string content)
            {
                using var writer = new StreamWriter(target.CreateEntry(name).Open());
                writer.Write(content);
            }
        }

        return buffer.ToArray();
    }

    static string Read(ZipArchiveEntry entry)
    {
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }
}
