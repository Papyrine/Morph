namespace Morph;

/// <summary>
/// Reads Flat OPC, a package's parts written one after another in one XML file (<c>pkg:package</c>), which
/// Word saves as "Word XML Document" and <c>Range.WordOpenXML</c> returns, into the zipped package it stands
/// for.
/// </summary>
static class FlatPackage
{
    const string packageNamespace = "http://schemas.microsoft.com/office/2006/xmlPackage";
    const string contentTypes = "[Content_Types].xml";

    /// <summary>
    /// The package, or null when the XML is something else. A file with a document type, or with more than
    /// <paramref name="limit"/> characters, throws.
    /// </summary>
    public static MemoryStream? Read(byte[] xml, long limit)
    {
        using var reader = XmlReader.Create(
            new MemoryStream(xml),
            new()
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = Math.Max(limit, 1)
            });
        if (reader.MoveToContent() != XmlNodeType.Element ||
            !Is(reader, "package"))
        {
            return null;
        }

        var package = new MemoryStream();
        using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        {
            var types = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var depth = reader.Depth;
            reader.Read();
            while (!reader.EOF &&
                   reader.Depth > depth)
            {
                if (Is(reader, "part"))
                {
                    ReadPart(reader, archive, types);
                }
                else
                {
                    reader.Skip();
                }
            }

            WriteContentTypes(archive, types);
        }

        return package;
    }

    static bool Is(XmlReader reader, string name) =>
        reader.NodeType == XmlNodeType.Element &&
        reader.LocalName == name &&
        reader.NamespaceURI == packageNamespace;

    // A pkg:part, whose content is a pkg:xmlData's element or a pkg:binaryData's base64
    static void ReadPart(XmlReader reader, ZipArchive archive, Dictionary<string, string> types)
    {
        var name = reader.GetAttribute("name", packageNamespace);
        var type = reader.GetAttribute("contentType", packageNamespace);
        if (name is not ['/', _, ..] ||
            type == null ||
            !types.TryAdd(name, type))
        {
            reader.Skip();
            return;
        }

        using var part = archive.CreateEntry(name[1..], CompressionLevel.NoCompression).Open();
        var depth = reader.Depth;
        reader.Read();
        while (!reader.EOF &&
               reader.Depth > depth)
        {
            if (Is(reader, "xmlData"))
            {
                CopyElement(reader, part);
            }
            else if (Is(reader, "binaryData"))
            {
                CopyBinary(reader, part);
            }
            else
            {
                reader.Skip();
            }
        }

        reader.Read();
    }

    static void CopyElement(XmlReader reader, Stream part)
    {
        var depth = reader.Depth;
        reader.Read();
        while (!reader.EOF &&
               reader.Depth > depth &&
               reader.NodeType != XmlNodeType.Element)
        {
            reader.Skip();
        }

        if (reader.Depth > depth)
        {
            using var writer = XmlWriter.Create(
                part,
                new()
                {
                    Encoding = new UTF8Encoding(false),
                    CloseOutput = false
                });
            writer.WriteNode(reader, false);
        }

        while (!reader.EOF &&
               reader.Depth > depth)
        {
            reader.Skip();
        }

        reader.Read();
    }

    static void CopyBinary(XmlReader reader, Stream part)
    {
        var buffer = ArrayPool<byte>.Shared.Rent(16 << 10);
        try
        {
            int read;
            while ((read = reader.ReadElementContentAsBase64(buffer, 0, buffer.Length)) > 0)
            {
                part.Write(buffer, 0, read);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    static void WriteContentTypes(ZipArchive archive, Dictionary<string, string> types)
    {
        using var part = archive.CreateEntry(contentTypes, CompressionLevel.NoCompression).Open();
        using var writer = XmlWriter.Create(part);
        writer.WriteStartElement("Types", "http://schemas.openxmlformats.org/package/2006/content-types");
        foreach (var (name, type) in types)
        {
            writer.WriteStartElement("Override");
            writer.WriteAttributeString("PartName", name);
            writer.WriteAttributeString("ContentType", type);
            writer.WriteEndElement();
        }

        writer.WriteEndElement();
    }
}
