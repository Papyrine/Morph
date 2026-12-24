namespace Morph;

/// <summary>
/// A Word file made in memory out of an embedded file of another kind. Word reads an RTF or a text file into a
/// document of its own and puts that where the file stands, by the rules it puts a Word file there by, so such a
/// file is written as one and read by the reader there is for those.
/// </summary>
sealed class WordDraft
{
    const string relationshipTypes = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const string partTypes = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    const string packageNamespace = "http://schemas.openxmlformats.org/package/2006/";

    const string namespaces =
        """
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:draft="urn:papyrine:morph:draft"
        """;

    /// <summary>
    /// What a draft's <c>w:tblInd</c> says beside its width where that is the place of the table's first grid line,
    /// which Word's own is not: it places the outer edge of the rule there, or the first cell's text
    /// (<c>TableStyleParser.ResolveTableShifts</c>).
    /// </summary>
    public const string AtGridLine = " draft:gridLine=\"1\"";

    /// <summary>Whether an indent says so.</summary>
    public static bool IsAtGridLine(TableIndentation indentation) =>
        indentation.HasAttributes &&
        indentation.ExtendedAttributes.Any(_ => _ is {LocalName: "gridLine", NamespaceUri: "urn:papyrine:morph:draft"});

    /// <summary>What says a drawing is a shape.</summary>
    public const string ShapeNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

    /// <summary>What says a drawing is a group of them.</summary>
    public const string GroupNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";

    readonly List<(string Name, byte[] Data)> pictures = [];
    readonly List<DraftPart> bands = [];

    /// <summary>The blocks of the document, the last section's properties after them.</summary>
    public DraftPart Body { get; } = new("body");

    /// <summary>The document defaults and the styles.</summary>
    public DraftPart Styles { get; } = new("styles");

    /// <summary>The lists: every abstract one before every numbering.</summary>
    public DraftPart Numbering { get; } = new("numbering");

    public DraftPart Footnotes { get; } = new("footnotes");

    public DraftPart Endnotes { get; } = new("endnotes");

    /// <summary>What <c>w:settings</c> holds beside the compatibility mode.</summary>
    public DraftPart Settings { get; } = new("settings");

    /// <summary>A new header or footer, and the id the body refers to it by.</summary>
    public (DraftPart Part, string Id) AddBand(bool header)
    {
        var part = new DraftPart(header ? "hdr" : "ftr");
        bands.Add(part);
        var kind = header ? "header" : "footer";
        return (part, Body.Relate(relationshipTypes + kind, $"{kind}{bands.Count}.xml"));
    }

    /// <summary>The id <paramref name="part"/> refers to a picture by. The extension says what kind it is.</summary>
    public string AddPicture(DraftPart part, byte[] data, string extension)
    {
        var name = $"media/image{pictures.Count + 1}.{extension}";
        pictures.Add((name, data));
        return part.Relate(relationshipTypes + "image", name);
    }

    /// <summary>The id <paramref name="part"/> refers to an address on the web by, which nothing opens.</summary>
    public static string AddLink(DraftPart part, Uri address) =>
        part.Relate(relationshipTypes + "hyperlink", address.OriginalString);

    /// <summary>The bytes of the file.</summary>
    public byte[] Save()
    {
        Settings.Markup.Append(
            """<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>""");
        List<(string Name, string Kind, DraftPart Part)> parts =
        [
            ("styles.xml", "styles", Styles),
            ("settings.xml", "settings", Settings)
        ];
        if (Numbering.Markup.Length > 0)
        {
            parts.Add(("numbering.xml", "numbering", Numbering));
        }

        if (Footnotes.Markup.Length > 0)
        {
            parts.Add(("footnotes.xml", "footnotes", Footnotes));
        }

        if (Endnotes.Markup.Length > 0)
        {
            parts.Add(("endnotes.xml", "endnotes", Endnotes));
        }

        foreach (var (name, kind, _) in parts)
        {
            Body.Relate(relationshipTypes + kind, name);
        }

        for (var i = 0; i < bands.Count; i++)
        {
            var kind = bands[i].Root == "hdr" ? "header" : "footer";
            parts.Add(($"{kind}{i + 1}.xml", kind, bands[i]));
        }

        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WritePart(archive, "document.xml", Body);
            var types = new StringBuilder($"""<Override PartName="/word/document.xml" ContentType="{partTypes}document.main+xml"/>""");
            foreach (var (name, kind, part) in parts)
            {
                WritePart(archive, name, part);
                types.Append($"""<Override PartName="/word/{name}" ContentType="{partTypes}{kind}+xml"/>""");
            }

            foreach (var (name, data) in pictures)
            {
                using var entry = archive.CreateEntry("word/" + name, CompressionLevel.NoCompression).Open();
                entry.Write(data);
            }

            Write(archive, "_rels/.rels", $"""<Relationships xmlns="{packageNamespace}relationships"><Relationship Id="rId1" Type="{relationshipTypes}officeDocument" Target="word/document.xml"/></Relationships>""");
            Write(
                archive,
                "[Content_Types].xml",
                $"""<Types xmlns="{packageNamespace}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="wmf" ContentType="image/x-wmf"/>{types}</Types>""");
        }

        return stream.ToArray();
    }

    static void WritePart(ZipArchive archive, string name, DraftPart part)
    {
        var (open, close) = part.Root == "body" ? ("document", "</w:body></w:document>") : (part.Root, $"</w:{part.Root}>");
        Write(archive, "word/" + name, $"<w:{open} {namespaces}>{(part.Root == "body" ? "<w:body>" : "")}", part.Markup, close);
        if (part.Relationships.Count == 0)
        {
            return;
        }

        var relationships = new StringBuilder();
        foreach (var ((type, target), id) in part.Relationships)
        {
            relationships.Append($"""<Relationship Id="{id}" Type="{type}" Target="{MarkupText.Escape(target)}"{(type.EndsWith("/hyperlink", StringComparison.Ordinal) ? " TargetMode=\"External\"" : "")}/>""");
        }

        Write(archive, $"word/_rels/{name}.rels", $"""<Relationships xmlns="{packageNamespace}relationships">""", relationships, "</Relationships>");
    }

    static void Write(ZipArchive archive, string name, string open, StringBuilder? content = null, string close = "")
    {
        using var writer = new StreamWriter(archive.CreateEntry(name, CompressionLevel.Fastest).Open(), new UTF8Encoding(false));
        writer.Write("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        writer.Write(open);
        writer.Write(content);
        writer.Write(close);
    }
}
