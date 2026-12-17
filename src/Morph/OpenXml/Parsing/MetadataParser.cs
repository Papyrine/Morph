/// <summary>
/// Reads a document's <see cref="DocumentMetadata"/>: the core and custom properties, and the
/// language of its text.
/// </summary>
static class MetadataParser
{
    static readonly XNamespace dublinCore = "http://purl.org/dc/elements/1.1/";
    static readonly XNamespace coreProperties = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    static readonly XNamespace customProperties = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";

    public static DocumentMetadata Read(WordprocessingDocument document)
    {
        var mainPart = document.MainDocumentPart;
        var core = Load(document.CoreFilePropertiesPart);
        return new()
        {
            Title = Text(core, dublinCore + "title"),
            Subject = Text(core, dublinCore + "subject"),
            Author = Text(core, dublinCore + "creator"),
            Description = Text(core, dublinCore + "description"),
            Keywords = Text(core, coreProperties + "keywords"),
            Language = Language(mainPart),
            CustomProperties = Custom(Load(document.CustomFilePropertiesPart))
        };
    }

    // The language the document's text is in: what its default run properties declare, else what
    // Word set its theme fonts for. A run's own language is a run's.
    static string? Language(MainDocumentPart? mainPart)
    {
        var declared = mainPart?.StyleDefinitionsPart?.Styles?
            .GetFirstChild<DocDefaults>()?
            .GetFirstChild<RunPropertiesDefault>()?
            .GetFirstChild<RunPropertiesBaseStyle>()?
            .GetFirstChild<Languages>()?.Val?.Value;
        if (string.IsNullOrWhiteSpace(declared))
        {
            declared = mainPart?.DocumentSettingsPart?.Settings?
                .GetFirstChild<ThemeFontLanguages>()?.Val?.Value;
        }

        if (string.IsNullOrWhiteSpace(declared))
        {
            return null;
        }

        return declared.Trim();
    }

    // Read-only: the parse may read the editor's live package, and a part opened read-write is
    // written out again by every save after.
    static XDocument? Load(OpenXmlPart? part)
    {
        if (part == null)
        {
            return null;
        }

        try
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            return XDocument.Load(stream);
        }
        catch (XmlException)
        {
            return null;
        }
    }

    static string? Text(XDocument? document, XName name)
    {
        var value = document?.Root?.Element(name)?.Value.Trim();
        if (string.IsNullOrEmpty(value))
        {
            return null;
        }

        return value;
    }

    // Each property's value is the one vt: element inside it, whatever its type.
    static List<KeyValuePair<string, string>> Custom(XDocument? document)
    {
        var result = new List<KeyValuePair<string, string>>();
        if (document?.Root == null)
        {
            return result;
        }

        foreach (var property in document.Root.Elements(customProperties + "property"))
        {
            var name = property.Attribute("name")?.Value;
            var value = property.Elements().FirstOrDefault()?.Value;
            if (!string.IsNullOrWhiteSpace(name) &&
                value != null)
            {
                result.Add(new(name, value));
            }
        }

        return result;
    }
}
