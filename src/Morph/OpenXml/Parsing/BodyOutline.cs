using OoxmlDocument = DocumentFormat.OpenXml.Wordprocessing.Document;

/// <summary>
/// What a parse needs of the whole body before it reads the body's first block: each section's
/// properties, as a section's break carries the settings of the section after it and a document's last
/// section's are the body's own, at its end; the background; and how many page breaks Word last
/// rendered, which says whether to keep them. A parse that reads the body a stretch at a time
/// (<see cref="BodyReader"/>) reads these first in a pass of its own over the part's XML (<see cref="Read"/>),
/// keeping nothing else of it.
/// </summary>
sealed class BodyOutline
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>The body's section properties, in document order, as the SDK's tree types them.</summary>
    public required IReadOnlyList<SectionProperties> Sections { get; init; }

    /// <summary>
    /// Those of <see cref="Sections"/> the body's own paragraphs carry, in order: each ends a section at
    /// its paragraph.
    /// </summary>
    public required IReadOnlyList<SectionProperties> BlockSections { get; init; }

    /// <summary>The body's own section properties, the last section's.</summary>
    public SectionProperties? BodySection { get; init; }

    public DocumentBackground? Background { get; init; }

    public int LastRenderedPageBreaks { get; init; }

    /// <summary>The outline of a document whose tree is loaded.</summary>
    public static BodyOutline Of(OoxmlDocument document, Body body)
    {
        var sections = new List<SectionProperties>();
        var breaks = 0;
        foreach (var element in body.Descendants())
        {
            switch (element)
            {
                case SectionProperties section:
                    sections.Add(section);
                    break;
                case LastRenderedPageBreak:
                    breaks++;
                    break;
            }
        }

        return new()
        {
            Sections = sections,
            BlockSections = body.Elements<Paragraph>()
                .Select(_ => _.ParagraphProperties?.SectionProperties)
                .OfType<SectionProperties>()
                .ToList(),
            BodySection = body.GetFirstChild<SectionProperties>(),
            Background = document.GetFirstChild<DocumentBackground>(),
            LastRenderedPageBreaks = breaks
        };
    }

    /// <summary>
    /// Reads the outline from the part's XML. A <c>w:sectPr</c> is a section's properties where the SDK's
    /// tree types it so: in the body itself, and in a paragraph's own <c>w:pPr</c> (not in the
    /// <c>w:pPr</c> a <c>w:pPrChange</c> holds, nor in a <c>w:sectPrChange</c>). Each is loaded by
    /// <paramref name="loader"/>, as the part's whole tree would have loaded it.
    /// </summary>
    public static BodyOutline Read(MainDocumentPart part, PartLoader loader, Cancel cancel)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(
            stream,
            new()
            {
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreWhitespace = true,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true
            });
        if (reader.MoveToContent() != XmlNodeType.Element)
        {
            throw new InvalidOperationException("Document has no body");
        }

        var document = new ElementStart(reader);
        var sections = 0;
        var blockSections = new List<int>();
        int? bodySection = null;
        var breaks = 0;
        var paragraphs = 0;

        // The background and each section's properties are copied, as the reader meets them, into a
        // document whose body holds the sections' properties alone.
        var loaded = loader.Load(document, writer =>
        {
            var inBody = false;

            void Section()
            {
                if (!inBody)
                {
                    writer.WriteStartElement("w", "body", main);
                    inBody = true;
                }

                sections++;
                writer.WriteNode(reader, true);
            }

            // The elements the reader is in, outermost first, the document's own included: each its local
            // name, or null for one not in WordprocessingML's namespace.
            var path = new List<string?>();
            if (!reader.IsEmptyElement)
            {
                path.Add(reader.LocalName);
                reader.Read();
            }

            while (!reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.EndElement)
                {
                    path.RemoveAt(path.Count - 1);
                    reader.Read();
                    continue;
                }

                if (reader.NodeType != XmlNodeType.Element)
                {
                    reader.Read();
                    continue;
                }

                var name = reader.NamespaceURI == main ? reader.LocalName : null;
                switch (name)
                {
                    case "sectPr" when At(path, "body"):
                        bodySection ??= sections;
                        Section();
                        continue;
                    case "sectPr" when At(path, "p", "pPr"):
                        if (path.Count == 4 &&
                            path[1] == "body")
                        {
                            blockSections.Add(sections);
                        }

                        Section();
                        continue;
                    // Before the body, as the schema has it; one after the body's sections would land in it.
                    case "background" when path.Count == 1 && !inBody:
                        writer.WriteNode(reader, true);
                        continue;
                    case "lastRenderedPageBreak":
                        breaks++;
                        break;
                    case "p":
                        if (++paragraphs % 4096 == 0)
                        {
                            cancel.ThrowIfCancellationRequested();
                        }

                        break;
                }

                if (reader.IsEmptyElement)
                {
                    reader.Read();
                    continue;
                }

                path.Add(name);
                reader.Read();
            }

            if (inBody)
            {
                writer.WriteEndElement();
            }
        });

        var loadedSections = loaded.Body?.Elements<SectionProperties>().ToList() ?? [];
        return new()
        {
            Sections = loadedSections,
            BlockSections = blockSections.Select(_ => loadedSections[_]).ToList(),
            BodySection = bodySection is { } index ? loadedSections[index] : null,
            Background = loaded.GetFirstChild<DocumentBackground>(),
            LastRenderedPageBreaks = breaks
        };
    }

    // Whether the innermost of path are names, outermost first.
    static bool At(List<string?> path, params ReadOnlySpan<string> names)
    {
        if (path.Count < names.Length)
        {
            return false;
        }

        var offset = path.Count - names.Length;
        for (var index = 0; index < names.Length; index++)
        {
            if (path[offset + index] != names[index])
            {
                return false;
            }
        }

        return true;
    }
}
