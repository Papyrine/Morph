/// <summary>
/// A Word document read for someone about to edit its text: every paragraph of the body, the headers
/// and footers and the notes, with what it holds (<see cref="EditParagraph"/>), and what the document
/// allows.
///
/// Like <see cref="DocumentReview"/> this reads the markup rather than the model the parser builds:
/// an edit is made to the markup, and has to name what it changes in the markup's own terms.
/// <see cref="DocumentEditor"/> makes the edits; every edit is followed by a fresh read.
/// </summary>
sealed class DocumentOutline
{
    Dictionary<int, int> paragraphOfRun = [];

    /// <summary>
    /// The paragraphs of the body, then of the headers and footers, then of the notes
    /// (<see cref="SourceRuns.Stories"/>), each at the index that is its ordinal.
    /// </summary>
    public required IReadOnlyList<EditParagraph> Paragraphs { get; init; }

    /// <summary>
    /// Whether the document's text can be edited: the package is one <see cref="DocumentEditor"/>
    /// can save (see <see cref="DocumentReview.Editable"/>), and its protection allows it.
    /// </summary>
    public required bool AllowsEditing { get; init; }

    /// <summary>Whether edits are recorded as tracked changes: the document's own setting.</summary>
    public required bool Tracking { get; init; }

    /// <summary>Whether the document's protection has every edit tracked, whatever the setting.</summary>
    public required bool ForcesTracking { get; init; }

    /// <summary>The paragraph styles an editor offers for the document (<see cref="StyleCatalog"/>).</summary>
    public IReadOnlyList<StyleChoice> Styles { get; init; } = [];

    /// <summary>The style a paragraph that names none is in.</summary>
    public string DefaultStyle { get; init; } = "Normal";

    /// <summary>The fonts the document's font table names, in its order, less the vertical (<c>@</c>) forms.</summary>
    public IReadOnlyList<string> Fonts { get; init; } = [];

    /// <summary>The bookmarks that start in a paragraph, in the document's order.</summary>
    public IReadOnlyList<BookmarkPlace> Bookmarks { get; init; } = [];

    /// <summary>Whether the body has a table of contents, which References > Update Table updates.</summary>
    public bool HasContents { get; init; }

    public static DocumentOutline Empty { get; } = new()
    {
        Paragraphs = [],
        AllowsEditing = false,
        Tracking = false,
        ForcesTracking = false
    };

    /// <summary>The paragraph a run of the main part belongs to, if it is a run of a paragraph's own text.</summary>
    public EditParagraph? ParagraphOf(int run)
    {
        if (paragraphOfRun.TryGetValue(run, out var paragraph))
        {
            return Paragraphs[paragraph];
        }

        return null;
    }

    public static DocumentOutline Read(byte[] docx)
    {
        using var stream = new MemoryStream(docx, writable: false);
        return Read(stream);
    }

    public static DocumentOutline Read(Stream docx)
    {
        var normalized = StrictToTransitional.Normalize(docx);
        try
        {
            using var document = WordprocessingDocument.Open(normalized, false);
            return Read(document, ReferenceEquals(normalized, docx));
        }
        finally
        {
            if (!ReferenceEquals(normalized, docx))
            {
                normalized.Dispose();
            }
        }
    }

    public static DocumentOutline Read(WordprocessingDocument document, bool editable)
    {
        if (document.MainDocumentPart?.Document is not { })
        {
            return Empty;
        }

        var stories = RevisionElements.Roots(document);
        var walk = new Walk();
        for (var index = 0; index < stories.Count; index++)
        {
            walk.Story(index, stories[index].Part, stories[index].Root);
        }

        var runs = walk.Runs;
        var styles = new Dictionary<string, Style>(StringComparer.Ordinal);
        foreach (var style in document.MainDocumentPart.StyleDefinitionsPart?.Styles?.Elements<Style>() ?? [])
        {
            if (style.StyleId?.Value is { } id)
            {
                styles.TryAdd(id, style);
            }
        }

        var defaultStyle = styles.Values
            .FirstOrDefault(_ => _.Type?.Value == StyleValues.Paragraph &&
                                 _.Default?.Value == true)?.StyleId?.Value ?? "Normal";
        var paragraphs = new List<EditParagraph>();
        var unindents = DocumentEditor.Unindents(document);
        var paragraphOfRun = new Dictionary<int, int>();
        var bookmarks = new List<BookmarkPlace>();
        var contents = false;
        var tables = new Dictionary<Table, int>();
        var cells = new Dictionary<OpenXmlElement, int>(ReferenceEqualityComparer.Instance);
        var lists = new Dictionary<string, int?>(StringComparer.Ordinal);
        var fields = new Dictionary<OpenXmlElement, Stack<bool>>(ReferenceEqualityComparer.Instance);
        var found = walk.Paragraphs;

        // Which paragraph is before and after each in its story; the story is what the caret walks, its
        // text box's, its note's or comment's, or the part's.
        var previous = new int?[found.Count];
        var next = new int?[found.Count];
        var lastInStory = new Dictionary<OpenXmlElement, int>(ReferenceEqualityComparer.Instance);
        for (var ordinal = 0; ordinal < found.Count; ordinal++)
        {
            if (lastInStory.TryGetValue(found[ordinal].Story, out var before))
            {
                previous[ordinal] = before;
                next[before] = ordinal;
            }

            lastInStory[found[ordinal].Story] = ordinal;
        }

        // The paragraphs that are the block after a paragraph. The SDK finds the sibling before an element by
        // walking its parent from the start, which over a long document is the square of its length.
        var following = new HashSet<OpenXmlElement>(ReferenceEqualityComparer.Instance);
        for (var ordinal = 0; ordinal < found.Count; ordinal++)
        {
            var at = found[ordinal];
            var paragraph = at.Paragraph;
            if (!fields.TryGetValue(at.Flow, out var open))
            {
                fields[at.Flow] = open = new();
            }

            var own = ParagraphContent.Runs(paragraph).ToList();
            var units = ParagraphContent.Read(own, open, cells: false);

            // Only a paragraph a field is in is looked into for one.
            contents = contents ||
                       (at.Part == ReviewPart.Body &&
                        units.Any(_ => _.Kind == EditUnitKind.Field) &&
                        DocumentEditor.HasContents(paragraph));
            foreach (var (run, _, _) in own)
            {
                paragraphOfRun[runs[run]] = ordinal;
            }

            var nextBlock = DocumentEditor.NextBlock(paragraph) as Paragraph;
            if (nextBlock != null)
            {
                following.Add(nextBlock);
            }

            var edited = new EditParagraph(ordinal, Units(units, walk))
            {
                Id = paragraph.ParagraphId?.Value,
                Part = at.Part,
                Root = at.Root,
                HasNext = nextBlock != null,
                HasPrevious = following.Contains(paragraph),
                PreviousInStory = previous[ordinal],
                NextInStory = next[ordinal],
                InTable = at.InTable,
                Fallback = at.Fallback,
                Cell = CellOf(paragraph, tables, cells),
                ListLevel = ListLevel(paragraph, styles, defaultStyle, lists),
                Indented = unindents(paragraph),
                NextStyle = NextStyle(paragraph, styles)
            };
            paragraphs.Add(edited);
            if (at.Bookmarks)
            {
                bookmarks.AddRange(BookmarksIn(paragraph, edited, runs));
            }
        }

        var (allows, forces) = Permissions(document);
        return new()
        {
            Paragraphs = paragraphs,
            AllowsEditing = editable &&
                            allows,
            Tracking = document.MainDocumentPart.DocumentSettingsPart?.Settings?.GetFirstChild<TrackRevisions>() is { } tracking &&
                       tracking.Val?.Value != false,
            ForcesTracking = forces,
            Styles = StyleCatalog.Read(document.MainDocumentPart),
            Fonts = document.MainDocumentPart.FontTablePart?.Fonts?.Elements<Font>()
                .Select(_ => _.Name?.Value)
                .OfType<string>()
                .Where(_ => _.Length > 0 &&
                            !_.StartsWith('@'))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList() ?? [],
            DefaultStyle = defaultStyle,
            Bookmarks = bookmarks,
            HasContents = contents,
            paragraphOfRun = paragraphOfRun
        };
    }

    // A paragraph, with what the elements it is in say of it.
    sealed class Place
    {
        public required Paragraph Paragraph { get; init; }
        public required ReviewPart Part { get; init; }
        public required int Root { get; init; }

        // The story the caret walks, and the one a field runs through (ParagraphContent.Story).
        public required OpenXmlElement Story { get; init; }
        public required OpenXmlElement Flow { get; init; }
        public required bool InTable { get; init; }
        public required bool Fallback { get; init; }

        // Whether a bookmark starts in it, or in a text box anchored in it.
        public bool Bookmarks { get; set; }
    }

    // One walk of every part, in document order, for all that would otherwise each be a walk of its own:
    // the runs' ordinals, the paragraphs, and what each is in. The SDK's elements are read by the
    // interpreter in the deployed app, where a walk of a long document's takes tens of milliseconds.
    sealed class Walk
    {
        readonly List<Place> open = [];
        ReviewPart part;
        int root;
        OpenXmlElement story = null!;
        OpenXmlElement flow = null!;
        int cells;
        int fallbacks;
        int links;

        public Dictionary<DocumentFormat.OpenXml.Wordprocessing.Run, int> Runs { get; } = [with(ReferenceEqualityComparer.Instance)];
        public HashSet<OpenXmlElement> Linked { get; } = [with(ReferenceEqualityComparer.Instance)];
        public List<Place> Paragraphs { get; } = [];

        public void Story(int index, ReviewPart of, OpenXmlElement element)
        {
            root = index;
            part = of;
            story = element;
            flow = element;
            Children(element);
        }

        void Children(OpenXmlElement element)
        {
            for (var child = element.FirstChild; child != null; child = child.NextSibling())
            {
                Visit(child);
            }
        }

        void Visit(OpenXmlElement element)
        {
            switch (element)
            {
                case DocumentFormat.OpenXml.Wordprocessing.Run run:
                    Runs[run] = Runs.Count;
                    if (links > 0)
                    {
                        Linked.Add(run);
                    }

                    Children(run);
                    return;

                case Paragraph paragraph:
                    var place = new Place
                    {
                        Paragraph = paragraph,
                        Part = part,
                        Root = root,
                        Story = story,
                        Flow = flow,
                        InTable = cells > 0,
                        Fallback = fallbacks > 0
                    };
                    Paragraphs.Add(place);
                    open.Add(place);
                    Children(paragraph);
                    open.RemoveAt(open.Count - 1);
                    return;

                case Text or OpenXmlLeafElement and not BookmarkStart:
                    return;

                case BookmarkStart:
                    foreach (var around in open)
                    {
                        around.Bookmarks = true;
                    }

                    return;

                case DocumentFormat.OpenXml.Wordprocessing.TableCell:
                    cells++;
                    Children(element);
                    cells--;
                    return;

                case AlternateContentFallback:
                    fallbacks++;
                    Children(element);
                    fallbacks--;
                    return;

                case Hyperlink:
                    links++;
                    Children(element);
                    links--;
                    return;

                case TextBoxContent:
                    var (outerStory, outerFlow) = (story, flow);
                    story = element;
                    flow = element;
                    Children(element);
                    (story, flow) = (outerStory, outerFlow);
                    return;

                case DocumentFormat.OpenXml.Wordprocessing.Footnote or
                    DocumentFormat.OpenXml.Wordprocessing.Endnote or
                    DocumentFormat.OpenXml.Wordprocessing.Comment:
                    var outer = story;
                    story = element;
                    Children(element);
                    story = outer;
                    return;

                default:
                    Children(element);
                    return;
            }
        }
    }

    // Where each bookmark of a paragraph starts: at the next run's first place, or at the paragraph's end.
    static IEnumerable<BookmarkPlace> BookmarksIn(Paragraph paragraph, EditParagraph read, Dictionary<DocumentFormat.OpenXml.Wordprocessing.Run, int> runs)
    {
        var waiting = new List<string>();
        foreach (var element in paragraph.Descendants())
        {
            if (element is BookmarkStart {Name.Value: {Length: > 0} name})
            {
                waiting.Add(name);
                continue;
            }

            if (waiting.Count == 0 ||
                element is not DocumentFormat.OpenXml.Wordprocessing.Run run ||
                !runs.TryGetValue(run, out var ordinal) ||
                read.OffsetOf(new(ordinal, 0)) is not { } offset)
            {
                continue;
            }

            foreach (var each in waiting)
            {
                yield return new(each, read.Ordinal, offset);
            }

            waiting.Clear();
        }

        foreach (var each in waiting)
        {
            yield return new(each, read.Ordinal, read.Length);
        }
    }

    // The level of the list a paragraph is in: its own numbering's, or else its style's. A list id
    // of 0 says the paragraph is in none, whatever its style says.
    static int? ListLevel(Paragraph paragraph, Dictionary<string, Style> styles, string defaultStyle, Dictionary<string, int?> byStyle)
    {
        var properties = paragraph.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties>();
        if (properties?.GetFirstChild<NumberingProperties>() != null)
        {
            return ListLevel(paragraph, styles, defaultStyle);
        }

        // With no numbering of its own, its style's: asked once a style.
        var style = properties?.GetFirstChild<ParagraphStyleId>()?.Val?.Value ?? defaultStyle;
        if (!byStyle.TryGetValue(style, out var level))
        {
            byStyle[style] = level = ListLevel(paragraph, styles, defaultStyle);
        }

        return level;
    }

    static int? ListLevel(Paragraph paragraph, Dictionary<string, Style> styles, string defaultStyle)
    {
        var own = paragraph.ParagraphProperties?.NumberingProperties;
        var id = own?.NumberingId?.Val?.Value;
        var level = own?.NumberingLevelReference?.Val?.Value;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var styleId = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? defaultStyle;
        while (seen.Add(styleId) &&
               styles.TryGetValue(styleId, out var style))
        {
            var inherited = style.StyleParagraphProperties?.NumberingProperties;
            id ??= inherited?.NumberingId?.Val?.Value;
            level ??= inherited?.NumberingLevelReference?.Val?.Value;
            if (style.BasedOn?.Val?.Value is not { } basedOn)
            {
                break;
            }

            styleId = basedOn;
        }

        if (id is not > 0)
        {
            return null;
        }

        return level ?? 0;
    }

    // The style w:next names for the paragraph's own, when it is another. w:next is the style's
    // own, not inherited through w:basedOn, and a paragraph that names no style follows itself.
    static string? NextStyle(Paragraph paragraph, Dictionary<string, Style> styles)
    {
        if (paragraph.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties>()?.GetFirstChild<ParagraphStyleId>()?.Val?.Value is not { } styleId ||
            !styles.TryGetValue(styleId, out var style) ||
            style.NextParagraphStyle?.Val?.Value is not { } next ||
            next == styleId)
        {
            return null;
        }

        return next;
    }

    static EditUnit[] Units(List<ParagraphContent.Unit> units, Walk walk)
    {
        if (units.Count == 0)
        {
            return [];
        }

        var read = new EditUnit[units.Count];
        for (var index = 0; index < read.Length; index++)
        {
            var unit = units[index];
            read[index] = new(unit.Kind, walk.Runs[unit.Run], unit.Start, unit.Text)
            {
                WidthPoints = unit.WidthPoints,
                HeightPoints = unit.HeightPoints,
                Linked = walk.Linked.Contains(unit.Run),
                InsertedBy = InsertionAuthor(unit.Run)
            };
        }

        return read;
    }

    // The author of the insertion nearest a run, within its paragraph, as DocumentEditor finds the
    // insertion it decides by.
    static string? InsertionAuthor(DocumentFormat.OpenXml.Wordprocessing.Run run)
    {
        for (var parent = run.Parent; parent != null && parent is not Paragraph; parent = parent.Parent)
        {
            if (parent is InsertedRun or MoveToRun)
            {
                return RevisionElements.Author(parent);
            }
        }

        return null;
    }

    // w:documentProtection restricts editing only while it is enforced. Tracked-changes protection
    // allows any edit so long as it is tracked; every other kind allows none to the text.
    static (bool Allows, bool ForcesTracking) Permissions(WordprocessingDocument document)
    {
        var protection = document.MainDocumentPart?.DocumentSettingsPart?.Settings?.GetFirstChild<DocumentProtection>();
        if (protection?.Edit?.Value is not { } edit ||
            protection.Enforcement?.Value != true ||
            edit == DocumentProtectionValues.None)
        {
            return (true, false);
        }

        if (edit == DocumentProtectionValues.TrackedChanges)
        {
            return (true, true);
        }

        return (false, false);
    }

    // The innermost cell a paragraph is in, its table numbered the first time one of its paragraphs is read,
    // and the table's rows and cells with it: counted afresh for each cell, they made a long table's reading
    // grow with the square of its length.
    static EditCell? CellOf(Paragraph paragraph, Dictionary<Table, int> tables, Dictionary<OpenXmlElement, int> places)
    {
        if (paragraph.Parent is not DocumentFormat.OpenXml.Wordprocessing.TableCell
            {
                Parent: DocumentFormat.OpenXml.Wordprocessing.TableRow
                {
                    Parent: Table table
                } row
            } cell)
        {
            return null;
        }

        if (!tables.TryGetValue(table, out var number))
        {
            tables[table] = number = tables.Count;
            var down = 0;
            for (var each = table.FirstChild; each != null; each = each.NextSibling())
            {
                if (each is not DocumentFormat.OpenXml.Wordprocessing.TableRow)
                {
                    continue;
                }

                places[each] = down++;
                var across = 0;
                for (var within = each.FirstChild; within != null; within = within.NextSibling())
                {
                    if (within is DocumentFormat.OpenXml.Wordprocessing.TableCell)
                    {
                        places[within] = across++;
                    }
                }
            }
        }

        return new(number, places[row], places[cell]);
    }
}
