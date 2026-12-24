using OoxmlParagraphProperties = DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties;
using OoxmlTableCell = DocumentFormat.OpenXml.Wordprocessing.TableCell;

/// <summary>
/// Word files embedded in a document (<c>w:altChunk</c>). Each is parsed by a parser of its own, which is
/// given the document's theme, settings, styles, lists and notes to go on with, and hands back its blocks.
///
/// The rules here are Word's, read off XPS and off the XML Word makes of the file it has taken in
/// (<c>WordOpenXML</c>), on 2026-12-24 with Word 16.0 (<c>EmbeddedWordTests</c>, docs/word-features.md).
/// </summary>
sealed partial class DocumentParser
{
    // Before the ids of the styles as the embedded file has them, and as the document around it does: no id a
    // file can write.
    const string ownPrefix = "\u0001own ";
    const string hostPrefix = "\u0001host ";

    // The parser of the document an embedded file stands in; null for a document of its own.
    DocumentParser? host;
    MainDocumentPart? hostPart;

    // Whether the file is read in its own look for now, as w:altChunkPr/w:matchSrc asks.
    bool keepsOwnLook;

    // Where the file stands: the page of the section around it, whether it is among the document's own
    // paragraphs and so its section breaks are the document's, and whether it is in a cell, a header or a
    // footer.
    PageSettings hostPage = new();
    bool standsInBody;
    bool standsInScopedPart;

    int embeddedDepth;
    int embeddedMarkupDepth;
    EmbeddedBudget embeddedBudget = new();
    EmbeddedNumbers embeddedNumbers = new();

    // The document's theme and settings, which a file embedded in it takes in place of its own.
    DocumentSettingsPart? settingsPart;
    ThemePart? themePart;

    // The styles and lists this document's embedded files are read into, made for the first.
    EmbeddedStyles? embeddedStyles;

    // This embedded file's styles as it has them, by id.
    readonly Dictionary<string, StyleLook> ownLooks = new(StringComparer.OrdinalIgnoreCase);
    string? ownDefaultTableStyleId;

    // Its lists' ids to those they have among the document's, and the lists whose items lose their labels.
    Dictionary<int, int>? numberingIds;
    readonly HashSet<int> unlabelledLists = [];

    // Before its notes' ids, which are its own.
    string notePrefix = "";

    // The body as it is being read, how many of its sections have ended, and the page of the section being read
    // and where that says it starts.
    List<DocumentElement>? bodyElements;
    int blockSectionsMet;
    Func<PageSettings>? sectionPage;
    Func<SectionBreakType>? sectionStart;

    // Each section's own headers and footers, with those of the embedded files' sections put in where they
    // stand.
    List<DeclaredBands> sectionChain = [];
    bool embeddedSections;
    PageSettings? firstSectionSettings;

    readonly List<Footnote> embeddedFootnotes = [];
    readonly List<Endnote> embeddedEndnotes = [];
    readonly List<Bookmark> embeddedBookmarks = [];
    bool embeddedMath;

    // The blocks of an embedded Word file, or of one of a kind that is made a Word file of, or null for one that is
    // damaged, nothing of its kind, or past what is read of files in files. Word calls the whole document corrupt then;
    // the rest of it is still read.
    List<DocumentElement>? ParseEmbeddedWord(OpenXmlElement altChunk, byte[] file, MimeHeader contentType, MainDocumentPart mainPart, List<DocumentElement> above)
    {
        var markupDepth = embeddedMarkupDepth + altChunk.Ancestors().Count();
        if (embeddedDepth >= EmbeddedBudget.MaxDepth ||
            markupDepth > EmbeddedBudget.MaxMarkupDepth)
        {
            return null;
        }

        try
        {
            using var package = EmbeddedWordFile.Open(file, contentType, embeddedBudget);
            if (package == null)
            {
                return null;
            }

            var embedded = ParserOf(altChunk, mainPart, above, markupDepth);
            var parsed = embedded.ParseDocument(package, streamed: true);
            return TakeIn(embedded, parsed, mainPart, above);
        }
        catch (Exception exception) when (exception is not OperationCanceledException)
        {
            return null;
        }
    }

    DocumentParser ParserOf(OpenXmlElement altChunk, MainDocumentPart mainPart, List<DocumentElement> above, int markupDepth)
    {
        embeddedStyles ??= StylesFor(mainPart);
        var scoped = standsInScopedPart ||
                     altChunk.Ancestors().Any(_ => _ is OoxmlTableCell or Header or Footer);
        return new(defaultFont, useLetterPageSize, false, culture, cancel)
        {
            BodyStretchBytes = BodyStretchBytes,
            host = this,
            hostPart = mainPart,
            keepsOwnLook = KeepsOwnLook(altChunk),
            hostPage = sectionPage?.Invoke() ?? anchorAlignmentPage ?? new(),
            standsInBody = ReferenceEquals(above, bodyElements) && (host == null || standsInBody),
            standsInScopedPart = scoped,
            embeddedDepth = embeddedDepth + 1,
            embeddedMarkupDepth = markupDepth,
            embeddedBudget = embeddedBudget,
            embeddedNumbers = embeddedNumbers,
            notePrefix = $"{notePrefix}{embeddedNumbers.NextFile()}.",
            documentGridPitchPoints = SnapsToGrid(altChunk) ? documentGridPitchPoints : 0,
            tableDepth = tableDepth,
            inTextBox = inTextBox,

            // Copies, which the document takes on once the file has been read to its end: one that proves
            // damaged part way leaves nothing counted.
            numberingCounters = new(numberingCounters),
            numberingRestarts = new(numberingRestarts),
            numberingAbstractIds = new(numberingAbstractIds),
            numberingStartOverrides = [.. numberingStartOverrides],
            appliedStartOverrides = [.. appliedStartOverrides],
            numberingDefinitions = numberingDefinitions == null ? [] : new(numberingDefinitions),
            footnoteCitationNumbers = new(footnoteCitationNumbers),
            endnoteCitationNumbers = new(endnoteCitationNumbers),
            footnotesInSection = footnotesInSection,
            endnotesInSection = endnotesInSection
        };
    }

    static bool KeepsOwnLook(OpenXmlElement altChunk) =>
        altChunk
            .Descendants()
            .FirstOrDefault(_ => _.LocalName == "matchSrc") is { } match &&
        match.AttributeValue("val") is not ("0" or "false" or "off");

    // Goes on from where an embedded file ends.
    List<DocumentElement> TakeIn(DocumentParser embedded, ParsedDocument parsed, MainDocumentPart mainPart, List<DocumentElement> above)
    {
        var elements = parsed.Elements as List<DocumentElement> ?? [.. parsed.Elements];
        if (embedded.standsInBody)
        {
            JoinSections(embedded, elements, mainPart, above);
        }
        else
        {
            elements.RemoveAll(_ => _ is SectionBreakElement);
        }

        numberingCounters = embedded.numberingCounters;
        numberingRestarts = embedded.numberingRestarts;
        numberingAbstractIds = embedded.numberingAbstractIds;
        numberingStartOverrides = embedded.numberingStartOverrides;
        appliedStartOverrides = embedded.appliedStartOverrides;
        appliedStartOverrides.UnionWith(
            embedded.sharedRestarts
                .Where(_ => embedded.appliedStartOverrides.Contains(_.Own))
                .Select(_ => _.Host)
                .ToList());
        numberingDefinitions = embedded.numberingDefinitions;
        footnoteCitationNumbers = embedded.footnoteCitationNumbers;
        endnoteCitationNumbers = embedded.endnoteCitationNumbers;
        footnotesInSection = embedded.footnotesInSection;
        endnotesInSection = embedded.endnotesInSection;
        requiresTotalPageCount |= embedded.requiresTotalPageCount;
        embeddedMath |= parsed.Features.HasMath;
        embeddedFootnotes.AddRange(parsed.Footnotes);
        embeddedEndnotes.AddRange(parsed.Endnotes);
        embeddedBookmarks.AddRange(parsed.Bookmarks);

        var styles = embeddedStyles!;
        foreach (var (style, look) in embedded.broughtStyles)
        {
            styles.Add(style, look);
        }

        foreach (var (name, list) in embedded.broughtLists)
        {
            styles.Lists.TryAdd(name, list);
        }

        return elements;
    }

    // Word keeps the bookmark the document has of a name an embedded file uses again.
    void AddEmbeddedBookmarks(List<Bookmark> bookmarks)
    {
        if (embeddedBookmarks.Count == 0)
        {
            return;
        }

        var names = bookmarks.Select(_ => _.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        bookmarks.AddRange(
            embeddedBookmarks
                .Where(_ => names.Add(_.Name))
                .Select(_ => _ with
                {
                    ParagraphIndex = null
                }));
    }

    // The notes in the order they are cited in, the document's own and its embedded files' together.
    static List<TNote> InCitedOrder<TNote>(List<TNote> notes, Func<TNote, string> id, Dictionary<string, int> citations)
    {
        var places = new Dictionary<string, int>(citations.Count);
        foreach (var cited in citations.Keys)
        {
            places[cited] = places.Count;
        }

        return [.. notes.OrderBy(_ => places.GetValueOrDefault(id(_), int.MaxValue))];
    }

    string NoteId(long id) => notePrefix + id;

    // Whether the sections' headers and footers are read: not for a file whose one section is dropped, or
    // whose section breaks are.
    bool ReadsBands(BodyOutline outline) =>
        host == null || (standsInBody && outline.BlockSections.Count > 0);

    // A file's headers and footers are set in the document's look, whatever the rest of it is in.
    List<DeclaredBands> ExtractEmbeddedBands(IReadOnlyList<SectionProperties> sections, MainDocumentPart mainPart, bool evenAndOddHeaders)
    {
        var reader = this;
        if (keepsOwnLook)
        {
            reader = (DocumentParser) MemberwiseClone();
            reader.JoinStyles(mainPart);
        }

        var bands = reader.ExtractDeclaredBands(sections, mainPart, evenAndOddHeaders);
        requiresTotalPageCount |= reader.requiresTotalPageCount;
        return bands;
    }

    PageSettings FirstPageOf(BodyOutline outline) =>
        ReadsBands(outline) ? DefaultPage(hostPage) : hostPage;

    // The page of Word's own blank document, in twips.
    (uint Width, uint Height, bool Landscape) BlankPageSize =>
        useLetterPageSize ?? DefaultPageSize.UseLetterSize ? (12240u, 15840u, false) : (11906u, 16838u, false);

    // Word's own blank page, and what is the whole document's of the page given. A metric machine's has its
    // header and footer at 708 twips, and an American one's at 720.
    PageSettings DefaultPage(PageSettings current)
    {
        var (width, height, _) = BlankPageSize;
        var bandDistance = useLetterPageSize ?? DefaultPageSize.UseLetterSize ? 36 : 35.4;
        return new()
        {
            WidthPoints = width / 20.0,
            HeightPoints = height / 20.0,
            HeaderDistance = bandDistance,
            FooterDistance = bandDistance,
            ColumnSpacing = bandDistance,
            GutterAtTop = current.GutterAtTop,
            BackgroundColorHex = current.BackgroundColorHex,
            LastRenderedPageBreakCount = current.LastRenderedPageBreakCount
        };
    }

    // A file of one section gives the document nothing of its page. The break that ends the first of several
    // makes a section of what the document's own had above it, on Word's default page; the sections between
    // stand as they are; and what follows the last break, the file's and then the document's, goes on in the
    // section the document was in, from its start.
    //
    // The document's section gives its headers and footers to that first one, with the file's first section's
    // under them, and has none of its own left: it takes what the section before it shows.
    void JoinSections(DocumentParser embedded, List<DocumentElement> elements, MainDocumentPart mainPart, List<DocumentElement> above)
    {
        var last = elements.FindLastIndex(_ => _ is SectionBreakElement);
        if (last < 0)
        {
            return;
        }

        var place = above.FindLastIndex(_ => _ is SectionBreakElement);
        var started = place < 0 ? null : (SectionBreakElement) above[place];
        var current = started?.NewSectionSettings ?? firstSectionSettings ?? sectionPage?.Invoke() ?? new();
        var opened = DefaultPage(current);
        if (started == null)
        {
            firstSectionSettings = opened;
        }
        else
        {
            above[place] = new SectionBreakElement
            {
                BreakType = SectionBreakType.NextPage,
                NewSectionSettings = opened
            };
        }

        // What follows starts as the document's section says it does, and a page of another size cannot start part
        // way down one
        var ended = elements.Take(last).OfType<SectionBreakElement>().LastOrDefault()?.NewSectionSettings ?? opened;
        var start = sectionStart?.Invoke() ?? SectionBreakType.NextPage;
        if (start == SectionBreakType.Continuous &&
            (Math.Abs(ended.WidthPoints - current.WidthPoints) > 0.01 ||
             Math.Abs(ended.HeightPoints - current.HeightPoints) > 0.01))
        {
            start = SectionBreakType.NextPage;
        }

        elements[last] = new SectionBreakElement
        {
            BreakType = start,
            NewSectionSettings = current
        };

        var section = above.Count(_ => _ is SectionBreakElement);
        var breaks = elements.Count(_ => _ is SectionBreakElement);
        while (sectionChain.Count <= section)
        {
            sectionChain.Add(new());
        }

        var bands = embedded.sectionChain;
        if (bands.Count > 0)
        {
            var between = ParseParagraph((Paragraph) new Header(new Paragraph()).FirstChild!, mainPart);
            sectionChain[section] = sectionChain[section].With(bands[0], between);
        }

        for (var i = 1; i < breaks; i++)
        {
            sectionChain.Insert(section + i, i < bands.Count ? bands[i] : new());
        }

        sectionChain.Insert(section + breaks, new());
        embeddedSections = true;
    }

    // Gives each section its headers and footers, once the embedded files' sections stand among them.
    static PageSettings SetBands(List<DocumentElement> elements, PageSettings first, List<SectionBands> bands)
    {
        var section = 0;
        for (var i = 0; i < elements.Count; i++)
        {
            if (elements[i] is not SectionBreakElement sectionBreak ||
                ++section >= bands.Count)
            {
                continue;
            }

            elements[i] = new SectionBreakElement
            {
                BreakType = sectionBreak.BreakType,
                NewSectionSettings = (sectionBreak.NewSectionSettings ?? new()) with
                {
                    Bands = bands[section]
                }
            };
        }

        return first with
        {
            Bands = bands[0]
        };
    }

    // The id a w:numPr names among the lists of the whole document. A file's own that it defines no list for
    // is none.
    int NumberingIdOf(NumberingProperties numbering)
    {
        var id = numbering.NumberingId?.Val?.Value ?? 0;
        if (numberingIds == null)
        {
            return id;
        }

        return numberingIds.GetValueOrDefault(id);
    }

    // The label of a paragraph of an embedded file, given what the list it is in makes of it, and the indents
    // of its list.
    //
    // A paragraph numbered by its style is labelled as the document's style of the name is, or not at all, at
    // the indent the file gives it; and one numbered by itself in a list the file ties to such a style has
    // the indent and no label. The last of a file read in its own look is labelled in its mark's look, which
    // is the document's.
    (NumberingInfo? Label, NumberingInfo? Indents) EmbeddedLabelOf(NumberingInfo? label, OoxmlParagraphProperties? properties, MainDocumentPart mainPart, string? styleId, string? markStyleId)
    {
        var indents = label;
        if (properties?.NumberingProperties is { } numbering)
        {
            if (unlabelledLists.Contains(NumberingIdOf(numbering)))
            {
                label = null;
            }
        }
        else if (styleNumbering!.TryGetValue(ownPrefix + styleId, out var own) &&
                 numberingDefinitions!.TryGetValue(own.numId, out var levels) &&
                 levels.TryGetValue(own.ilvl, out var level))
        {
            indents = (label ?? new()
            {
                Text = ""
            }) with
            {
                IndentPoints = level.LeftIndentPoints,
                HangingIndentPoints = level.HangingIndentPoints
            };
            label = label == null ? null : indents;
        }

        if (label != null &&
            markStyleId != null)
        {
            var mark = ParseRunProperties(properties?.ParagraphMarkRunProperties, mainPart, markStyleId);
            label = label with
            {
                DrawsInOwnFont = label.FontFamily == null,
                FontFamily = label.FontFamily ?? mark.FontFamily,
                FontSizePoints = label.FontSizePoints ?? mark.FontSizePoints,
                ColorHex = label.ColorHex ?? mark.ColorHex
            };
        }

        return (label, indents);
    }

    readonly List<(string Name, (int AbstractId, Dictionary<int, NumberingLevelDefinition> Levels) List)> broughtLists = [];

    readonly List<((int, int) Own, (int, int) Host)> sharedRestarts = [];

    // Puts the file's lists among the document's, each with an id no other has. One the document has too, by
    // its w:nsid, is the same list: it goes on counting where the document left it, labelled as the document
    // labels it, at the indent the file gives it. So is one of its numberings that starts again as one of the
    // file's does: the first of them to be met does so, for both.
    void JoinLists(MainDocumentPart mainPart)
    {
        numberingIds = [];
        var ownAbstractIds = new Dictionary<int, int>();
        var ownOverrides = new HashSet<(int NumId, int Level)>();
        var lists = NumberingParser.ExtractNumberingDefinitions(mainPart, ownAbstractIds, ownOverrides);
        var names = ListNames(mainPart);
        var joined = new Dictionary<int, int>();
        foreach (var (numId, levels) in lists)
        {
            var id = embeddedNumbers.NextList();
            numberingIds[numId] = id;
            var ownAbstractId = ownAbstractIds.GetValueOrDefault(numId, numId);
            var name = names.GetValueOrDefault(ownAbstractId);
            Dictionary<int, NumberingLevelDefinition>? known = null;
            if (name != null &&
                host!.embeddedStyles!.Lists.TryGetValue(name, out var list))
            {
                joined[ownAbstractId] = list.AbstractId;
                known = list.Levels;
            }
            else if (!joined.ContainsKey(ownAbstractId))
            {
                joined[ownAbstractId] = embeddedNumbers.NextList();
                if (name != null)
                {
                    broughtLists.Add((name, (joined[ownAbstractId], levels)));
                }
            }

            numberingAbstractIds[id] = joined[ownAbstractId];
            numberingDefinitions![id] = known == null ? levels : AtIndentsOf(levels, known);
            var restarts = ownOverrides.Where(_ => _.NumId == numId).Select(_ => _.Level).ToHashSet();
            if (restarts.Count == 0)
            {
                continue;
            }

            var twin = host!.numberingStartOverrides
                .GroupBy(_ => _.numId, _ => _.ilvl)
                .FirstOrDefault(_ => numberingAbstractIds.GetValueOrDefault(_.Key, _.Key) == joined[ownAbstractId] &&
                                     restarts.SetEquals(_))
                ?.Key;
            foreach (var level in restarts)
            {
                numberingStartOverrides.Add((id, level));
                if (twin is { } same)
                {
                    sharedRestarts.Add(((id, level), (same, level)));
                    if (appliedStartOverrides.Contains((same, level)))
                    {
                        appliedStartOverrides.Add((id, level));
                    }
                }
            }
        }
    }

    static Dictionary<int, NumberingLevelDefinition> AtIndentsOf(Dictionary<int, NumberingLevelDefinition> own, Dictionary<int, NumberingLevelDefinition> known)
    {
        var levels = new Dictionary<int, NumberingLevelDefinition>(own);
        foreach (var (level, definition) in own)
        {
            if (known.TryGetValue(level, out var labelled))
            {
                levels[level] = labelled with
                {
                    LeftIndentPoints = definition.LeftIndentPoints,
                    HangingIndentPoints = definition.HangingIndentPoints,
                    StartNumber = definition.StartNumber
                };
            }
        }

        return levels;
    }

    // Each abstract list's w:nsid, which stays with a list through copies of the document it was made in.
    static Dictionary<int, string> ListNames(MainDocumentPart mainPart)
    {
        var names = new Dictionary<int, string>();
        foreach (var definition in mainPart.NumberingDefinitionsPart?.Numbering?.Elements<AbstractNum>() ?? [])
        {
            if (definition.Nsid?.Val?.Value is { } name &&
                name.AsSpan().ContainsAnyExcept('0'))
            {
                names[definition.AbstractNumberId?.Value ?? 0] = name;
            }
        }

        return names;
    }

    readonly List<(Style Style, StyleLook Look)> broughtStyles = [];

    EmbeddedStyles StylesFor(MainDocumentPart mainPart)
    {
        var (tableStyle, tableRun) = (currentTableStyleId, tableStyleRunDefaults);
        (currentTableStyleId, tableStyleRunDefaults) = (null, null);
        EmbeddedStyles styles;
        try
        {
            styles = new()
            {
                Unstyled = new()
                {
                    Run = ParseRunProperties(null, mainPart),
                    Paragraph = ParseParagraphProperties(null, mainPart)
                },
                DefaultParagraph = defaultParagraphStyleId == null ? null : LookOf(defaultParagraphStyleId, mainPart)
            };
        }
        finally
        {
            (currentTableStyleId, tableStyleRunDefaults) = (tableStyle, tableRun);
        }

        foreach (var style in Styles(mainPart))
        {
            styles.Add(style, LookOf(style.StyleId!.Value!, mainPart));
        }

        // The first list of each abstract one, whose levels are the abstract's own where nothing overrides them
        var names = ListNames(mainPart);
        foreach (var instance in mainPart.NumberingDefinitionsPart?.Numbering?.Elements<NumberingInstance>() ?? [])
        {
            if (instance.NumberID?.Value is { } own &&
                names.TryGetValue(instance.AbstractNumId?.Val?.Value ?? 0, out var name) &&
                (numberingIds?.GetValueOrDefault(own) ?? own) is var id &&
                numberingDefinitions?.TryGetValue(id, out var levels) == true)
            {
                styles.Lists.TryAdd(name, (numberingAbstractIds.GetValueOrDefault(id, id), levels));
            }
        }

        return styles;
    }

    // The styles that have an id, the first of each.
    static IEnumerable<Style> Styles(MainDocumentPart mainPart) =>
        (mainPart.StyleDefinitionsPart?.Styles?.Elements<Style>() ?? [])
        .Where(_ => _.StyleId?.Value != null)
        .DistinctBy(_ => _.StyleId!.Value, StringComparer.OrdinalIgnoreCase);

    StyleLook LookOf(string id, MainDocumentPart mainPart) =>
        new()
        {
            Run = styleRunProperties?.GetValueOrDefault(id),
            DeclaredRun = styleDeclaredRunProperties?.GetValueOrDefault(id),
            Paragraph = styleParagraphProperties?.GetValueOrDefault(id),
            DeclaredSpacing = paragraphStyleDeclaredSpacing.GetValueOrDefault(id),
            TableSpacing = tableStyleSpacing.GetValueOrDefault(id),
            Table = tableStyleBorders?.GetValueOrDefault(id),
            Numbering = styleNumbering != null && styleNumbering.TryGetValue(id, out var numbering) ? numbering : null,
            IndentBeforeList = StyleIndentBeforeList(id),
            IndentIsNumberings = styleIndentBound.Contains(id),
            UnnumberedIndent = styleUnboundIndents.TryGetValue(id, out var unnumbered) ? unnumbered : null,
            EastAsiaFont = StyleEastAsiaFont(mainPart, id)
        };

    void Put(string id, StyleLook look)
    {
        Set(styleRunProperties!, look.Run);
        Set(styleDeclaredRunProperties!, look.DeclaredRun);
        Set(styleParagraphProperties!, look.Paragraph);
        Set(paragraphStyleDeclaredSpacing, look.DeclaredSpacing);
        Set(tableStyleSpacing, look.TableSpacing);
        Set(tableStyleBorders!, look.Table);
        styleEastAsiaFonts[id] = look.EastAsiaFont;
        styleOwnIndents![id] = (look.IndentBeforeList.Left, look.IndentBeforeList.Hanging, look.IndentBeforeList.FirstLine, null);
        styleNumberingOwners!.Add(id);
        if (look.Numbering is { } numbering)
        {
            styleNumbering![id] = numbering;
        }
        else
        {
            styleNumbering!.Remove(id);
        }

        if (look.IndentIsNumberings)
        {
            styleIndentBound.Add(id);
        }
        else
        {
            styleIndentBound.Remove(id);
        }

        if (look.UnnumberedIndent is { } unnumbered)
        {
            styleUnboundIndents[id] = unnumbered;
        }

        void Set<T>(Dictionary<string, T> values, T? value)
            where T : class
        {
            if (value == null)
            {
                values.Remove(id);
            }
            else
            {
                values[id] = value;
            }
        }
    }

    // Reads what the file's styles come to in the file itself, then sets it in the document's.
    void JoinHost(MainDocumentPart mainPart)
    {
        foreach (var (id, (numId, level)) in styleNumbering!.ToList())
        {
            if (numberingIds!.TryGetValue(numId, out var list))
            {
                styleNumbering![id] = (list, level);
            }
            else
            {
                styleNumbering!.Remove(id);
            }
        }

        ownDefaultTableStyleId = defaultTableStyleId;
        foreach (var style in Styles(mainPart))
        {
            var id = style.StyleId!.Value!;
            ownLooks[id] = LookOf(id, mainPart);
        }

        ownLooks[""] = defaultParagraphStyleId != null && ownLooks.TryGetValue(defaultParagraphStyleId, out var named)
            ? named
            : new()
            {
                Run = ParseRunProperties(null, mainPart),
                Paragraph = ParseParagraphProperties(null, mainPart)
            };

        var tableStyle = host!.currentTableStyleId;
        if (keepsOwnLook)
        {
            var styles = host.embeddedStyles!;
            Put(ownPrefix, ownLooks[""]);
            Put(hostPrefix, styles.DefaultParagraph ?? styles.Unstyled);
            foreach (var style in Styles(mainPart))
            {
                var id = style.StyleId!.Value!;
                var own = OnDocumentsTables(ownLooks[id]);
                Put(ownPrefix + id, own);
                var known = IsDefaultParagraph(style) ? styles.DefaultParagraph ?? styles.Unstyled : styles.Find(style);
                if (known != null)
                {
                    Put(hostPrefix + id, known);
                    Put(id, own.Within(known));
                }
                else
                {
                    Put(id, own);
                }
            }

            UntieLists(mainPart);
        }
        else
        {
            JoinStyles(mainPart);
        }

        if (tableStyle != null)
        {
            Put(hostPrefix + tableStyle, host.LookOf(tableStyle, hostPart!));
            currentTableStyleId = keepsOwnLook ? null : hostPrefix + tableStyle;
        }

        tableStyleRunDefaults = keepsOwnLook
            ? TakeDefaults().Within(host.tableStyleRunDefaults, host.TakeDefaults())
            : host.tableStyleRunDefaults;
        ForgetPlainFormatting();
    }

    // The file's notes are set in the document's look, whatever the rest of it is in.
    void SetNotesAsHost(MainDocumentPart mainPart)
    {
        if (keepsOwnLook)
        {
            JoinStyles(mainPart);
        }

        (currentTableStyleId, tableStyleRunDefaults) = (null, null);
        ForgetPlainFormatting();
    }

    static bool IsDefaultParagraph(Style style) =>
        style.Default?.Value == true &&
        (style.Type?.Value ?? StyleValues.Paragraph) == StyleValues.Paragraph;

    // Sets the file's text in the document's styles: a style both have, by its name, is the document's, and
    // the default paragraph style always is. One of the file's own keeps the look it has there, whatever the
    // styles it is based on are in the document, and joins the document's for the files after it.
    void JoinStyles(MainDocumentPart mainPart)
    {
        keepsOwnLook = false;
        var ownDefaults = TakeDefaults();
        var ownDefaultParagraphStyle = defaultParagraphStyleId;
        PutDefaults(host!.TakeDefaults());
        styleRunProperties = new(StringComparer.OrdinalIgnoreCase);
        styleDeclaredRunProperties = new(StringComparer.OrdinalIgnoreCase);
        styleParagraphProperties = new(StringComparer.OrdinalIgnoreCase);
        paragraphStyleDeclaredSpacing = new(StringComparer.OrdinalIgnoreCase);
        tableStyleSpacing = new(StringComparer.OrdinalIgnoreCase);
        tableStyleBorders = new(StringComparer.OrdinalIgnoreCase);
        styleNumbering = new(StringComparer.OrdinalIgnoreCase);
        styleNumberingOwners = new(StringComparer.OrdinalIgnoreCase);
        styleOwnIndents = new(StringComparer.OrdinalIgnoreCase);
        styleIndentBound = new(StringComparer.OrdinalIgnoreCase);
        styleUnboundIndents = new(StringComparer.OrdinalIgnoreCase);
        styleEastAsiaFonts = [];
        recolouredStyleRuns = new(ReferenceEqualityComparer.Instance);
        plainParagraphs = [];
        plainRun = null;

        var styles = host.embeddedStyles!;
        foreach (var style in Styles(mainPart))
        {
            var id = style.StyleId!.Value!;
            var own = OnDocumentsTables(ownLooks[id]);
            Put(ownPrefix + id, own);
            var isDefault = IsDefaultParagraph(style);
            var known = isDefault ? styles.DefaultParagraph : styles.Find(style);
            if (known == null &&
                !isDefault)
            {
                var brought = style.Default?.Value == true ? own : own.WithDefaults(ownDefaults, TakeDefaults());
                Put(id, brought);
                broughtStyles.Add((style, brought));
            }
            else if (known != null)
            {
                Put(id, known);
            }
        }

        UntieLists(mainPart);
        Put(ownPrefix, ownLooks[""]);
        if (styles.DefaultParagraph is { } paragraph)
        {
            defaultParagraphStyleId = ownDefaultParagraphStyle ?? host.defaultParagraphStyleId!;
            Put(defaultParagraphStyleId, paragraph);
            if (!ownLooks.ContainsKey("Normal"))
            {
                Put("Normal", paragraph);
            }
        }
        else
        {
            defaultParagraphStyleId = null;
        }

        if (ownDefaultTableStyleId == null &&
            host.defaultTableStyleId is { } table)
        {
            defaultTableStyleId = table;
            Put(table, host.LookOf(table, hostPart!));
        }
    }

    // A list the file ties to a style that is the document's goes with the style: an item in it by itself is
    // left at its indent with no label (EmbeddedLabelOf). Not where the document has the list too.
    void UntieLists(MainDocumentPart mainPart)
    {
        var styles = host!.embeddedStyles!;
        var tied = Styles(mainPart)
            .Where(_ => IsDefaultParagraph(_) || styles.Find(_) != null)
            .Select(_ => ownLooks[_.StyleId!.Value!].Numbering)
            .OfType<(int NumberingId, int Level)>()
            .Select(_ => numberingAbstractIds.GetValueOrDefault(_.NumberingId))
            .ToHashSet();
        tied.ExceptWith(styles.Lists.Values.Select(_ => _.AbstractId));
        unlabelledLists.UnionWith(numberingIds!.Values.Where(_ => tied.Contains(numberingAbstractIds.GetValueOrDefault(_))));
    }

    // The default table style is always the document's, under the file's own table styles as well: the cell
    // margins one of them has from there are the document's, 5.4pt at each side where it has no such style.
    StyleLook OnDocumentsTables(StyleLook look)
    {
        if (look.Table is not { } table ||
            ownDefaultTableStyleId is not { } id ||
            table.DefaultCellPadding is not { } padding ||
            padding != ownLooks.GetValueOrDefault(id)?.Table?.DefaultCellPadding)
        {
            return look;
        }

        var documents = host!.defaultTableStyleId is { } known ? host.tableStyleBorders?.GetValueOrDefault(known) : null;
        return look with
        {
            Table = table with
            {
                DefaultCellPadding = documents == null ? new CellSpacing(0, 5.4) : documents.DefaultCellPadding
            }
        };
    }

    StyleDefaults TakeDefaults() =>
        new(
            effectiveDefaultFont,
            effectiveDefaultFontSizePoints,
            effectiveDefaultComplexScriptFont,
            effectiveDefaultKerningMinPoints,
            defaultTypography,
            defaultRunColorHex,
            documentDeclaredRunProperties,
            defaultEastAsiaFontFamily,
            unnamedEastAsiaFontFamily,
            defaultSpacingBeforePoints,
            defaultSpacingAfterPoints,
            defaultLeftIndentPoints,
            defaultRightIndentPoints,
            defaultAlignment,
            defaultLineSpacingMultiplier,
            docDefaultLineSpacingMultiplier);

    void PutDefaults(StyleDefaults defaults) =>
        (effectiveDefaultFont,
            effectiveDefaultFontSizePoints,
            effectiveDefaultComplexScriptFont,
            effectiveDefaultKerningMinPoints,
            defaultTypography,
            defaultRunColorHex,
            documentDeclaredRunProperties,
            defaultEastAsiaFontFamily,
            unnamedEastAsiaFontFamily,
            defaultSpacingBeforePoints,
            defaultSpacingAfterPoints,
            defaultLeftIndentPoints,
            defaultRightIndentPoints,
            defaultAlignment,
            defaultLineSpacingMultiplier,
            docDefaultLineSpacingMultiplier) = defaults;

    void ForgetPlainFormatting()
    {
        plainRun = null;
        recolouredStyleRuns.Clear();
        plainParagraphs.Clear();
    }

    // A paragraph of an embedded file that names a style the file does not define is in the default one,
    // though the document may define it.
    string? DefinedStyle(string? id)
    {
        if (host == null ||
            id == null ||
            ownLooks.ContainsKey(id))
        {
            return id;
        }

        return null;
    }

    // The style a paragraph of a file read in its own look is in as the document has it. One in a style the
    // document has too is in the default one, with the style's look written into it, so the space between it
    // and the next closes (w:contextualSpacing) wherever that is such a one as well.
    string? NamedStyleOf(string? id) =>
        keepsOwnLook &&
        id != null &&
        styleRunProperties!.ContainsKey(hostPrefix + id)
            ? defaultParagraphStyleId
            : id;

    // The styles a paragraph of an embedded file takes its own format and its mark's look from, where they are
    // not the one its text is in.
    //
    // A paragraph in a list, by itself or by its style, keeps the format the file gives it, and only its text
    // is the document's. In a file read in its own look the last paragraph's format and mark are the
    // document's, and its text the file's.
    (string? Format, string? Mark) EmbeddedFormatOf(Paragraph paragraph, string? styleId)
    {
        if (host == null)
        {
            return default;
        }

        string? known = null;
        if (keepsOwnLook &&
            EndsBody(paragraph) &&
            styleRunProperties!.ContainsKey(hostPrefix + styleId))
        {
            known = hostPrefix + styleId;
        }

        var isListed = paragraph.ParagraphProperties?.NumberingProperties is { } numbering
            ? NumberingIdOf(numbering) != 0
            : styleNumbering!.ContainsKey(ownPrefix + styleId);
        return (isListed ? ownPrefix + styleId : known, known);
    }

    static bool EndsBody(Paragraph paragraph)
    {
        if (paragraph.Parent is not Body)
        {
            return false;
        }

        for (var next = paragraph.NextSibling(); next != null; next = next.NextSibling())
        {
            if (next.IsBlock())
            {
                return false;
            }
        }

        return true;
    }

    // The table style whose spacing a paragraph's own yields to. One that keeps the format its file gives it
    // (EmbeddedFormatOf) yields to the file's own table style, and to none of the document's.
    string? TableStyleOf(string? formatStyleId)
    {
        if (currentTableStyleId == null ||
            formatStyleId?.StartsWith(ownPrefix, StringComparison.Ordinal) != true)
        {
            return currentTableStyleId;
        }

        return ownPrefix + currentTableStyleId;
    }
}
