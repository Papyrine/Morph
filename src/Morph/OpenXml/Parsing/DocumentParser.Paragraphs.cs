using A = OfficeOpenXml.Drawing;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using OoxmlEmbeddedObject = OfficeOpenXml.Wordprocessing.EmbeddedObject;
using OoxmlParagraphProperties = OfficeOpenXml.Wordprocessing.ParagraphProperties;
using OoxmlRun = OfficeOpenXml.Wordprocessing.Run;
using OoxmlFieldCode = OfficeOpenXml.Wordprocessing.FieldCode;
using OoxmlTabStop = OfficeOpenXml.Wordprocessing.TabStop;
using OoxmlTabs = OfficeOpenXml.Wordprocessing.Tabs;
using WPG = OfficeOpenXml.Office2010.Word.DrawingGroup;
using WPS = OfficeOpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// The body walk and a paragraph: its properties, tabs, numbering state and fields.
/// </summary>
sealed partial class DocumentParser
{
    // markStyleId: the style the mark's look comes from, where that is not the paragraph's own (EmbeddedFormatOf)
    NumberingInfo? GetNumberingInfo(OoxmlParagraphProperties? paraProps, MainDocumentPart mainPart, string? styleId, string? markStyleId)
    {
        if (numberingDefinitions == null ||
            numberingDefinitions.Count == 0)
        {
            return null;
        }

        var numId = 0;
        var ilvl = 0;

        // First check for direct numPr on paragraph
        var numPr = paraProps?.GetFirstChild<NumberingProperties>();
        if (numPr != null)
        {
            numId = NumberingIdOf(numPr);
            ilvl = numPr.NumberingLevelReference?.Val?.Value ?? 0;
        }
        // Fall back to style numbering
        else if (styleId != null &&
                 styleNumbering != null &&
                 styleNumbering.TryGetValue(styleId, out var styleNumInfo))
        {
            numId = styleNumInfo.numId;
            ilvl = styleNumInfo.ilvl;
        }

        if (numId == 0)
        {
            return null;
        }

        if (!numberingDefinitions.TryGetValue(numId, out var levels))
        {
            return null;
        }

        if (!levels.TryGetValue(ilvl, out var levelDef))
        {
            return null;
        }

        var (counter, above) = Count(numId, ilvl, levels);

        string text;
        string? levelNumber = null;
        if (levelDef.IsBullet)
        {
            // For bullets, the level text IS the bullet character. Word stores it in
            // the level's font's Private Use Area encoding - the same PUA codepoint
            // means a *different glyph* in Symbol vs Wingdings vs Wingdings 2 (e.g.
            // U+F0A7 is a club suit in Symbol but a small filled square in Wingdings).
            // Map to Unicode based on the level's declared font, not just the codepoint.
            text = NumberingParser.MapBulletPuaToUnicode(levelDef.LevelText, levelDef.FontFamily);

            if (string.IsNullOrEmpty(text))
            {
                text = "•";
            }
        }
        else
        {
            levelNumber = NumberingParser.FormatNumber(counter, NumberingParser.LabelFormat(levelDef.NumberFormat, levelDef.IsLegal));

            // Replace %N placeholders with formatted counter values
            text = levelDef.LevelText.Replace($"%{ilvl + 1}", levelNumber);
            foreach (var (level, number) in above)
            {
                text = text.Replace($"%{level + 1}", NumberingParser.FormatNumber(number, NumberingParser.LabelFormat(levels[level].NumberFormat, levelDef.IsLegal)));
            }

            if (NumberingParser.NamesLevelBelow(levelDef.LevelText, ilvl))
            {
                text = "";
            }
        }

        var look = MarkerLook(levelDef.RunProperties, paraProps?.ParagraphMarkRunProperties, mainPart, markStyleId ?? styleId);
        var format = levelDef.IsBullet ? ListNumberFormat.Bullet : NumberingParser.MapNumberFormat(NumberingParser.LabelFormat(levelDef.NumberFormat, levelDef.IsLegal));
        if (look.AllCaps)
        {
            text = text.ToUpperInvariant();
            format = format switch
            {
                ListNumberFormat.LowerLetter => ListNumberFormat.UpperLetter,
                ListNumberFormat.LowerRoman => ListNumberFormat.UpperRoman,
                _ => format
            };
        }

        return new()
        {
            Text = look.Hidden ? "" : text,
            IsHidden = look.Hidden && text.Length > 0,
            LevelNumber = levelNumber,
            Number = levelDef.IsBullet ? null : counter,
            Level = ilvl,
            FontFamily = levelDef.FontFamily,
            FontSizePoints = levelDef.FontSizePoints,
            ColorHex = levelDef.ColorHex,
            IndentPoints = levelDef.LeftIndentPoints,
            HangingIndentPoints = levelDef.HangingIndentPoints,
            MarkerRightAligned = levelDef.RightAligned,
            Suffix = levelDef.Suffix,
            Look = look,
            Format = format
        };
    }

    /// <summary>
    /// Counts a paragraph in its list, a bulleted one too, and gives its number with those its label can
    /// show of the levels above it.
    ///
    /// <para>The count belongs to the abstract list, whichever <c>w:num</c> the paragraph names; a
    /// <c>w:startOverride</c> restarts it once, at the first paragraph of the list that has one. A level
    /// counts those above it that nothing has used yet, so a list that begins with a "1)" of its second
    /// level goes on with a "2." of its first. (Word over COM, 2026-12-24, <c>ListLevelOverrideTests</c>.)</para>
    /// </summary>
    (int Counter, List<(int Level, int Number)> Above) Count(int numId, int ilvl, Dictionary<int, NumberingLevelDefinition> levels)
    {
        var abstractId = numberingAbstractIds.GetValueOrDefault(numId, numId);
        var key = (abstractId, ilvl);
        int counter;
        if (numberingStartOverrides.Contains((numId, ilvl)) &&
            appliedStartOverrides.Add((numId, ilvl)))
        {
            counter = levels[ilvl].StartNumber;
        }
        else if (numberingCounters.TryGetValue(key, out counter))
        {
            counter++;
        }
        else
        {
            counter = numberingRestarts.GetValueOrDefault(key, levels[ilvl].FirstNumber);
        }

        numberingCounters[key] = counter;

        // OOXML default: incrementing level N restarts every deeper level of the
        // same numId, so e.g. a fresh "II." re-starts its child a/b counter.
        // <w:lvlRestart w:val="0"/> on a deeper level opts out; <w:lvlRestart w:val="K"/>
        // means that level only restarts when a level <= K-1 increments, so any
        // deeper level whose lvlRestart-1 is less than ilvl stays put.
        ResetDeeperCounters(abstractId, ilvl, levels);

        var above = new List<(int, int)>();
        foreach (var (level, definition) in levels)
        {
            if (level >= ilvl)
            {
                continue;
            }

            var levelKey = (abstractId, level);
            if (!numberingCounters.TryGetValue(levelKey, out var number))
            {
                // Word shows the abstract list's start, and counts on from this list's
                var restarted = numberingRestarts.TryGetValue(levelKey, out var restart);
                number = restarted ? restart : definition.FirstNumber;
                numberingCounters[levelKey] = restarted ? restart : definition.StartNumber;
            }

            above.Add((level, number));
        }

        return (counter, above);
    }

    void ResetDeeperCounters(int abstractId, int incrementedIlvl, Dictionary<int, NumberingLevelDefinition> levels)
    {
        foreach (var (deeperIlvl, deeperLevel) in levels)
        {
            if (deeperIlvl <= incrementedIlvl)
            {
                continue;
            }

            // lvlRestart=0 means "never restart" - the counter persists across parent changes.
            if (deeperLevel.LevelRestart == 0)
            {
                continue;
            }

            // lvlRestart=K means "restart when an item at level <= K-1 increments".
            // If our incrementedIlvl is deeper than K-1, this level keeps its value.
            if (deeperLevel.LevelRestart is { } restart and > 0 &&
                incrementedIlvl > restart - 1)
            {
                continue;
            }

            numberingCounters.Remove((abstractId, deeperIlvl));
            numberingRestarts[(abstractId, deeperIlvl)] = deeperLevel.StartNumber;
        }
    }

    // w:spacing/@w:beforeLines or @w:afterLines in points: hundredths of a line, a line being the
    // document grid's pitch, or 12pt off a grid. Word-probed (_probe_grid_*, 2026-10-21): a positive
    // value outranks the twips value beside it, and 0 is ignored — agendas-minutes/17's
    // afterLines="0" beside after="40" keeps its 2pt.
    double? LineUnitsToPoints(Int32Value? lines)
    {
        if (lines?.Value is not > 0)
        {
            return null;
        }

        var line = documentGridPitchPoints > 0 ? documentGridPitchPoints : 12;
        return lines.Value / 100.0 * line;
    }

    // A paragraph's or a style's own w:jc, or null when it states none. "end" is a Strict file's name for
    // "right", and a Transitional one may use it too.
    internal static TextAlignment? AlignmentOf(Justification? justification)
    {
        if (justification?.Val?.HasValue != true)
        {
            return null;
        }

        var value = justification.Val.Value;
        if (value == JustificationValues.Center)
        {
            return TextAlignment.Center;
        }

        if (value == JustificationValues.Right ||
            value == JustificationValues.End)
        {
            return TextAlignment.Right;
        }

        if (value == JustificationValues.Both ||
            value == JustificationValues.Distribute)
        {
            return TextAlignment.Justify;
        }

        return TextAlignment.Left;
    }

    // What a w:spacing says of the line: a multiple of it under the auto rule (which an absent w:lineRule
    // is), a height in points under the other two. Null when it says nothing readable.
    static (double? Multiple, double? Points, LineSpacingRule Rule)? DeclaredLineSpacing(SpacingBetweenLines spacing)
    {
        var rule = spacing.LineRule?.Value ?? LineSpacingRuleValues.Auto;
        if (rule == LineSpacingRuleValues.Auto)
        {
            if (spacing.Line.LineMultiple() is { } multiple)
            {
                return (multiple, null, LineSpacingRule.Auto);
            }

            return null;
        }

        if (spacing.Line.TwipsToPoints() is not { } points)
        {
            return null;
        }

        return (null, points, rule == LineSpacingRuleValues.Exact ? LineSpacingRule.Exactly : LineSpacingRule.AtLeast);
    }

    /// <summary>
    /// Drops page breaks synthesized from <c>w:lastRenderedPageBreak</c> hints when they land on
    /// a boundary the flow already breaks at — right after an explicit page break or a section
    /// break that starts a new page. Word writes the hint into the first run of each rendered
    /// page, so the marker that follows such a boundary records the SAME page start; honouring
    /// it manufactured a blank page Word never produced (business-plans/13: the cover's nextPage
    /// sectPr is immediately followed by the TOC page's hint). Floating/behind-text elements
    /// between them don't advance the flow, so they are looked past.
    /// </summary>
    static void RemoveRedundantPaginationHintBreaks(List<DocumentElement> elements)
    {
        for (var i = elements.Count - 1; i >= 0; i--)
        {
            if (elements[i] is not PageBreakElement {FromPaginationHint: true})
            {
                continue;
            }

            for (var j = i - 1; j >= 0; j--)
            {
                var previous = elements[j];
                if (previous is FloatingImageElement or FloatingShapeElement or FloatingTextBoxElement or FloatingWordArtElement)
                {
                    continue;
                }

                if (previous is PageBreakElement
                    or SectionBreakElement {BreakType: SectionBreakType.NextPage or SectionBreakType.EvenPage or SectionBreakType.OddPage})
                {
                    elements.RemoveAt(i);
                }

                break;
            }
        }
    }

    // The body's elements, each scanned (BodyScan.Read) and parsed in turn.
    //
    // reader: the body is read from its part a stretch at a time onto the end of body (BodyReader), and
    // each element is taken out of it once a later block has been parsed, so that what was read can go
    // while the rest is: the SDK's tree of a body is larger than the document parsed from it, and held
    // whole it made the parse's peak the two together. A paragraph looks at the blocks either side of it
    // (auto spacing's SharesListWith), so the last block parsed stays, and the reader reads on until a
    // block follows the element about to be parsed.
    List<DocumentElement> ParseElements(Body body, MainDocumentPart mainPart, BodyReader? reader, BodyOutline outline, BodyScan scan, PageSettings firstSectionPage)
    {
        var elements = new List<DocumentElement>();
        bodyElements = elements;

        // The section properties met so far. They are the outline's, in order, which a section break
        // looks up the next section's settings by (nextSectionSettings).
        var sectionsMet = 0;

        // The body's paragraphs met so far that end a section, and the page of each section, which the
        // percentage-sized anchors in it take their size from.
        blockSectionsMet = 0;
        var sectionPages = new Dictionary<int, PageSettings>();
        sectionPage = SectionPage;
        sectionStart = SectionStart;

        var bookmarksMet = 0;

        while (body.FirstChild == null &&
               reader?.ReadMore() == true)
        {
        }

        for (var element = body.FirstChild; element != null;)
        {
            cancel.ThrowIfCancellationRequested();
            while (reader != null &&
                   !HasBlockAfter(element) &&
                   reader.ReadMore())
            {
            }

            var next = element.NextSibling();
            Scan(element);
            ParseElement(element);
            if (reader != null &&
                element.IsBlock())
            {
                while (body.FirstChild is { } first &&
                       !ReferenceEquals(first, element))
                {
                    first.Remove();
                }
            }

            element = next;
        }

        RemoveRedundantPaginationHintBreaks(elements);

        return elements;

        static bool HasBlockAfter(OpenXmlElement element)
        {
            for (var sibling = element.NextSibling(); sibling != null; sibling = sibling.NextSibling())
            {
                if (sibling.IsBlock())
                {
                    return true;
                }
            }

            return false;
        }

        // What the parse of element needs from the walk of it.
        void Scan(OpenXmlElement element)
        {
            scan.Read(element);

            // A body read a stretch at a time meets section properties that are not the outline's own
            // elements, which it read in a pass of its own.
            foreach (var section in scan.BlockSections)
            {
                if (sectionsMet < outline.Sections.Count &&
                    outline.Sections[sectionsMet] is var known &&
                    !ReferenceEquals(known, section))
                {
                    nextSectionSettings![section] = nextSectionSettings[known];
                    nextSectionProps![section] = nextSectionProps[known];
                }

                sectionsMet++;
            }

            // The paragraphs a bookmark starts in, whose parsed paragraph the bookmark will take
            // (ExtractBookmarks).
            for (; bookmarksMet < scan.BookmarkStarts.Count; bookmarksMet++)
            {
                if (scan.BookmarkStarts[bookmarksMet].Start.Ancestors<Paragraph>().FirstOrDefault() is { } bookmarked)
                {
                    bookmarkParagraphs ??= [];
                    bookmarkParagraphs[bookmarked] = null;
                }
            }

            // Percentage-sized anchors take their size from the page of the section they stand in: a
            // section ends at the paragraph carrying its w:sectPr, and the body's own w:sectPr is the
            // last section's.
            if (scan.BlockHasAnchors)
            {
                element.FoldRelativeSizes(SectionPage(), restore);
            }

            if (element is Paragraph {ParagraphProperties.SectionProperties: not null})
            {
                blockSectionsMet++;
            }
        }

        PageSettings SectionPage()
        {
            if (!sectionPages.TryGetValue(blockSectionsMet, out var page))
            {
                if (host != null &&
                    blockSectionsMet >= outline.BlockSections.Count)
                {
                    page = hostPage;
                }
                else if (host != null &&
                         blockSectionsMet == 0)
                {
                    page = firstSectionPage;
                }
                else if (blockSectionsMet < outline.BlockSections.Count)
                {
                    page = ExtractPageSettings(outline.BlockSections[blockSectionsMet]);
                }
                else if (outline.BodySection is { } last)
                {
                    page = ExtractPageSettings(last);
                }
                else
                {
                    page = firstSectionPage;
                }

                sectionPages[blockSectionsMet] = page;
            }

            return page;
        }

        SectionBreakType SectionStart()
        {
            var section = blockSectionsMet < outline.BlockSections.Count
                ? outline.BlockSections[blockSectionsMet]
                : outline.BodySection;
            return section == null ? SectionBreakType.NextPage : StartOf(section);
        }

        void ParseElement(OpenXmlElement element)
        {
            foreach (var block in element.Unwrapped())
            {
                AddBlock(block, mainPart, elements);
            }
        }
    }

    // Reads a block of any story — the body, a table cell, a header, a footer, a note, a text box — onto
    // the end of elements.
    void AddBlock(OpenXmlElement block, MainDocumentPart mainPart, List<DocumentElement> elements)
    {
        switch (block)
        {
            case Paragraph paragraph:
                elements.AddRange(ParseParagraph(paragraph, mainPart));
                break;

            case Table tooDeep when tableDepth >= maxTableDepth:
                elements.AddRange(FlattenTable(tooDeep, mainPart));
                break;

            case Table table when ParseTable(table, mainPart) is { } parsedTable:
                elements.Add(parsedTable);
                break;

            // The SDK knows a w:altChunk as one only where the schema has it: not in a content control or custom
            // XML markup of a cell, where Word reads it all the same.
            case {LocalName: "altChunk"} altChunk:
                elements.AddRange(ParseAltChunk(altChunk, mainPart, elements));
                break;
        }
    }

    // An embedded file (w:altChunk), read where it stands. The part that holds the chunk holds its
    // relationship too: a header's chunk is the header part's, not the document's.
    //
    // above: what the story holds so far.
    List<DocumentElement> ParseAltChunk(OpenXmlElement altChunk, MainDocumentPart mainPart, List<DocumentElement> above)
    {
        var id = altChunk is AltChunk known ? known.Id?.Value : altChunk.AttributeValue("id");
        if (ResolveHostPart(altChunk, mainPart).PartOrNull(id) is not AlternativeFormatImportPart part)
        {
            return [];
        }

        // A cell that ends in the chunk, as no cell should but Word lets it, ends in its last paragraph.
        var endsCell = altChunk.Parent is OfficeOpenXml.Wordprocessing.TableCell &&
                       altChunk.NextSibling() == null;
        var contentType = MimeHeader.Parse(part.ContentType);
        var kind = EmbeddedKinds.Of(contentType);
        if (kind == EmbeddedKind.None ||
            EmbeddedBytes.Read(part, embeddedBudget) is not { } file)
        {
            return [];
        }

        List<DocumentElement> elements = [];
        if (kind is EmbeddedKind.Html or EmbeddedKind.WebArchive)
        {
            var page = kind == EmbeddedKind.Html || file.Length == 0
                ? HtmlParser.ReadPage(EmbeddedCharset.ReadPage(file, contentType.Parameters.GetValueOrDefault("charset")))
                : WebArchive.Read(file, embeddedBudget);
            if (page == null)
            {
                return [];
            }

            WordPage.TakeNormal(page);

            // Whether something stands above it that its first paragraph keeps its distance from.
            var underBlock = above is [.., not (PageBreakElement or ColumnBreakElement)];
            elements = HtmlParser.Parse(page, HtmlDefaults(mainPart), underBlock, endsCell);
            if (endsCell)
            {
                return elements;
            }
        }
        else if (file.Length > 0)
        {
            if (ParseEmbeddedWord(altChunk, file, contentType, mainPart, above) is not { } read)
            {
                return [];
            }

            elements = read;
        }

        // Word ends every chunk in a paragraph, an empty one where the file has none: under a table that
        // ends it, and in place of a file with nothing in it.
        if (elements is [] or [.., TableElement])
        {
            elements.AddRange(ParseParagraph(new(), mainPart));
        }

        return elements;
    }

    // What an embedded HTML file's text is set in. Its paragraphs keep the browser-default serif Word
    // imports them in, taking only the weight and the colour of a table style around them (the colour as
    // every run that names none does), while its loose text, list items and table cells are the host document's
    // Normal. A table of its own stands outside the style of the one it is in. Verified by Word probe (see
    // HtmlParser and docs/html-import.md).
    HtmlTextDefaults HtmlDefaults(MainDocumentPart mainPart)
    {
        var tableStyleRun = tableStyleRunDefaults;
        var tableStyleId = currentTableStyleId;
        var regionAlignment = tableRegionAlignment;
        var normal = ParseRunProperties(null, mainPart);
        var normalParagraph = ParseParagraphProperties(null, mainPart);
        tableStyleRunDefaults = null;
        currentTableStyleId = null;
        tableRegionAlignment = null;
        try
        {
            return new()
            {
                Text = new()
                {
                    FontFamily = "Times New Roman",
                    FontSizePoints = HtmlTextDefaults.FontSizePoints,
                    Bold = tableStyleRun?.Bold == true,
                    Italic = tableStyleRun?.Italic == true
                },
                Normal = normal,
                NormalParagraph = normalParagraph,
                Cell = ParseRunProperties(null, mainPart),
                CellParagraph = ParseParagraphProperties(null, mainPart)
            };
        }
        finally
        {
            tableStyleRunDefaults = tableStyleRun;
            currentTableStyleId = tableStyleId;
            tableRegionAlignment = regionAlignment;
        }
    }

    static void SortFloatingBatchesByZ(List<DocumentElement> elements)
    {
        var start = -1;
        for (var i = 0; i <= elements.Count; i++)
        {
            var isFloating = i < elements.Count &&
                             elements[i] is FloatingShapeElement or FloatingImageElement or FloatingTextBoxElement or FloatingWordArtElement;
            if (isFloating)
            {
                if (start < 0)
                {
                    start = i;
                }

                continue;
            }

            if (start >= 0 &&
                i - start > 1)
            {
                var sorted = elements.GetRange(start, i - start)
                    .OrderBy(FloatingZOrder)
                    .ToList();
                for (var j = 0; j < sorted.Count; j++)
                {
                    elements[start + j] = sorted[j];
                }
            }

            start = -1;
        }
    }

    static uint FloatingZOrder(DocumentElement element) => element switch
    {
        FloatingShapeElement shape => shape.RelativeHeight,
        FloatingImageElement image => image.RelativeHeight,
        FloatingTextBoxElement textBox => textBox.RelativeHeight,
        FloatingWordArtElement wordArt => wordArt.RelativeHeight,
        _ => 0
    };

    /// <summary>
    /// Cascades a tblStylePr-derived run colour onto the runs in a freshly-parsed cell.
    /// Only fills in runs that don't carry an explicit <c>w:color</c> — explicit run colour
    /// always wins. Nested tables are skipped because they run their own conditional cascade.
    /// </summary>
    static void ApplyDefaultRunColor(List<DocumentElement> cellContent, string color)
    {
        for (var i = 0; i < cellContent.Count; i++)
        {
            if (cellContent[i] is ParagraphElement paragraph)
            {
                cellContent[i] = ApplyDefaultRunColorToParagraph(paragraph, color);
            }
        }
    }

    static ParagraphElement ApplyDefaultRunColorToParagraph(ParagraphElement paragraph, string color)
    {
        Run[]? rebuilt = null;
        for (var i = 0; i < paragraph.Runs.Count; i++)
        {
            var run = paragraph.Runs[i];
            if (run.Properties.ColorHex != null)
            {
                continue;
            }

            rebuilt ??= [.. paragraph.Runs];
            // WithProperties preserves every member: hyperlink targets, note ids, page-field markers.
            rebuilt[i] = run.WithProperties(
                run.Properties with
                {
                    ColorHex = color
                });
        }

        if (rebuilt == null)
        {
            return paragraph;
        }

        return new()
        {
            Runs = rebuilt,
            Properties = paragraph.Properties,
            PropertiesRevised = paragraph.PropertiesRevised,
            MarkRevised = paragraph.MarkRevised,
            MarkRevision = paragraph.MarkRevision,
            Wraps = paragraph.Wraps,
            Source = paragraph.Source
        };
    }

    BorderEdge ParseBorderEdge(BorderType? border) =>
        BorderParser.ParseBorderEdge(border, currentThemeColors);

    // A complex field open at the run being read (ReadFieldCharacter in ParseParagraph): fields nest, so
    // the paragraph keeps a stack of these from each one's begin character to its end.
    sealed class FieldParseState
    {
        public readonly StringBuilder Instruction = new();

        // Whether the field's separator has been met: what stands before it is the field's code, and
        // what stands after it the result Word last cached.
        public bool InResult;

        // Whether the field ends outside the paragraph, or nowhere. All of it is read as text, since how
        // far its code runs is not known here; Word prints a field that never ends as text too.
        public bool Unclosed;
        public PageFieldKind Kind;
        public string? NumberFormat;
        public string? Bookmark;
        public readonly StringBuilder ResultText = new();

        // The run a page number takes its look from: the first of the cached result, else the separator's,
        // else the code's.
        public OoxmlRun? FormattedAs;
        public bool ResultMet;

        // Whether what stands in the field where it is read now is not the paragraph's text: its code, or
        // a page number's cached result, which a live number stands in for.
        public bool HidesContent => !Unclosed && (!InResult || Kind != PageFieldKind.None);

        // A legacy FORMTEXT or FORMDROPDOWN: the control its cached result shows, and where in the
        // paragraph's runs that result starts (from its separate).
        public FormControl? Form;
        public int FormResultStart = -1;
    }

    /// <summary>
    /// Classifies a field instruction as a page-numbering field and extracts its <c>\*</c> numeric
    /// format switch. Returns <see cref="PageFieldKind.None"/> for everything else.
    /// </summary>
    static (PageFieldKind Kind, string? NumberFormat, string? Bookmark) ClassifyPageField(string? instruction)
    {
        if (instruction == null)
        {
            return (PageFieldKind.None, null, null);
        }

        var span = instruction.AsSpan().Trim();
        if (span.IsEmpty)
        {
            return (PageFieldKind.None, null, null);
        }

        var space = span.IndexOfAny(' ', '\t');
        var keyword = (space < 0 ? span : span[..space]).ToString().ToUpperInvariant();
        var kind = keyword switch
        {
            "PAGE" => PageFieldKind.Page,
            "NUMPAGES" => PageFieldKind.NumberOfPages,
            "SECTIONPAGES" => PageFieldKind.SectionPages,
            "PAGEREF" => PageFieldKind.PageReference,
            _ => PageFieldKind.None
        };

        // A PAGEREF names its bookmark first. One that asks for "above"/"below" (\p) reads as text,
        // which the layout does not write, so it keeps its cached result.
        string? bookmark = null;
        if (kind == PageFieldKind.PageReference)
        {
            var parts = span.ToString().Split([' ', '\t'], StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 2 ||
                parts[1].StartsWith('\\') ||
                parts.Contains("\\p"))
            {
                return (PageFieldKind.None, null, null);
            }

            bookmark = parts[1].Trim('"');
        }

        if (kind == PageFieldKind.None)
        {
            return (PageFieldKind.None, null, null);
        }

        // A "\* <format>" switch overrides the default decimal rendering. MERGEFORMAT / CHARFORMAT
        // are formatting-preservation switches, not numeric formats, so they leave the default.
        string? numberFormat = null;
        var star = instruction.IndexOf("\\*", StringComparison.Ordinal);
        if (star >= 0)
        {
            var rest = instruction.AsSpan(star + 2).TrimStart();
            var end = rest.IndexOfAny(' ', '\t');
            var token = (end < 0 ? rest : rest[..end]).ToString();
            if (token is "roman" or "Roman" or "ROMAN"
                or "alphabetic" or "Alphabetic" or "ALPHABETIC"
                or "arabic" or "Arabic" or "ARABIC")
            {
                numberFormat = token;
            }
        }

        return (kind, numberFormat, bookmark);
    }

    /// <summary>
    /// Whether a mid-paragraph flush would emit anything worth calling a paragraph.
    ///
    /// Anchored art splits a paragraph's runs so the art keeps its place in document order. Runs made
    /// only of tabs are not a paragraph though: flushed, the tab is stranded from the text it advances
    /// (a header marking centred by a leading <c>w:tab</c>, an anchored rule between them, lands at the
    /// left margin under a phantom blank line). Holding them back costs no ordering, since the art they
    /// surround is out of flow anyway.
    /// </summary>
    static bool IsTabOnly(List<Run> runs)
    {
        foreach (var run in runs)
        {
            if (!run.IsTab)
            {
                return false;
            }
        }

        return true;
    }

    List<DocumentElement> ParseParagraph(Paragraph para, MainDocumentPart mainPart)
    {
        var result = new List<DocumentElement>();

        var paraProps = para.ParagraphProperties;
        var sectionProps = paraProps?.GetFirstChild<SectionProperties>();
        SectionBreakElement? sectionBreak = null;
        if (sectionProps != null)
        {
            sectionBreak = ParseSectionBreak(sectionProps);
        }

        var runs = new List<Run>();

        var paragraphStyleId = DefinedStyle(paraProps?.ParagraphStyleId?.Val?.Value);
        var inScopedPart = standsInScopedPart ||
                           para.Ancestors<OfficeOpenXml.Wordprocessing.TableCell>().Any() ||
                           para.Ancestors<Header>().Any() ||
                           para.Ancestors<Footer>().Any();
        var (formatStyleId, markStyleId) = EmbeddedFormatOf(para, paragraphStyleId);
        var props = ParseParagraphProperties(paraProps, mainPart, paragraphStyleId, omitParagraphMark: inScopedPart, paragraph: para, formatStyleId, markStyleId);

        // The link (w:hyperlink) being read, whose address each of the runs in it carries.
        string? linkUrl = null;

        // --- Complex fields ---
        // Word writes a field as fldChar begin → instrText → fldChar separate → cached result → fldChar
        // end, usually a run each, but a run can hold any of them together with text beside them:
        // python-docx's recipe for a page number is one run holding the begin, the code and the end. So a
        // run's children are read in order (AddRun), and the field characters among them open and close
        // the fields here.
        //
        // A field's code is not printed, nor is what is nested in it: { IF { PAGE } = 1 "a" "b" } prints
        // its result alone. The cached result is, except a page number's, which is a fixed string wrong on
        // every page but the one Word computed it for. That field becomes a single Run tagged with its
        // PageFieldKind at its end; the renderers substitute the live value.
        var fieldStack = new Stack<FieldParseState>();
        HashSet<FieldChar>? closedFields = null;

        // Whether what is read now is a field's, rather than the paragraph's text.
        bool InHiddenField()
        {
            foreach (var state in fieldStack)
            {
                if (state.HidesContent)
                {
                    return true;
                }
            }

            return false;
        }

        // The begin characters of the paragraph's fields that end in it too. A text box anchored in it holds
        // paragraphs of its own, whose fields are theirs.
        HashSet<FieldChar> ClosedFields()
        {
            var closed = new HashSet<FieldChar>(ReferenceEqualityComparer.Instance);
            var open = new Stack<FieldChar>();
            foreach (var fieldChar in para.Descendants<FieldChar>())
            {
                if (!ReferenceEquals(fieldChar.Ancestors<Paragraph>().First(), para))
                {
                    continue;
                }

                if (fieldChar.FieldCharType?.Value == FieldCharValues.Begin)
                {
                    open.Push(fieldChar);
                }
                else if (fieldChar.FieldCharType?.Value == FieldCharValues.End &&
                         open.TryPop(out var begin))
                {
                    closed.Add(begin);
                }
            }

            return closed;
        }

        void AddPageField((PageFieldKind Kind, string? NumberFormat, string? Bookmark) field, string cachedText, OoxmlRun? formattedAs)
        {
            var properties = ParseRunProperties(formattedAs?.RunProperties, mainPart, paragraphStyleId);
            runs.Add(
                new()
                {
                    Text = cachedText,
                    Properties = formattedAs == null ? properties : ApplyRevisionMark(properties, RevisionOf(formattedAs)),
                    HyperlinkUrl = linkUrl,
                    PageField = field.Kind,
                    PageFieldNumberFormat = field.NumberFormat,
                    PageFieldBookmark = field.Bookmark
                });

            if (field.Kind is PageFieldKind.NumberOfPages or PageFieldKind.SectionPages)
            {
                requiresTotalPageCount = true;
            }
        }

        // Opens a field at its begin character. A legacy form field's says what control it is.
        void BeginField(FieldChar fieldChar, OoxmlRun run)
        {
            var formField = FieldParser.ParseFormField(fieldChar, run);
            if (formField is CheckBoxFormFieldElement checkBoxField &&
                !InHiddenField())
            {
                AddCheckBox(checkBoxField, run);
            }

            closedFields ??= ClosedFields();
            fieldStack.Push(
                new()
                {
                    Unclosed = !closedFields.Contains(fieldChar),
                    // Text-input and dropdown legacy fields deliberately DON'T emit their block widgets:
                    // Word's print layout renders just the field's cached result text inline ("Name: Enter
                    // your name" on one line, form_text_fields/form_dropdowns expected renders), and that
                    // cached text lives in the ordinary runs between the field's separate and end.
                    Form = formField switch
                    {
                        TextFormFieldElement => new()
                        {
                            Kind = FormControlKind.Text
                        },
                        DropDownFormFieldElement dropDown => new()
                        {
                            Kind = FormControlKind.DropDown,
                            Items = dropDown.Items
                        },
                        _ => null
                    }
                });
        }

        void EndField(FieldParseState state, OoxmlRun run)
        {
            // The cached result's runs are what the form field shows; they keep their text
            // (layout draws it as Word prints it) and share one control for the HTML export.
            // A result a drawing split the paragraph across is left as text.
            if (state is {Form: { } form, FormResultStart: >= 0 and var start} &&
                start < runs.Count)
            {
                var shown = form with
                {
                    Value = string.Concat(runs.Skip(start).Select(_ => _.Text))
                };
                for (var index = start; index < runs.Count; index++)
                {
                    runs[index] = runs[index].WithFormControl(shown);
                }
            }

            if (state.Unclosed ||
                InHiddenField())
            {
                return;
            }

            // A field Word has not worked out yet has no separator and no result; Word works out a page
            // number as it prints.
            var field = state.InResult
                ? (state.Kind, state.NumberFormat, state.Bookmark)
                : ClassifyPageField(state.Instruction.ToString());
            if (field.Kind != PageFieldKind.None)
            {
                AddPageField(field, state.ResultText.ToString(), state.FormattedAs ?? run);
            }
        }

        // A field character among a run's children: opens a field, turns from its code to its cached
        // result, or closes it.
        void ReadFieldCharacter(FieldChar fieldChar, OoxmlRun run)
        {
            var type = fieldChar.FieldCharType?.Value;
            if (type == FieldCharValues.Begin)
            {
                BeginField(fieldChar, run);
            }
            else if (type == FieldCharValues.Separate &&
                     fieldStack.TryPeek(out var state))
            {
                state.InResult = true;
                if (state.Form != null)
                {
                    state.FormResultStart = runs.Count;
                }

                (state.Kind, state.NumberFormat, state.Bookmark) = ClassifyPageField(state.Instruction.ToString());
                state.FormattedAs = run;
            }
            else if (type == FieldCharValues.End &&
                     fieldStack.TryPop(out var ended))
            {
                EndField(ended, run);
            }
        }

        // A run's child that is a field's rather than the paragraph's text: part of its code, or of a page
        // number's cached result, whose text is kept for the exporters.
        void ReadHiddenChild(OpenXmlElement child, OoxmlRun run)
        {
            var state = fieldStack.Peek();
            if (ReferenceEquals(child, run.RunProperties) ||
                (state.InResult && state.Kind == PageFieldKind.None))
            {
                return;
            }

            if (!state.InResult)
            {
                // A field's code in a w:t is its code all the same (Word 2026-12-24).
                if (child is OoxmlFieldCode or Text)
                {
                    state.Instruction.Append(child.InnerText);
                    state.FormattedAs ??= run;
                }

                return;
            }

            if (!state.ResultMet)
            {
                state.ResultMet = true;
                state.FormattedAs = run;
            }

            if (child is Text own)
            {
                state.ResultText.Append(own.Text.ReplaceSeparatorsWithSpace());
                return;
            }

            foreach (var text in child.Descendants<Text>())
            {
                state.ResultText.Append(text.Text.ReplaceSeparatorsWithSpace());
            }
        }

        // A FORMCHECKBOX is an INLINE glyph in Word — "☐ Option 1" flows on one line — so it becomes a run
        // (☐/☒ live in the embedded Morph Bullets face), not a block widget. ffData's size is half-points;
        // auto-sized boxes track the surrounding run size.
        void AddCheckBox(CheckBoxFormFieldElement checkBoxField, OoxmlRun run)
        {
            var checkBoxProperties = ParseRunProperties(run.RunProperties, mainPart, paragraphStyleId) with
            {
                FontFamily = "Morph Bullets"
            };
            if (checkBoxField.SizePoints > 0)
            {
                checkBoxProperties = checkBoxProperties with
                {
                    FontSizePoints = checkBoxField.SizePoints
                };
            }

            var checkBoxText = checkBoxField.Checked ? "☒" : "☐";
            runs.Add(
                new()
                {
                    Text = checkBoxText,
                    Properties = checkBoxProperties,
                    HyperlinkUrl = linkUrl,
                    FormControl = new()
                    {
                        Kind = FormControlKind.CheckBox,
                        Checked = checkBoxField.Checked,
                        Value = checkBoxText
                    }
                });
        }

        // Check for numbering (direct on paragraph or from style)
        var numberingInfo = GetNumberingInfo(paraProps, mainPart, paragraphStyleId, markStyleId);
        var label = numberingInfo;
        if (host != null)
        {
            (label, numberingInfo) = EmbeddedLabelOf(label, paraProps, paragraphStyleId);
        }

        if (numberingInfo != null)
        {
            // OOXML indent cascade for a numbered paragraph. Each component (left / hanging)
            // resolves independently — a layer may set only one of them and inherit the rest —
            // and the numbering level's <w:ind> sits at a different layer depending on how the
            // numbering was attached:
            //   - numPr directly on the paragraph: the level's indent behaves like direct
            //     formatting and overrides the style's (dot_points: ListParagraph's flat 720
            //     loses to the level's 720..4320 progression, matching Word).
            //   - numPr inherited from the style: the style definition is self-consistent —
            //     its own <w:ind> deliberately overrides the level it references
            //     (agendas-minutes/17: the Bullets style tightens the level's 1800 to 360).
            // Direct paragraph <w:ind> wins over both.
            ParagraphProperties? styleDefaults = null;
            if ((formatStyleId ?? paragraphStyleId) is { } indentStyleId &&
                styleParagraphProperties != null)
            {
                styleParagraphProperties.TryGetValue(indentStyleId, out styleDefaults);
            }

            var directInd = paraProps?.GetFirstChild<Indentation>();
            var directHasLeft = directInd?.LeftPoints() != null;
            // A paragraph's own w:firstLine states its hanging too, as none (FirstLineOf): ole_chart_preview's
            // Heading 1 indents its first line 360 over its level's 432 hanging
            var directHasHanging = directInd?.Hanging?.HasValue == true ||
                                   directInd?.FirstLine?.HasValue == true;

            // Within this block the numbering resolved, so a present direct numPr is what
            // supplied it (a direct numPr with numId 0 removes numbering entirely and never
            // reaches here).
            var numberingIsDirect = paraProps?.GetFirstChild<NumberingProperties>() != null;

            // A layer "has" the value when it's non-zero - we can't distinguish "explicitly 0"
            // from "default 0" without re-parsing, but in practice any zero indent means the
            // layer didn't set one and the next should fill in.
            var (styleIndentsLeft, styleIndentsHanging, styleStatesFirstLine) = (formatStyleId ?? paragraphStyleId) is { } listed ? StyleIndentBeforeList(listed) : (true, true, false);
            var styleHasLeft = styleIndentsLeft && (styleDefaults?.LeftIndentPoints ?? 0) > 0;
            var styleHasHanging = styleIndentsHanging && (styleDefaults?.HangingIndentPoints ?? 0) > 0;
            var numberingHasLeft = numberingInfo.IndentPoints > 0;
            var numberingHasHanging = numberingInfo.HangingIndentPoints > 0;

            double leftIndent;
            double hangingIndent;
            if (numberingIsDirect)
            {
                leftIndent = directHasLeft ? props.LeftIndentPoints
                    : numberingHasLeft ? numberingInfo.IndentPoints
                    : styleDefaults?.LeftIndentPoints ?? 0;
                hangingIndent = directHasHanging ? props.HangingIndentPoints
                    : numberingHasHanging ? numberingInfo.HangingIndentPoints
                    : styleDefaults?.HangingIndentPoints ?? 0;
            }
            else
            {
                leftIndent = directHasLeft ? props.LeftIndentPoints
                    : styleHasLeft ? styleDefaults!.LeftIndentPoints
                    : numberingInfo.IndentPoints;
                // A style that states its first line replaces the level's hanging indent with it, as
                // a paragraph's own does: resumes/14's ListBullet (left=288 firstLine=0) sets its
                // bullets at 288 and their text at the next default stop, where keeping the level's
                // 360 hanging stood both 38px left of Word's
                hangingIndent = directHasHanging ? props.HangingIndentPoints
                    : styleHasHanging ? styleDefaults!.HangingIndentPoints
                    : styleStatesFirstLine ? 0
                    : numberingInfo.HangingIndentPoints;
            }

            props = props with
            {
                Numbering = label,
                LeftIndentPoints = leftIndent,
                HangingIndentPoints = hangingIndent
            };
        }

        // A right-to-left paragraph (w:bidi) starts at the right, and its w:jc and w:ind name its start
        // and end sides rather than left and right. Probed in Word 16 (_probe_bidi, 2026-11-28): with
        // no jc, jc="left" or jc="start" its line stands at the right margin, and with jc="right" or
        // "end" at the left; w:left="1440" stands it an inch in from the right and w:right="1440" leaves
        // it there. Its first line's indent is at the right too, which the layout places
        // (Fragmenter.StartShift).
        if (props.IsRightToLeft)
        {
            props = props with
            {
                LeftIndentPoints = props.RightIndentPoints,
                RightIndentPoints = props.LeftIndentPoints,
                Alignment = props.Alignment switch
                {
                    TextAlignment.Left => TextAlignment.Right,
                    TextAlignment.Right => TextAlignment.Left,
                    _ => props.Alignment
                }
            };
        }

        props = shared.Share(props);

        // The text gathered so far, closed off as a paragraph ahead of what ends it.
        void EndParagraph()
        {
            if (runs.Count == 0)
            {
                return;
            }

            result.Add(
                new ParagraphElement
                {
                    Runs = new List<Run>(runs),
                    Properties = props
                });
            runs.Clear();
        }

        // The text gathered ahead of a drawing is closed off as a paragraph of its own only
        // when the drawing takes a place in the flow (an inline WordArt box, ink). Floating
        // art is lifted out of the line: the text either side of its anchor is still ONE
        // paragraph on one line (brochures/06's second page opens on a 4pt paragraph
        // holding a space, an anchored group and another space).
        void EndParagraphAhead(IReadOnlyList<DocumentElement> drawn)
        {
            if (drawn.All(_ => _ is FloatingShapeElement or FloatingImageElement or FloatingTextBoxElement or FloatingWordArtElement))
            {
                return;
            }

            EndParagraph();
        }

        // What the text goes round of the paragraph's floats (ParagraphElement.Wraps)
        List<WrapArea>? wraps = null;

        void AddWrap(WrapArea? area)
        {
            if (area != null)
            {
                (wraps ??= []).Add(area);
            }
        }

        // A run's drawing, and what text keeps clear of round one that floats. A text box that stands alone in
        // its drawing takes its size from its text, which is what the text goes round, and so may a group's.
        void AddDrawing(Drawing drawing, OoxmlRun run)
        {
            var before = result.Count;
            AddDrawn(drawing, run);
            if (AnchorOf(drawing) is not { } anchor ||
                ReadWrapArea(anchor) is not { } area)
            {
                return;
            }

            var drawn = result.Skip(before).ToList();
            var boxes = drawn.OfType<FloatingTextBoxElement>().ToList();
            AddWrap(boxes is [{InGroup: false} textBox]
                ? area.Round(textBox)
                : area with {Group = drawn.FirstOrDefault(_ => _.Group != null)?.Group});
        }

        // A drawing (an image, an icon, WordArt, ink or shapes) of a run. An inline picture stands among the
        // runs, carrying the link the run is in as text does.
        void AddDrawn(Drawing drawing, OoxmlRun run)
        {
            // Try background shapes first (solid fill behind text)
            // May return multiple shapes when a WordprocessingGroup contains multiple non-decorative shapes
            var anchor = AnchorOf(drawing);
            var drawingChildSources = new Dictionary<DocumentElement, OpenXmlElement>();
            var shapeElements = anchor == null
                ? []
                : ShapeParser.ParseBackgroundShapes(drawing, currentThemeColors, themePart, ResolveHostPart(drawing, mainPart), GetPartBytes, drawingChildSources, PositionOf(anchor));

            // Check if there's a group - groups may contain text boxes and images even without shapes
            var hasGroup = drawing.OutsideText().OfType<WPG.WordprocessingGroup>().Any();

            // Inline shape groups (no behindDoc anchor, just <wp:inline> with a wpg:wgp inside)
            // need to flow with the surrounding text rather than render as floating block content.
            // Skip the group-as-block branch for inline drawings so the inline-image path catches them.
            var isInline = anchor == null;
            var isInlineGroup = hasGroup && isInline;

            // A FRONT-of-text anchored drawing whose art is a blip-filled, painted or line
            // text-free wsp reaches neither ShapeParser (behindDoc-only) nor the
            // pic-based image path, so it goes through the walk (newsletters/08's cover
            // photo, resumes/10's accent circle, cards/01's dashed fold guides), and so does
            // one that is only a line, or is filled by its style alone: Word draws all three
            // (2026-12-24). For behindDoc standalones ShapeParser already emitted a copy and the
            // position/size dedup below eats the walk's twin. Text-CARRYING solid shapes
            // stay on the ParseTextBox path further down, as an empty text box's frame does.
            var hasAnchoredFillShape =
                anchor != null &&
                drawing.OutsideText().OfType<WPS.WordprocessingShape>().Any(shape =>
                    shape.GetFirstChild<WPS.ShapeProperties>() is { } shapeProperties &&
                    (shapeProperties.GetFirstChild<A.BlipFill>() != null ||
                     TextBoxHasNoText(shape) &&
                     (!WordShapeFill.Read(shape, themePart, currentThemeColors).IsNone ||
                      ShapeParser.IsLineShape(shapeProperties) ||
                      shape.GetFirstChild<WPS.TextBoxInfo2>() == null &&
                      ShapeParser.ExtractLineStyle(shape, shapeProperties, currentThemeColors) is {color: not null, widthPoints: > 0})));

            if ((shapeElements.Count > 0 || hasGroup || hasAnchoredFillShape) &&
                !isInlineGroup)
            {
                // For grouped drawings anchored inside table cells the walk below owns the
                // children: its nested-group transform math is right, while ShapeParser's
                // flat anchor-extent scaling emits them oversized at group-local positions
                // (business/05's corner tiles, 2.4x) that the size-sensitive dedup cannot
                // pair. Body-level groups keep the dual-parser + dedup: there ShapeParser's
                // flat scaling is right (agendas-minutes/02, newsletters/01/12, wedding/11).
                var cellGroup = hasGroup &&
                                para.Ancestors<OfficeOpenXml.Wordprocessing.TableCell>().Any();

                // ShapeParser's flat anchor-extent scaling is only meaningful when the
                // group's nesting is identity (chOff==off, chExt==ext, no rotation) —
                // Word's usual pattern, where a child's raw EMU coordinates already
                // live in the root space. A NON-identity nested grpSp rescales or
                // rotates its children (labels/16's bear sub-groups scale 1.55×), and
                // SP's per-child flat math puts them at garbage positions that the
                // size-sensitive dedup can't match — the walk's composed nested
                // transform is the only correct owner there, exactly as for cell
                // groups.
                // A group turned as a whole, or that goes by its text boxes' text, is the walk's too.
                var nonIdentityNesting = hasGroup &&
                                         (HasNonIdentityNestedGroup(drawing) ||
                                          IsRootTurned(drawing) ||
                                          drawing.OutsideText().OfType<WPG.WordprocessingGroup>().Any(HasBoxSizedByText));
                var walkOwnsChildren = cellGroup || nonIdentityNesting;

                // Also check for images in the same drawing/group (e.g., decorative overlays, SVG backgrounds)
                var childSources = drawingChildSources;
                var overlayImages = ParseDrawingElements(drawing, mainPart, childSources);

                // Parse text boxes and solid fill shapes inside the shapes/group (they contain the actual content).
                // Skip any solid-fill FloatingShapeElement whose position/size matches one
                // already emitted by ShapeParser above — both parsers traverse the same wgp
                // group and would otherwise produce duplicates.
                var shapesFromDrawing = ParseAllShapesFromDrawing(drawing, mainPart, childSources);
                var walkSurvivors = new List<DocumentElement>();
                foreach (var shape in shapesFromDrawing)
                {
                    // The position/size dedup only applies when ShapeParser's output was
                    // actually emitted — for cell-anchored groups it is skipped above,
                    // and deduping against it here would silently eat the only copy
                    // (labels/14's navy card bodies matched ShapeParser's twins).
                    if (!walkOwnsChildren &&
                        shape is FloatingShapeElement fse &&
                        shapeElements.Any(existing =>
                            Math.Abs(existing.HorizontalPositionPoints - fse.HorizontalPositionPoints) < 0.5 &&
                            Math.Abs(existing.VerticalPositionPoints - fse.VerticalPositionPoints) < 0.5 &&
                            Math.Abs(existing.WidthPoints - fse.WidthPoints) < 0.5 &&
                            Math.Abs(existing.HeightPoints - fse.HeightPoints) < 0.5))
                    {
                        continue;
                    }

                    walkSurvivors.Add(shape);
                }

                // A text box draws its shape's fill and frame itself, at the size its text gives it.
                shapeElements.RemoveAll(shape =>
                    childSources.TryGetValue(shape, out var source) &&
                    walkSurvivors.Any(_ =>
                        _ is FloatingTextBoxElement &&
                        childSources.TryGetValue(_, out var boxSource) &&
                        ReferenceEquals(source, boxSource)));

                // Word paints a group's children back-to-front in DOCUMENT order, but the
                // two sweeps above emit all pictures then all shapes/text boxes — labels/06's
                // "ADMIT ONE" captions sank under their ticket-body pictures while
                // labels/11's white base boxes floated over its purple brush art (each
                // needs the opposite phase order, so no concatenation is ever right).
                // Re-interleave by each element's source child position within the wgp.
                // OrderBy is stable, and elements without a mapped source keep their relative
                // order at the end.
                var groupForOrder = drawing.OutsideText().OfType<WPG.WordprocessingGroup>().FirstOrDefault();
                // The walk parses blip-filled (image-textured) shapes with the same
                // composed transforms as everything else, so walk-owned groups
                // suppress ShapeParser's output entirely — keeping its image shapes
                // alongside the walk's would double-draw them, because the
                // position/size dedup above is skipped for walk-owned groups.
                var groupChildren = (walkOwnsChildren
                        ? []
                        : shapeElements.Cast<DocumentElement>())
                    .Concat(overlayImages)
                    .Concat(walkSurvivors);
                if (groupForOrder != null)
                {
                    var documentOrder = GroupDrawables(groupForOrder)
                        .Select((node, index) => (Node: node, Index: index))
                        .ToDictionary(_ => _.Node, _ => _.Index);
                    groupChildren = groupChildren.OrderBy(_ =>
                    {
                        if (childSources.TryGetValue(_, out var source) &&
                            documentOrder.TryGetValue(source, out var ordinal))
                        {
                            return ordinal;
                        }

                        return int.MaxValue;
                    });
                }

                var drawn = groupChildren.ToList();
                if (groupForOrder != null &&
                    anchor != null &&
                    ReadFloatingGroup(groupForOrder, anchor, drawn, childSources) is { } floating)
                {
                    foreach (var member in drawn)
                    {
                        member.Group = floating;
                    }
                }

                if (!IsTabOnly(runs))
                {
                    EndParagraphAhead(drawn);
                }

                result.AddRange(drawn);

                return;
            }

            // Try ink first, then WordArt, then fall back to image
            var inkElement = InkParser.ParseInk(drawing, mainPart);
            if (inkElement != null)
            {
                // Emit current paragraph content before the ink
                EndParagraph();

                result.Add(inkElement);
            }
            else
            {
                var wordArtElement = ParseWordArt(
                    drawing,
                    mainPart,
                    props.Alignment,
                    spacingBefore: runs.Count > 0 ? 0 : props.SpacingBeforePoints,
                    spacingAfter: props.SpacingAfterPoints,
                    hostParagraph: runs.Count > 0 ? null : props);
                if (wordArtElement != null)
                {
                    EndParagraphAhead([wordArtElement]);
                    result.Add(wordArtElement);
                }
                else if (isInline)
                {
                    // What stands in the line flows with its text: a picture, a chart, a shape, a text box.
                    // Its run is set in the run's own font like any other:
                    // what a line keeps under a picture, and the pitch of a line a
                    // thin rule stands alone on, are that font's (resumes/09's sidebar
                    // rules: a 0.7pt rectangle in a 9.5pt heading style). A picture a tracked
                    // change inserted or deleted carries its mark, which the layout draws.
                    var inlineRun = TryParseInlineImageRun(drawing, mainPart, ApplyRevisionMark(ParseRunProperties(run.RunProperties, mainPart, paragraphStyleId), RevisionOf(run)));
                    if (inlineRun != null)
                    {
                        runs.Add(linkUrl == null ? inlineRun : inlineRun.WithHyperlink(linkUrl));
                    }
                }
                else
                {
                    // A text box, or pictures: floating ones are block elements
                    var floating = new List<DocumentElement>();
                    if (ParseTextBox(drawing, mainPart) is { } textBoxElement)
                    {
                        floating.Add(textBoxElement);
                    }
                    else
                    {
                        floating.AddRange(ParseDrawingElements(drawing, mainPart));
                    }

                    if (floating.Count > 0)
                    {
                        EndParagraphAhead(floating);
                        result.AddRange(floating);
                    }
                }
            }
        }

        // What a run holds, in order: its text, with its line breaks in place, each drawing where it stands
        // in the text (python-docx puts a picture and its caption in one run), and each page or column break
        // closing the paragraph on the text ahead of it, the text after it opening the next (python-docx
        // writes <w:t>End.</w:t><w:br w:type="page"/> as one run too). A field's characters open and close it
        // where they stand among them.
        // paginationHints: whether the page breaks Word last rendered count, where the document keeps them.
        void AddRun(OoxmlRun run, bool paginationHints = false)
        {
            // A run wholly of a field's code, or of a page number's cached result, sets no text.
            if (InHiddenField() &&
                !run.Elements<FieldChar>().Any())
            {
                foreach (var hidden in run.ChildElements)
                {
                    ReadHiddenChild(hidden, run);
                }

                return;
            }

            Dictionary<OpenXmlElement, int>? placesAt = null;
            foreach (var descendant in run.Descendants())
            {
                if (descendant is Drawing or Picture or OoxmlEmbeddedObject or FieldChar ||
                    (descendant is Break {Type: { } type} &&
                     (type.Value == BreakValues.Page || type.Value == BreakValues.Column)))
                {
                    placesAt = new(ReferenceEqualityComparer.Instance);
                    break;
                }
            }

            var parsed = ParseRun(run, mainPart, paragraphStyleId, linkUrl, emitLineBreaks: true, placesAt: placesAt);
            var taken = 0;

            // Adds what was read of the run up to a place in it, unless that is a field's.
            void Take(int until)
            {
                if (!InHiddenField())
                {
                    runs.AddRange(parsed.Skip(taken).Take(until - taken));
                }

                taken = until;
            }

            foreach (var runChild in run.ChildElements)
            {
                if (placesAt != null &&
                    placesAt.TryGetValue(runChild, out var before))
                {
                    Take(before);
                }

                if (runChild is FieldChar fieldChar)
                {
                    ReadFieldCharacter(fieldChar, run);
                    continue;
                }

                if (InHiddenField())
                {
                    ReadHiddenChild(runChild, run);
                    continue;
                }

                if (placesAt != null)
                {
                    if (runChild is Drawing drawing)
                    {
                        AddDrawing(drawing, run);
                    }
                    else
                    {
                        // Within an mc:AlternateContent. A drawing in a text box's text is of the box's own
                        // paragraphs.
                        foreach (var nested in runChild.OutsideText().OfType<Drawing>())
                        {
                            AddDrawing(nested, run);
                        }

                        // What VML draws: an OLE object from the preview picture it stores, and a w:pict's
                        // pictures, in the line or floating as its shape says.
                        AddVmlPictures(runChild, run, mainPart, paragraphStyleId, linkUrl, runs, result, AddWrap);
                    }
                }

                if (runChild is Break breakElement)
                {
                    // Line breaks (no type or TextWrapping) are among the runs ParseRun read.
                    var breakType = breakElement.Type?.Value;
                    if (breakType == BreakValues.Page)
                    {
                        EndParagraph();
                        result.Add(new PageBreakElement());
                    }
                    else if (breakType == BreakValues.Column &&
                             !IgnoresBreak(breakElement))
                    {
                        EndParagraph();
                        result.Add(new ColumnBreakElement());
                    }
                }
                else if (paginationHints &&
                         lastRenderedPageBreakCount >= 20 &&
                         runChild is LastRenderedPageBreak &&
                         !run.Descendants<Text>().Any() &&
                         !run.Descendants<DeletedText>().Any() &&
                         !run.Descendants<Break>().Any())
                {
                    // Word caches pagination using lastRenderedPageBreak. Only treat it as a page boundary hint
                    // when the document has lots of these markers (i.e., likely reflects full-document pagination).
                    if (result.LastOrDefault() is not PageBreakElement)
                    {
                        EndParagraph();
                        result.Add(
                            new PageBreakElement
                            {
                                FromPaginationHint = true
                            });
                    }
                }
            }

            // What follows the last of them, or the whole run where it has none.
            Take(parsed.Count);
        }

        void AddMath(OpenXmlElement equation)
        {
            var from = runs.Count;
            MathParser.AppendMathText(runs, equation);
            if (linkUrl == null)
            {
                return;
            }

            for (var index = from; index < runs.Count; index++)
            {
                runs[index] = runs[index].WithHyperlink(linkUrl);
            }
        }

        // A child of the paragraph, or of a link, an inline content control or a simple field in it: Word lays out
        // what those hold as it does the paragraph's own runs, so it is read the same way.
        void AddChild(OpenXmlElement child)
        {
            switch (child)
            {
                case SdtRun sdtRun:
                    if (IsContentControlType(sdtRun))
                    {
                        // Emit current paragraph content before the content control
                        EndParagraph();

                        var contentControl = ParseSdtRun(sdtRun, mainPart, paragraphStyleId);
                        if (contentControl != null)
                        {
                            result.Add(contentControl);
                        }

                        break;
                    }

                    // An inline (run-level) content control: its content stands in the line.
                    if (sdtRun.SdtContentRun is { } sdtRunContent)
                    {
                        // A checkbox, drop-down, combo box or date: the runs added from here on show
                        // its value, and each is told so below.
                        var controlFrom = runs.Count;
                        var elementsBefore = result.Count;
                        foreach (var content in ParagraphChildren(sdtRunContent))
                        {
                            AddChild(content);
                        }

                        // A break or a drawing that split the paragraph split the control with it, which
                        // is left as its text.
                        if (!result.Skip(elementsBefore).OfType<ParagraphElement>().Any() &&
                            FormControlOf(sdtRun.SdtProperties, string.Concat(runs.Skip(controlFrom).Select(_ => _.Text))) is { } formControl)
                        {
                            for (var index = controlFrom; index < runs.Count; index++)
                            {
                                runs[index] = runs[index].WithFormControl(formControl);
                            }
                        }
                    }

                    break;

                // A cell- or block-level content control met among a paragraph's children: its runs
                // read in order, each with its breaks, so a break never takes its run's text with it.
                case SdtCell sdtCell:
                    foreach (var sdtCellRun in sdtCell.Descendants<OoxmlRun>())
                    {
                        AddRun(sdtCellRun);
                    }

                    break;

                case SdtBlock sdtBlock:
                    foreach (var sdtBlockRun in sdtBlock.Descendants<OoxmlRun>())
                    {
                        AddRun(sdtBlockRun);
                    }

                    break;

                case SimpleField simpleField:
                    // w:fldSimple wraps the cached result runs of a legacy field. A PAGE/NUMPAGES/
                    // SECTIONPAGES/PAGEREF field collapses to one tagged run (cached text kept for the
                    // exporters; the renderers substitute the live value); anything else renders
                    // its cached result inline. The instruction is also captured on FieldCodes.
                    var pageField = ClassifyPageField(simpleField.Instruction?.Value);
                    if (pageField.Kind == PageFieldKind.None)
                    {
                        foreach (var content in ParagraphChildren(simpleField))
                        {
                            AddChild(content);
                        }
                    }
                    else if (!InHiddenField())
                    {
                        AddPageField(
                            pageField,
                            string.Concat(simpleField.Descendants<Text>().Select(_ => _.Text)),
                            simpleField.Descendants<OoxmlRun>().FirstOrDefault());
                    }

                    break;

                case Hyperlink hyperlink:
                    // w:hyperlink wraps runs that point at an external URL or internal anchor. What it holds
                    // is read as it is anywhere else, a picture (a logo, a social icon) and a page number
                    // among them: Word prints the live page of a table of contents' PAGEREFs, which stand in
                    // links, as it does of any other's. The link target is captured on each run so
                    // the HTML/Markdown exporters can emit links (raster rendering ignores it).
                    var outerUrl = linkUrl;
                    linkUrl ??= ResolveHyperlinkUrl(hyperlink, mainPart);
                    foreach (var content in ParagraphChildren(hyperlink))
                    {
                        AddChild(content);
                    }

                    linkUrl = outerUrl;
                    break;

                case OfficeOpenXml.Math.OfficeMath inlineMath:
                    // Office Math (OMML) — render the textual content of m:t descendants as a fallback.
                    // Proper math layout (radicals, fractions, sub/superscripts, big operators) is
                    // not modelled, so symbols and structure are lost; equations like "a²+b²=c²"
                    // come through as "a2+b2=c2" but at least don't disappear from the page.
                    AddMath(inlineMath);
                    break;

                case OfficeOpenXml.Math.Paragraph mathPara:
                    AddMath(mathPara);

                    // m:oMathPara is display math: Word centres the equation block — OMML's
                    // m:oMathParaPr/m:jc defaults to centerGroup. A w:jc on the paragraph itself
                    // still wins; an explicit m:jc left/right is honoured.
                    if (paraProps?.GetFirstChild<Justification>() == null)
                    {
                        var mathJustification = mathPara.ParagraphProperties?
                            .GetFirstChild<OfficeOpenXml.Math.Justification>()?.Val?.Value;
                        var mathAlignment = TextAlignment.Center;
                        if (mathJustification != null)
                        {
                            if (mathJustification == OfficeOpenXml.Math.JustificationValues.Left)
                            {
                                mathAlignment = TextAlignment.Left;
                            }
                            else if (mathJustification == OfficeOpenXml.Math.JustificationValues.Right)
                            {
                                mathAlignment = TextAlignment.Right;
                            }
                        }

                        props = shared.Share(
                            props with
                            {
                                Alignment = mathAlignment
                            });
                    }

                    break;

                case OoxmlRun run:
                    if (InHiddenField() &&
                        !run.Elements<FieldChar>().Any())
                    {
                        AddRun(run);
                        break;
                    }

                    // A legacy VML text box (w:pict with no DrawingML twin): its text, in a box.
                    foreach (var vmlTextBox in ParseVmlTextBoxes(run, mainPart))
                    {
                        EndParagraphAhead([vmlTextBox]);
                        result.Add(vmlTextBox);
                        AddWrap(WrapArea.Of(vmlTextBox));
                    }

                    // A legacy VML WordArt (w:pict with a v:textpath): Word's text watermark among them.
                    foreach (var vmlWordArt in ParseVmlWordArt(run))
                    {
                        EndParagraphAhead([vmlWordArt]);
                        result.Add(vmlWordArt);
                    }

                    AddRun(run, paginationHints: true);
                    break;
            }
        }

        foreach (var child in ParagraphChildren(para))
        {
            AddChild(child);
        }

        // Floating art — behind-text or in-front; a shape, picture, text box or WordArt — is lifted
        // out of the flow, so a paragraph that produced only that is still an empty paragraph whose
        // mark takes a line, whether or not the shape parser understood the drawing (resumes/10's
        // accent circles, business-plans/13's cover image and shape, cards/02's ticket text box).
        var onlyFloatingArt = result.Count > 0 &&
                              result.All(_ => _ is FloatingShapeElement or FloatingImageElement or FloatingTextBoxElement or FloatingWordArtElement);

        // Add remaining content
        if (runs.Count == 0 &&
            (result.Count == 0 ||
             (onlyFloatingArt &&
              props.SpacingAfterPoints <= 0)))
        {
            // Empty paragraph - still counts for spacing
            // Keep runs empty so the renderer can avoid creating spurious extra pages at document end.
            // A paragraph whose only purpose is carrying the sectPr consumes no line number, and for a
            // CONTINUOUS break draws no line either — only its spacing survives (Word-probed; see
            // ParagraphElement.IsSectionBreakMark).
            //
            // Restricted to continuous breaks because that is what the probe measured. A next-page
            // mark ends the outgoing page, where its line decides whether the content before it fits —
            // unprobed (it moved sample.docx from 6 pages to 5 with no Word reference to settle it).
            result.Add(
                new ParagraphElement
                {
                    Runs = [],
                    Properties = sectionBreak != null
                        ? props with
                        {
                            SuppressLineNumbers = true
                        }
                        : props,
                    IsSectionBreakMark = sectionBreak is {BreakType: SectionBreakType.Continuous}
                });
        }
        else if (runs.Count > 0)
        {
            result.Add(
                new ParagraphElement
                {
                    Runs = runs,
                    Properties = props
                });
        }
        else if (props.SpacingAfterPoints > 0 &&
                 onlyFloatingArt)
        {
            // Paragraph contained only behind-text decorative shapes (a "background
            // placeholder" pattern) but carries explicit spacing-after — Word honours
            // that spacing so the following block sits the correct distance below.
            // Emit a marker paragraph (IsAnchorOnlyMark), laid out with a line like any mark,
            // that keeps its spacing-before too (Word's XPS of agendas-minutes/14, 2026-10-27:
            // its 3pt w:before stands above the first baseline).
            result.Add(
                new ParagraphElement
                {
                    Runs = [],
                    Properties = props,
                    IsAnchorOnlyMark = true
                });
        }
        else if (result.Count > 0 &&
                 result[^1] is ColumnBreakElement)
        {
            // A paragraph that ENDS at a column break still has its mark, and Word places it at
            // the top of the NEXT column as a line of its own — the following paragraph starts one
            // line (plus this paragraph's after-spacing) further down (column_breaks, mixed_breaks).
            // Deliberately NOT done for page breaks: the page-break mark interacts with FinishPage's
            // blank-page rules (see the sectPr note above) and needs its own adjudication.
            result.Add(
                new ParagraphElement
                {
                    Runs = [],
                    Properties = props
                });
        }

        // Add section break after paragraph content
        if (sectionBreak != null)
        {
            result.Add(sectionBreak);
        }

        // Automatic text turns white over a dark PARAGRAPH shading, the same contrast rule cell shading
        // gets (see IsDarkForAutomaticText for the Word-probed formula and threshold). Applied here, over
        // every paragraph this method built, because the runs are flushed into ParagraphElements at a
        // dozen points above and each would otherwise need its own call. Runs still lacking a colour are
        // the automatic ones — an explicit w:color has already filled ColorHex in and wins. Run-level
        // w:shd is resolved in ParseRunProperties instead, where the run's own fill is in hand.
        // Ahead of what is tied to a paragraph below, since each it recolours is made anew.
        for (var i = 0; i < result.Count; i++)
        {
            if (result[i] is ParagraphElement {Properties.BackgroundColorHex: { } fill} shaded &&
                IsDarkForAutomaticText(fill))
            {
                result[i] = ApplyDefaultRunColorToParagraph(shaded, "FFFFFF");
            }
        }

        // Wire this paragraph's floats to their anchor: every float parsed by this call belongs to
        // THIS paragraph, whatever side of the flush ordering it landed on, and a Word probe (2026-08-05,
        // _probe_anchor_ref) pins the reference to the paragraph's PRE-SPACING top — an offset-0
        // paragraph-anchored shape on a 60pt-before paragraph sits at the previous paragraph's bottom
        // edge, not at the line top. Multiple fragments in one call (splits around breaks) anchor to the
        // FIRST — the paragraph's start. A call that produced no paragraph leaves the anchor null and
        // the layout falls back to the flow cursor, which is the same position.
        var anchorParagraph = result.OfType<ParagraphElement>().FirstOrDefault();
        if (anchorParagraph != null)
        {
            foreach (var element in result)
            {
                switch (element)
                {
                    case FloatingImageElement {AnchorParagraph: null} image:
                        image.AnchorParagraph = anchorParagraph;
                        break;
                    case FloatingShapeElement {AnchorParagraph: null} shape:
                        shape.AnchorParagraph = anchorParagraph;
                        break;
                    case FloatingTextBoxElement {AnchorParagraph: null} textBox:
                        textBox.AnchorParagraph = anchorParagraph;
                        break;
                    case FloatingChartElement {AnchorParagraph: null} chart:
                        chart.AnchorParagraph = anchorParagraph;
                        break;
                }
            }
        }

        if (wraps != null &&
            result.OfType<ParagraphElement>().FirstOrDefault() is { } wrapped)
        {
            wrapped.Wraps = wraps;
        }

        // Where Word's change bars stand for a revision of the w:p itself: its properties' beside its
        // first line, its mark's beside its last.
        var revisedProperties = paraProps?.GetFirstChild<ParagraphPropertiesChange>() != null ||
                                paraProps?.NumberingProperties?.GetFirstChild<NumberingChange>() != null;
        var revisedMark = paraProps?.ParagraphMarkRunProperties?.ChildElements.Any(_ => _ is Inserted or Deleted or MoveFrom or MoveTo or ParagraphMarkRunPropertiesChange) == true;
        if (revisedProperties &&
            result.OfType<ParagraphElement>().FirstOrDefault() is { } firstBuilt)
        {
            firstBuilt.PropertiesRevised = true;
        }

        if (revisedMark &&
            result.OfType<ParagraphElement>().LastOrDefault() is { } lastBuilt)
        {
            lastBuilt.MarkRevised = true;
            lastBuilt.MarkRevision = paraProps!.ParagraphMarkRunProperties!.ChildElements switch
            {
                var marks when marks.Any(_ => _ is Deleted or MoveFrom) => TrackedRevision.Deleted,
                var marks when marks.Any(_ => _ is Inserted or MoveTo) => TrackedRevision.Inserted,
                _ => TrackedRevision.None
            };
        }

        // Last, once every paragraph this call builds has its final form: a w:p split around a break
        // is several paragraphs here and one in the file.
        if (paragraphSources?.TryGetValue(para, out var source) == true)
        {
            foreach (var element in result)
            {
                if (element is ParagraphElement built)
                {
                    built.Source = source;
                }
            }
        }

        // A bookmark is on the page its w:p begins on, so it is tied to the first paragraph that w:p
        // was read as (a break can make a w:p more paragraphs, or none).
        if (bookmarkParagraphs?.ContainsKey(para) == true)
        {
            bookmarkParagraphs[para] = result.OfType<ParagraphElement>().FirstOrDefault();
        }

        return result;
    }

    static IReadOnlyList<TabStop> ParseTabs(OpenXmlCompositeElement? props, IReadOnlyList<TabStop> inheritedTabs)
    {
        var tabsEl = props?.GetFirstChild<OoxmlTabs>();
        if (tabsEl == null)
        {
            return inheritedTabs;
        }

        // Merge inherited + inline. Inline w:val="clear" removes inherited stops at that position.
        var map = new Dictionary<double, TabStop>();
        foreach (var inherited in inheritedTabs)
        {
            map[inherited.PositionPoints] = inherited;
        }

        foreach (var tabStop in tabsEl.Elements<OoxmlTabStop>())
        {
            if (tabStop.Position.TwipsToPoints() is not { } positionPoints)
            {
                continue;
            }

            var alignment = MapTabAlignment(tabStop.Val?.InnerText);
            if (alignment == TabAlignment.Clear)
            {
                map.Remove(positionPoints);
                continue;
            }

            map[positionPoints] = new()
            {
                PositionPoints = positionPoints,
                Alignment = alignment,
                Leader = MapTabLeader(tabStop.Leader?.InnerText)
            };
        }

        return [.. map.Values.OrderBy(_ => _.PositionPoints)];
    }

    static TabAlignment MapTabAlignment(string? val) =>
        val switch
        {
            "clear" => TabAlignment.Clear,
            "center" => TabAlignment.Center,
            "right" or "end" => TabAlignment.Right,
            "decimal" => TabAlignment.Decimal,
            "bar" => TabAlignment.Bar,
            _ => TabAlignment.Left
        };

    // w:ptab's alignment vocabulary is narrower than w:tab's — left / center / right only.
    static TabAlignment MapPositionalTabAlignment(string? val) =>
        val switch
        {
            "center" => TabAlignment.Center,
            "right" => TabAlignment.Right,
            _ => TabAlignment.Left
        };

    static PositionalTabBase MapPositionalTabBase(string? val) =>
        val switch
        {
            "indent" => PositionalTabBase.Indent,
            "page" => PositionalTabBase.Page,
            _ => PositionalTabBase.Margin
        };

    static TabLeader MapTabLeader(string? val) =>
        val switch
        {
            "dot" => TabLeader.Dot,
            "hyphen" => TabLeader.Hyphen,
            "underscore" => TabLeader.Underscore,
            "middleDot" => TabLeader.MiddleDot,
            "heavy" => TabLeader.Heavy,
            _ => TabLeader.None
        };

    /// <summary>The space Word's "Auto" paragraph spacing stands for.</summary>
    const double autoSpacingPoints = 14;

    /// <summary>
    /// What a paragraph's space before and after come to when either is Word's "Auto"
    /// (<c>w:beforeAutospacing</c> / <c>w:afterAutospacing</c>, what the HTML importer writes and
    /// what Word's own Normal (Web) and several template Title styles carry). The amount declared
    /// beside the flag is not used. Auto is 14pt, and nothing at all where the paragraph has no
    /// neighbour to be set off from: before the first paragraph of a table cell, after the last one,
    /// and between two consecutive items of one list. It then collapses against the neighbour's
    /// spacing like any other.
    ///
    /// <para>Word-probed 2026-10-11 (<c>_probe_autospace_a</c> / <c>_c</c>, compatibility modes 15
    /// and 12, identical: one-line paragraphs of exact 20pt lines, baselines read off the XPS). Auto
    /// before with 5pt declared opens 14.2pt of space, and with 40pt declared 13.6; auto after
    /// 14.2; an auto after against an auto before leaves 14.2, not 28. Three list items, auto on
    /// both sides, stand 20.4 and 19.8 apart with 13.6 above the first and 14.2 under the last. A
    /// cell's only paragraph, auto on both sides, sits on the baseline of the plain paragraph in the
    /// cell beside it and adds nothing under itself; in a three-paragraph cell the first takes no
    /// auto before, the last no auto after, and the middle one 14.2 either side. Unmodelled: a 30pt
    /// paragraph on single line spacing took 19.5 before and left 5.6 after.</para>
    ///
    /// <para>The compatibility setting <c>w:doNotUseHTMLParagraphAutoSpacing</c> switches all of
    /// that off: the declared amounts stand, in cells and lists too (<c>_probe_autospace_b</c>: 5pt
    /// before reads 4.8 at a cell's top and 5.4 under its last line). Under it two spacings that meet
    /// are ADDED rather than collapsed (5 and 5 leave 10), auto or declared
    /// (<see cref="ParagraphProperties.AddsSpacingBefore"/>).</para>
    /// </summary>
    (double Before, double After) ResolveAutoSpacing(Paragraph? paragraph, double before, double after, bool beforeAuto, bool afterAuto)
    {
        if (usesFixedAutoSpacing)
        {
            return (before, after);
        }

        if (beforeAuto)
        {
            if (paragraph != null &&
                (IsCellEdge(paragraph, first: true) ||
                 SharesListWith(paragraph, PreviousBlock(paragraph))))
            {
                before = 0;
            }
            else
            {
                before = autoSpacingPoints;
            }
        }

        if (afterAuto)
        {
            after = paragraph != null &&
                    (IsCellEdge(paragraph, first: false) ||
                     SharesListWith(paragraph, NextBlock(paragraph)))
                ? 0
                : autoSpacingPoints;
        }

        return (before, after);

        static OpenXmlElement? PreviousBlock(Paragraph paragraph)
        {
            for (var sibling = paragraph.PreviousSibling(); sibling != null; sibling = sibling.PreviousSibling())
            {
                if (sibling.IsBlock())
                {
                    return sibling;
                }
            }

            return null;
        }

        static OpenXmlElement? NextBlock(Paragraph paragraph)
        {
            for (var sibling = paragraph.NextSibling(); sibling != null; sibling = sibling.NextSibling())
            {
                if (sibling.IsBlock())
                {
                    return sibling;
                }
            }

            return null;
        }

        // The first (or last) block of a table cell, whatever wraps it looked through (Unwrapped).
        static bool IsCellEdge(Paragraph paragraph, bool first)
        {
            OpenXmlElement block = paragraph;
            while (true)
            {
                var neighbour = first ? block.PreviousSibling() : block.NextSibling();
                while (neighbour != null &&
                       !neighbour.IsBlock())
                {
                    neighbour = first ? neighbour.PreviousSibling() : neighbour.NextSibling();
                }

                if (neighbour != null)
                {
                    return false;
                }

                switch (block.Parent)
                {
                    case OfficeOpenXml.Wordprocessing.TableCell:
                        return true;
                    case SdtContentBlock {Parent: SdtBlock control}:
                        block = control;
                        continue;
                    case CustomXmlBlock markup:
                        block = markup;
                        continue;
                    case AlternateContentChoice or AlternateContentFallback when block.Parent.Parent is AlternateContent alternate:
                        block = alternate;
                        continue;
                    default:
                        return false;
                }
            }
        }

        bool SharesListWith(Paragraph paragraph, OpenXmlElement? neighbour) =>
            neighbour is Paragraph other &&
            ListOf(paragraph) is { } list &&
            ListOf(other) == list;

        // The list a paragraph is an item of: its own w:numPr, or its style's. A numId of 0 takes
        // the paragraph out of any list its style puts it in.
        int? ListOf(Paragraph paragraph)
        {
            var properties = paragraph.ParagraphProperties;
            if (properties?.NumberingProperties is {NumberingId.Val.Value: var direct} numbering)
            {
                if (direct == 0)
                {
                    return null;
                }

                return NumberingIdOf(numbering);
            }

            var style = DefinedStyle(properties?.ParagraphStyleId?.Val?.Value) ?? defaultParagraphStyleId;
            if (style != null &&
                styleNumbering != null &&
                styleNumbering.TryGetValue(style, out var inherited) &&
                inherited.numId != 0)
            {
                return inherited.numId;
            }

            return null;
        }
    }

    // formatStyleId, markStyleId: the styles the paragraph's own format and its mark's look come from, where
    // they are not the one its runs take (EmbeddedFormatOf).
    ParagraphProperties ParseParagraphProperties(OoxmlParagraphProperties? props, MainDocumentPart mainPart, string? styleId = null, bool omitParagraphMark = false, Paragraph? paragraph = null, string? formatStyleId = null, string? markStyleId = null)
    {
        // A paragraph with no w:pPr resolves from its style, whether its mark is left out, the table it is
        // in and whether that is a place on the document grid, the same for every paragraph that shares
        // those (plainParagraphs).
        var onGrid = SnapsToGrid(paragraph);
        var plainKey = (styleId, formatStyleId, markStyleId, omitParagraphMark, currentTableStyleId, tableStyleRunDefaults, tableRegionAlignment, onGrid);
        if (props == null &&
            plainParagraphs.TryGetValue(plainKey, out var plain))
        {
            return plain;
        }

        // Get style defaults if available. Paragraphs without an explicit w:pStyle still
        // inherit the document's default paragraph style (the one with w:default="1",
        // typically Normal) — without this, properties like ind=0 from Normal don't
        // override the indent inherited from pPrDefault.
        ParagraphProperties? styleDefaults = null;
        var effectiveStyleId = styleId ?? defaultParagraphStyleId;
        var formatStyle = formatStyleId ?? effectiveStyleId;
        if (styleParagraphProperties != null &&
            formatStyle != null)
        {
            styleParagraphProperties.TryGetValue(formatStyle, out styleDefaults);
        }

        // Resolve the paragraph mark's run formatting (w:pPr/w:rPr over the paragraph style
        // chain) the same way a run without direct formatting resolves. Word derives an empty
        // paragraph's line height from the mark, not from the first run or a fixed default.
        // Table cells and headers/footers are excluded for now: cell empty-mark heights are
        // entangled with exact-row clipping and Word's end-of-cell mark collapse, and a footer
        // empty changes the content box of every page — both need their own rules first
        // (see page_counts.md, pass 4).
        var paragraphMark = omitParagraphMark
            ? null
            : ParseRunProperties(props?.ParagraphMarkRunProperties, mainPart, markStyleId ?? styleId);

        // Start with style defaults or document defaults (pPrDefault)
        var alignment = styleDefaults?.Alignment ?? defaultAlignment;
        var spacingBefore = styleDefaults?.SpacingBeforePoints ?? defaultSpacingBeforePoints;
        var spacingAfter = styleDefaults?.SpacingAfterPoints ?? defaultSpacingAfterPoints;
        var spacingBeforeAuto = styleDefaults?.SpacingBeforeAuto ?? false;
        var spacingAfterAuto = styleDefaults?.SpacingAfterAuto ?? false;
        // When no style applies (bare docx without styles.xml), Word falls back to its built-in
        // Normal style — see defaultLineSpacingMultiplier, which carries that value only when the
        // document declares no styles.xml or no docDefaults, and single spacing otherwise.
        var lineSpacingMultiplier = styleDefaults?.LineSpacingMultiplier
                                    ?? docDefaultLineSpacingMultiplier
                                    ?? defaultLineSpacingMultiplier;
        var lineSpacingPoints = styleDefaults?.LineSpacingPoints ?? 0;
        var lineSpacingRule = styleDefaults?.LineSpacingRule ?? LineSpacingRule.Auto;
        var firstLineIndent = styleDefaults?.FirstLineIndentPoints ?? 0;
        var leftIndent = styleDefaults?.LeftIndentPoints ?? defaultLeftIndentPoints;
        var rightIndent = styleDefaults?.RightIndentPoints ?? defaultRightIndentPoints;
        var hangingIndent = styleDefaults?.HangingIndentPoints ?? 0;
        var contextualSpacing = styleDefaults?.ContextualSpacing ?? false;
        var suppressLineNumbers = styleDefaults?.SuppressLineNumbers ?? false;

        // A direct w:numPr/w:numId="0" switches the style's numbering off, and the style's numbering
        // indent goes with it (styleIndentBound) — a paragraph's own w:ind below still overrides.
        var directNumbering = props?.GetFirstChild<NumberingProperties>();
        if (directNumbering != null &&
            (directNumbering.NumberingId?.Val?.Value ?? 0) == 0 &&
            formatStyle != null &&
            styleIndentBound.Contains(formatStyle) &&
            styleUnboundIndents.TryGetValue(formatStyle, out var unboundIndent))
        {
            (leftIndent, firstLineIndent, hangingIndent, rightIndent) = unboundIndent;
        }

        var suppressAutoHyphens = styleDefaults?.SuppressAutoHyphens ?? false;

        // A paragraph style that declares a value outranks the table style's. formatStyle, not styleId: a
        // paragraph with no explicit w:pStyle still uses the document's default paragraph style, and that
        // style's own declarations outrank the table style. business-plans/02 is the case — its Normal
        // declares w:line="336" (1.4), which Word keeps inside TableGrid tables even though the table style
        // says 240.
        var declared = formatStyle != null &&
                       paragraphStyleDeclaredSpacing.TryGetValue(formatStyle, out var ownStyle)
            ? ownStyle
            : new();

        // Table-style step of the cascade. The values above resolved the paragraph style chain
        // over the DOCUMENT defaults; inside a table, the table style's own w:pPr sits between
        // those two, so it wins wherever the style chain declared nothing. Word-verified on
        // resumes/07, whose TableGrid declares w:after="0" w:line="240": sweeping the document's
        // w:after leaves its cell rows untouched (see docs/word-features.md, Table Style
        // Paragraph Properties).
        if (TableStyleOf(formatStyleId) is { } tableStyleId &&
            tableStyleSpacing.TryGetValue(tableStyleId, out var fromTableStyle) &&
            fromTableStyle.DeclaresAnything)
        {
            if (declared.Alignment == null &&
                fromTableStyle.Alignment is { } tableAlignment)
            {
                alignment = tableAlignment;
            }

            if (declared.SpacingBeforePoints == null &&
                fromTableStyle.SpacingBeforePoints is { } tsBefore)
            {
                spacingBefore = tsBefore;
            }

            if (declared.SpacingAfterPoints == null &&
                fromTableStyle.SpacingAfterPoints is { } tsAfter)
            {
                spacingAfter = tsAfter;
            }

            if (declared.LineSpacingRule == null &&
                fromTableStyle.LineSpacingRule is { } tsRule)
            {
                lineSpacingRule = tsRule;
                lineSpacingMultiplier = fromTableStyle.LineSpacingMultiplier ?? lineSpacingMultiplier;
                lineSpacingPoints = fromTableStyle.LineSpacingPoints ?? lineSpacingPoints;
            }

            if (declared.LeftIndentPoints == null &&
                fromTableStyle.LeftIndentPoints is { } tsLeft)
            {
                leftIndent = tsLeft;
            }

            if (declared.RightIndentPoints == null &&
                fromTableStyle.RightIndentPoints is { } tsRight)
            {
                rightIndent = tsRight;
            }
        }

        // The region of the table style the cell is in stands over the style itself. Word-probed 2026-12-27
        // (_probe_tjc, _probe_tjcmore): a paragraph's own w:jc stands over them both, unless it only repeats
        // what the paragraph has without the region. Word drops such a one as it reads it, so that
        // w:jc="left" in a first row its style centres is drawn centred.
        var unregioned = alignment;
        if (declared.Alignment == null &&
            tableRegionAlignment is { } inRegion)
        {
            alignment = inRegion;
        }

        // Pagination properties - get from style defaults
        var keepLines = styleDefaults?.KeepLines ?? false;
        var keepNext = styleDefaults?.KeepNext ?? false;
        var outlineLevel = styleDefaults?.OutlineLevel;
        // Default is true per OpenXML spec
        var widowControl = styleDefaults?.WidowControl ?? true;
        var pageBreakBefore = styleDefaults?.PageBreakBefore ?? false;
        var backgroundColor = styleDefaults?.BackgroundColorHex;

        // If no inline properties, return style defaults. The mark still sizes its line by the run
        // ladder (see the paragraphMarkFontSize block below): a bare <w:p/> spacer in a table cell has no
        // resolved mark (the cell path omits it) and no run (letters/13's Posterama 11 spacers).
        if (props == null)
        {
            var bareMark = ParseRunProperties(null, mainPart, markStyleId ?? styleId);
            return plainParagraphs[plainKey] = shared.Share(new ParagraphProperties
            {
                Alignment = alignment,
                ParagraphMarkFontSizePoints = bareMark.FontSizePoints,
                ParagraphMarkFontFamily = bareMark.FontFamily,
                ParagraphMarkShadow = bareMark.Shadow,
                SpacingBeforePoints = spacingBefore,
                AddsSpacingBefore = usesFixedAutoSpacing,
                SpacingAfterPoints = spacingAfter,
                LineSpacingMultiplier = lineSpacingMultiplier,
                LineSpacingPoints = lineSpacingPoints,
                LineSpacingRule = lineSpacingRule,
                FirstLineIndentPoints = firstLineIndent,
                LeftIndentPoints = leftIndent,
                RightIndentPoints = rightIndent,
                HangingIndentPoints = hangingIndent,
                ContextualSpacing = contextualSpacing,
                SuppressLineNumbers = suppressLineNumbers,
                SuppressAutoHyphens = suppressAutoHyphens,
                AutoHyphenation = AutoHyphenationFor(suppressAutoHyphens),
                KeepLines = keepLines,
                KeepNext = keepNext,
                OutlineLevel = outlineLevel,
                WidowControl = widowControl,
                PageBreakBefore = pageBreakBefore,
                ParagraphMarkRunProperties = paragraphMark,
                BackgroundColorHex = backgroundColor,
                StyleId = styleId,
                ResolvedStyleId = NamedStyleOf(effectiveStyleId),
                InDefaultStyle = effectiveStyleId == defaultParagraphStyleId,
                Borders = styleDefaults?.Borders,
                BorderTopSpacePoints = styleDefaults?.BorderTopSpacePoints ?? 0,
                BorderBottomSpacePoints = styleDefaults?.BorderBottomSpacePoints ?? 0,
                BorderLeftSpacePoints = styleDefaults?.BorderLeftSpacePoints ?? 0,
                BorderRightSpacePoints = styleDefaults?.BorderRightSpacePoints ?? 0,
                BorderBetween = styleDefaults?.BorderBetween ?? BorderEdge.None,
                BorderBetweenSpacePoints = styleDefaults?.BorderBetweenSpacePoints ?? 0,
                TabStops = styleDefaults?.TabStops ?? [],
                DefaultTabStopPoints = defaultTabStopPoints,
                MirrorIndents = styleDefaults?.MirrorIndents ?? false,
                SnapToGrid = styleDefaults?.SnapToGrid ?? true,
                EastAsianLayout = styleDefaults?.EastAsianLayout ?? defaultEastAsianLayout,
                FontAlignment = styleDefaults?.FontAlignment ?? FontAlignment.Baseline,
                GridLinePitchPoints = onGrid && styleDefaults?.SnapToGrid != false ? documentGridPitchPoints : 0
            });
        }

        // Override with inline properties, read in one pass over the children; ??= keeps
        // GetFirstChild's first-in-document-order semantics on duplicates.
        Justification? justification = null;
        SpacingBetweenLines? spacing = null;
        Indentation? indentation = null;
        SuppressLineNumbers? suppressLineNumbersElement = null;
        SuppressAutoHyphens? suppressAutoHyphensElement = null;
        ContextualSpacing? contextualSpacingElement = null;
        KeepLines? keepLinesElement = null;
        KeepNext? keepNextElement = null;
        OutlineLevel? outlineLevelElement = null;
        WidowControl? widowControlEl = null;
        PageBreakBefore? pageBreakBeforeElement = null;
        MirrorIndents? mirrorIndentsElement = null;
        Shading? shadingElement = null;
        ParagraphBorders? pBdr = null;
        BiDi? bidi = null;
        FrameProperties? framePr = null;

        foreach (var child in props.ChildElements)
        {
            switch (child)
            {
                case Justification element:
                    justification ??= element;
                    break;
                case SpacingBetweenLines element:
                    spacing ??= element;
                    break;
                case Indentation element:
                    indentation ??= element;
                    break;
                case SuppressLineNumbers element:
                    suppressLineNumbersElement ??= element;
                    break;
                case SuppressAutoHyphens element:
                    suppressAutoHyphensElement ??= element;
                    break;
                case ContextualSpacing element:
                    contextualSpacingElement ??= element;
                    break;
                case KeepLines element:
                    keepLinesElement ??= element;
                    break;
                case KeepNext element:
                    keepNextElement ??= element;
                    break;
                case OutlineLevel element:
                    outlineLevelElement ??= element;
                    break;
                case WidowControl element:
                    widowControlEl ??= element;
                    break;
                case PageBreakBefore element:
                    pageBreakBeforeElement ??= element;
                    break;
                case MirrorIndents element:
                    mirrorIndentsElement ??= element;
                    break;
                case Shading element:
                    shadingElement ??= element;
                    break;
                case ParagraphBorders element:
                    pBdr ??= element;
                    break;
                case BiDi element:
                    bidi ??= element;
                    break;
                case FrameProperties element:
                    framePr ??= element;
                    break;
            }
        }

        if (AlignmentOf(justification) is { } own &&
            own != unregioned)
        {
            alignment = own;
        }

        if (spacing != null)
        {
            spacingBefore = spacing.Before.TwipsToPoints() ?? spacingBefore;
            spacingBefore = LineUnitsToPoints(spacing.BeforeLines) ?? spacingBefore;

            spacingAfter = spacing.After.TwipsToPoints() ?? spacingAfter;
            spacingAfter = LineUnitsToPoints(spacing.AfterLines) ?? spacingAfter;
            spacingBeforeAuto = spacing.BeforeAutoSpacing?.Value ?? spacingBeforeAuto;
            spacingAfterAuto = spacing.AfterAutoSpacing?.Value ?? spacingAfterAuto;

            if (DeclaredLineSpacing(spacing) is var (multiple, points, rule))
            {
                lineSpacingMultiplier = multiple ?? lineSpacingMultiplier;
                lineSpacingPoints = points ?? lineSpacingPoints;
                lineSpacingRule = rule;
            }
        }

        if (indentation != null)
        {
            (firstLineIndent, hangingIndent) = FirstLineOf(indentation, firstLineIndent, hangingIndent);

            leftIndent = indentation.LeftPoints() ?? leftIndent;

            rightIndent = indentation.RightPoints() ?? rightIndent;
        }

        // On/off toggles over the style value, as the three below are.
        if (suppressLineNumbersElement != null)
        {
            suppressLineNumbers = suppressLineNumbersElement.Val?.Value ?? true;
        }

        if (suppressAutoHyphensElement != null)
        {
            suppressAutoHyphens = suppressAutoHyphensElement.Val?.Value ?? true;
        }

        // Contextual spacing collapses space between paragraphs with matching styles. These are on/off
        // toggles over the style value: bare presence turns them on, w:val="0"/"false" turns them off.
        if (contextualSpacingElement != null)
        {
            contextualSpacing = contextualSpacingElement.Val?.Value ?? true;
        }

        if (keepLinesElement != null)
        {
            keepLines = keepLinesElement.Val?.Value ?? true;
        }

        if (outlineLevelElement != null)
        {
            outlineLevel = outlineLevelElement.Val?.Value;
        }

        if (keepNextElement != null)
        {
            keepNext = keepNextElement.Val?.Value ?? true;
        }

        // w:widowControl present without a w:val is on; w:val="0"/"false" turns it off.
        if (widowControlEl != null)
        {
            var valAttribute = widowControlEl.Val;
            if (valAttribute is {HasValue: true})
            {
                widowControl = valAttribute.Value;
            }
            else
            {
                widowControl = true;
            }
        }

        // Inline w:pageBreakBefore is an on/off toggle over the style value: bare presence turns it
        // on, w:val="0" turns a style-inherited break OFF (Word-probed, _probe_bp10_pbboff).
        if (pageBreakBeforeElement != null)
        {
            pageBreakBefore = pageBreakBeforeElement.Val?.Value ?? true;
        }

        var mirrorIndents = styleDefaults?.MirrorIndents ?? false;
        if (mirrorIndentsElement != null)
        {
            mirrorIndents = mirrorIndentsElement.Val?.Value ?? true;
        }

        var snapToGrid = props.GetFirstChild<SnapToGrid>() is { } snapElement ? snapElement.IsOn() : styleDefaults?.SnapToGrid ?? true;
        var fontAlignment = FontAlignmentOf(props.GetFirstChild<OfficeOpenXml.Wordprocessing.TextAlignment>()) ?? styleDefaults?.FontAlignment ?? FontAlignment.Baseline;

        // A mirror paragraph keeps its declared indents in the model. Which side each indent lands
        // on is a PAGE-PARITY question the Fragmenter answers at placement (Word-measured,
        // _probe_mirror2 sweeping hanging/firstLine on both parities): even pages render as
        // declared; odd pages mirror the box.

        if (shadingElement != null)
        {
            var inlineBgColor = ResolveThemeFill(shadingElement);

            if (inlineBgColor == null &&
                shadingElement.Fill?.HasValue == true &&
                shadingElement.Fill.Value != "auto" &&
                shadingElement.Fill.Value != "none")
            {
                inlineBgColor = shadingElement.Fill.Value;
            }

            if (inlineBgColor != null)
            {
                backgroundColor = inlineBgColor;
            }
        }

        var borders = styleDefaults?.Borders;
        var borderTopSpace = styleDefaults?.BorderTopSpacePoints ?? 0;
        var borderBottomSpace = styleDefaults?.BorderBottomSpacePoints ?? 0;
        var borderLeftSpace = styleDefaults?.BorderLeftSpacePoints ?? 0;
        var borderRightSpace = styleDefaults?.BorderRightSpacePoints ?? 0;
        var borderBetween = styleDefaults?.BorderBetween ?? BorderEdge.None;
        var borderBetweenSpace = styleDefaults?.BorderBetweenSpacePoints ?? 0;
        if (pBdr != null)
        {
            var topBorder = pBdr.GetFirstChild<TopBorder>();
            var rightBorder = pBdr.GetFirstChild<RightBorder>();
            var bottomBorder = pBdr.GetFirstChild<BottomBorder>();
            var leftBorder = pBdr.GetFirstChild<LeftBorder>();
            var betweenBorder = pBdr.GetFirstChild<BetweenBorder>();
            borders = new()
            {
                Top = ParseBorderEdge(topBorder),
                Right = ParseBorderEdge(rightBorder),
                Bottom = ParseBorderEdge(bottomBorder),
                Left = ParseBorderEdge(leftBorder)
            };
            borderTopSpace = ParseBorderSpace(topBorder);
            borderRightSpace = ParseBorderSpace(rightBorder);
            borderBottomSpace = ParseBorderSpace(bottomBorder);
            borderLeftSpace = ParseBorderSpace(leftBorder);
            borderBetween = ParseBorderEdge(betweenBorder);
            borderBetweenSpace = ParseBorderSpace(betweenBorder);
        }

        // The paragraph mark's size and face, which an empty paragraph's line is measured by (inside a
        // cell, the whole line height: the cell path omits ParagraphMarkRunProperties). Its own w:sz /
        // w:rFonts, else the ladder a run with no rPr climbs (ParseRunProperties): document defaults, a
        // styled table's rung, the paragraph style chain, and the defaults for an undefined style id.
        // business-plans/15's cost table (Univers marks with no w:sz, 9pt by the chain), business-plans/13
        // (marks whose w:rFonts names no w:ascii) and COMPASS's stocktake summary (an undefined TBLText
        // style, 9pt from the table style; Word's layout over COM, 2026-09-30) are the cases.
        //
        // The mark's own w:rStyle is a rung of that ladder too, above the paragraph style.
        // newsletters/04 ends its byline with an empty paragraph whose mark names the 12pt "Brown
        // Author Name" character style and nothing else. Word stands that line as a 12pt line: its
        // XPS (2026-12-16) put its baseline the 13.2pt ascent of 12pt Euphemia below the line top, and
        // the next line 15.6pt below the byline. Morph had measured the mark at the chain's 11pt.
        double? paragraphMarkFontSize;
        string? paragraphMarkFontFamily;
        var paragraphMarkRunProps = props.ParagraphMarkRunProperties;
        var markStyle = paragraphMarkRunProps?.GetFirstChild<RunStyle>();
        var markLadder = ParseRunProperties(
            markStyle == null
                ? null
                : new OfficeOpenXml.Wordprocessing.RunProperties(markStyle.CloneNode(true)),
            mainPart,
            markStyleId ?? styleId);
        if (paragraphMarkRunProps != null)
        {
            var fontSize = paragraphMarkRunProps.GetFirstChild<FontSize>();
            paragraphMarkFontSize = OoxmlUnits.FontSizeHalfPointsToPoints(fontSize?.Val?.Value) ?? markLadder.FontSizePoints;

            var markFonts = paragraphMarkRunProps.GetFirstChild<RunFonts>();
            paragraphMarkFontFamily = ResolveRunFontFamily(markFonts) ?? markLadder.FontFamily;
        }
        else
        {
            // A mark with no rPr at all — the bare <w:p/> spacer — still sizes its line by the ladder
            // (letters/13's empty paragraphs under a Posterama 11 docDefaults, a 14.63pt pitch).
            paragraphMarkFontSize = markLadder.FontSizePoints;
            paragraphMarkFontFamily = markLadder.FontFamily;
        }

        // RTL paragraph (w:bidi)
        var paraRtl = false;
        if (bidi != null)
        {
            paraRtl = bidi.IsOn();
        }

        // Parse drop cap (w:framePr/w:dropCap, w:framePr/w:lines).
        // The OOXML SDK exposes DropCap as a typed EnumValue, but reading via the raw attribute
        // is more reliable across SDK versions.
        var dropCap = DropCapPosition.None;
        var dropCapLines = 0;
        var dropCapSpace = 0.0;
        if (framePr != null)
        {
            var attributes = framePr.GetAttributes();
            var dropCapAttribute = attributes.AttributeValue("dropCap");

            // Word only honours a drop cap whose framePr also anchors the frame — its own
            // authoring always writes w:wrap/w:hAnchor/w:vAnchor beside w:dropCap. A bare
            // dropCap+lines (feature_capture/01) renders as a plain normal-size line in Word's
            // reference.
            var frameAnchored = attributes.AttributeValue("wrap") != null ||
                                attributes.AttributeValue("hAnchor") != null ||
                                attributes.AttributeValue("vAnchor") != null;
            if (frameAnchored &&
                string.Equals(dropCapAttribute, "drop", StringComparison.OrdinalIgnoreCase))
            {
                dropCap = DropCapPosition.Drop;
            }
            else if (frameAnchored &&
                     string.Equals(dropCapAttribute, "margin", StringComparison.OrdinalIgnoreCase))
            {
                dropCap = DropCapPosition.Margin;
            }

            if (int.TryParse(attributes.AttributeValue("lines"), out var parsedLines))
            {
                dropCapLines = parsedLines;
            }

            if (dropCap != DropCapPosition.None &&
                OoxmlUnits.TwipsToPoints(attributes.AttributeValue("hSpace")) is > 0 and var hSpace)
            {
                dropCapSpace = hSpace;
            }
        }

        var frame = ParseParagraphFrame(framePr, styleDefaults?.Frame);
        if (dropCap != DropCapPosition.None ||
            frame is not {IsFrame: true})
        {
            frame = null;
        }

        if (spacingBeforeAuto || spacingAfterAuto)
        {
            (spacingBefore, spacingAfter) = ResolveAutoSpacing(paragraph, spacingBefore, spacingAfter, spacingBeforeAuto, spacingAfterAuto);
        }

        return new()
        {
            Alignment = alignment,
            SpacingBeforePoints = spacingBefore,
            AddsSpacingBefore = usesFixedAutoSpacing,
            SpacingAfterPoints = spacingAfter,
            SpacingBeforeAuto = spacingBeforeAuto,
            SpacingAfterAuto = spacingAfterAuto,
            LineSpacingMultiplier = lineSpacingMultiplier,
            LineSpacingPoints = lineSpacingPoints,
            LineSpacingRule = lineSpacingRule,
            FirstLineIndentPoints = firstLineIndent,
            LeftIndentPoints = leftIndent,
            RightIndentPoints = rightIndent,
            HangingIndentPoints = hangingIndent,
            SuppressLineNumbers = suppressLineNumbers,
            SuppressAutoHyphens = suppressAutoHyphens,
            AutoHyphenation = AutoHyphenationFor(suppressAutoHyphens),
            ContextualSpacing = contextualSpacing,
            KeepLines = keepLines,
            KeepNext = keepNext,
            OutlineLevel = outlineLevel,
            WidowControl = widowControl,
            PageBreakBefore = pageBreakBefore,
            ParagraphMarkFontSizePoints = paragraphMarkFontSize,
            ParagraphMarkFontFamily = paragraphMarkFontFamily,
            ParagraphMarkShadow = markLadder.Shadow,
            ParagraphMarkRunProperties = paragraphMark,
            BackgroundColorHex = backgroundColor,
            StyleId = styleId,
            ResolvedStyleId = NamedStyleOf(effectiveStyleId),
            InDefaultStyle = effectiveStyleId == defaultParagraphStyleId,
            Borders = borders,
            BorderTopSpacePoints = borderTopSpace,
            BorderBottomSpacePoints = borderBottomSpace,
            BorderLeftSpacePoints = borderLeftSpace,
            BorderRightSpacePoints = borderRightSpace,
            BorderBetween = borderBetween,
            BorderBetweenSpacePoints = borderBetweenSpace,
            TabStops = ParseTabs(props, styleDefaults?.TabStops ?? []),
            DefaultTabStopPoints = defaultTabStopPoints,
            DropCap = dropCap,
            DropCapLines = dropCapLines,
            DropCapSpacePoints = dropCapSpace,
            Frame = frame,
            IsRightToLeft = paraRtl,
            MirrorIndents = mirrorIndents,
            SnapToGrid = snapToGrid,
            EastAsianLayout = EastAsianLayoutOf(props, styleDefaults?.EastAsianLayout ?? defaultEastAsianLayout),
            FontAlignment = fontAlignment,
            GridLinePitchPoints = onGrid && snapToGrid ? documentGridPitchPoints : 0
        };
    }

    // What these properties switch off or on of the line rules for East Asian text, over what they inherit
    static EastAsianLayout EastAsianLayoutOf(OpenXmlElement properties, EastAsianLayout inherited)
    {
        var layout = inherited;
        Read(properties.GetFirstChild<Kinsoku>(), EastAsianLayout.MarksAnywhere);
        Read(properties.GetFirstChild<WordWrap>(), EastAsianLayout.BreaksWords);
        Read(properties.GetFirstChild<AutoSpaceDE>(), EastAsianLayout.NoLetterGap);
        Read(properties.GetFirstChild<AutoSpaceDN>(), EastAsianLayout.NoDigitGap);
        return layout;

        void Read(OnOffType? element, EastAsianLayout off)
        {
            if (element == null)
            {
                return;
            }

            layout = element.IsOn() ? layout & ~off : layout | off;
        }
    }

    // Whether a paragraph in this place snaps to the document grid. Word-probed (_probe_grid_table /
    // _probe_grid_table_adjust, 2026-10-21, 36pt grid): body paragraphs do, a header's do not, and a
    // table cell's do only under w:adjustLineHeightInTable.
    bool SnapsToGrid(OpenXmlElement? block)
    {
        if (documentGridPitchPoints <= 0 ||
            block == null)
        {
            return false;
        }

        foreach (var ancestor in block.Ancestors())
        {
            switch (ancestor)
            {
                case Header:
                case Footer:
                case OfficeOpenXml.Wordprocessing.Footnote:
                case OfficeOpenXml.Wordprocessing.Endnote:
                    return false;
                case OfficeOpenXml.Wordprocessing.TableCell when !adjustLineHeightInTable:
                    return false;
            }
        }

        return true;
    }

    /// <summary>
    /// What a <c>w:framePr</c> says of a text frame, over what the style's says (<paramref name="under"/>),
    /// attribute by attribute; an offset and an alignment along one axis are one attribute, and so are a
    /// height and its rule. Word-probed 2026-12-25: a paragraph saying only <c>w:x</c> of a frame its style
    /// gives a width, a wrap and an alignment to stood at that offset in that width.
    /// </summary>
    static ParagraphFrame? ParseParagraphFrame(FrameProperties? framePr, ParagraphFrame? under)
    {
        if (framePr == null)
        {
            return under;
        }

        var attributes = framePr.GetAttributes();
        var frame = under ?? new();

        // On one element an offset wins over an alignment, one of nothing too (w:x="0" w:xAlign="right"
        // stands at the left).
        if (Points("x") is { } x)
        {
            frame = frame with
            {
                XPoints = x,
                HorizontalAlignment = x == 0 ? FrameHorizontalAlignment.Left : FrameHorizontalAlignment.None
            };
        }
        else if (attributes.AttributeValue("xAlign") switch
                 {
                     "left" => FrameHorizontalAlignment.Left,
                     "center" => FrameHorizontalAlignment.Center,
                     "right" => FrameHorizontalAlignment.Right,
                     "inside" => FrameHorizontalAlignment.Inside,
                     "outside" => FrameHorizontalAlignment.Outside,
                     _ => FrameHorizontalAlignment.None
                 } is not FrameHorizontalAlignment.None and var across)
        {
            frame = frame with
            {
                XPoints = 0,
                HorizontalAlignment = across
            };
        }

        if (Points("y") is { } y)
        {
            frame = frame with
            {
                YPoints = y,
                VerticalAlignment = y == 0 ? FrameVerticalAlignment.Inline : FrameVerticalAlignment.None
            };
        }
        else if (attributes.AttributeValue("yAlign") switch
                 {
                     "top" => FrameVerticalAlignment.Top,
                     "center" => FrameVerticalAlignment.Center,
                     "bottom" => FrameVerticalAlignment.Bottom,
                     "inline" => FrameVerticalAlignment.Inline,
                     "inside" => FrameVerticalAlignment.Inside,
                     "outside" => FrameVerticalAlignment.Outside,
                     _ => FrameVerticalAlignment.None
                 } is not FrameVerticalAlignment.None and var down)
        {
            frame = frame with
            {
                YPoints = 0,
                VerticalAlignment = down
            };
        }

        if (Points("w") is { } width)
        {
            frame = frame with
            {
                WidthPoints = width > 0 ? width : null
            };
        }

        if (Points("h") is { } height)
        {
            frame = frame with
            {
                HeightPoints = height > 0 ? height : null,
                HeightRule = FrameHeightRule.AtLeast
            };
        }

        return frame with
        {
            HorizontalAnchor = attributes.AttributeValue("hAnchor") switch
            {
                "page" => HorizontalAnchor.Page,
                "margin" => HorizontalAnchor.Margin,
                "text" => HorizontalAnchor.Column,
                _ => frame.HorizontalAnchor
            },
            VerticalAnchor = attributes.AttributeValue("vAnchor") switch
            {
                "page" => VerticalAnchor.Page,
                "text" => VerticalAnchor.Paragraph,
                "margin" => VerticalAnchor.Margin,
                _ => frame.VerticalAnchor
            },
            HeightRule = attributes.AttributeValue("hRule") switch
            {
                "exact" => FrameHeightRule.Exact,
                "atLeast" => FrameHeightRule.AtLeast,
                "auto" => FrameHeightRule.Auto,
                _ => frame.HeightRule
            },
            Wrap = attributes.AttributeValue("wrap") switch
            {
                "auto" => FrameWrap.Auto,
                "around" => FrameWrap.Around,
                "notBeside" => FrameWrap.NotBeside,
                "none" => FrameWrap.None,
                "tight" => FrameWrap.Tight,
                "through" => FrameWrap.Through,
                _ => frame.Wrap
            },
            HorizontalSpacePoints = Points("hSpace") is { } beside ? Math.Max(0, beside) : frame.HorizontalSpacePoints,
            VerticalSpacePoints = Points("vSpace") is { } above ? Math.Max(0, above) : frame.VerticalSpacePoints
        };

        double? Points(string name) =>
            OoxmlUnits.TwipsToPoints(attributes.AttributeValue(name)) is { } points
                ? Math.Clamp(points, -ParagraphFrame.FurthestPoints, ParagraphFrame.FurthestPoints)
                : null;
    }
}
