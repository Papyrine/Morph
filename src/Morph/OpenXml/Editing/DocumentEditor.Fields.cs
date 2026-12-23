using OoxmlParagraphProperties = DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties;
using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;
using OoxmlRunProperties = DocumentFormat.OpenXml.Wordprocessing.RunProperties;
using OoxmlFieldCode = DocumentFormat.OpenXml.Wordprocessing.FieldCode;
using OoxmlTabStop = DocumentFormat.OpenXml.Wordprocessing.TabStop;

// Fields put in at the caret — the page's number, the number of pages, the date — and a table of
// contents. Word-probed 2026-10-23 (Word 365 over COM, a blank document with two headings):
//
//   - Insert > Page Number > Current Position > Plain Number is a complex field
//     (begin, " PAGE   \* MERGEFORMAT ", separate, a run holding "1" in w:noProof, end), each part a
//     run of its own. Number of pages is the same field with NUMPAGES.
//   - Insert > Date and Time with Update automatically is " DATE \@ "d MMMM yyyy" " (the chosen
//     format), its result the date as that format writes it, in w:noProof. Unticked, it is plain text.
//   - References > Table of Contents > Automatic Table 1 is a block content control
//     (w:docPartObj, gallery "Table of Contents", w:docPartUnique) holding a "Contents" paragraph in
//     TOC Heading, then one paragraph per heading in TOC 1, 2, 3 by its outline level, each with a
//     right tab, dot leader, at the text's width less 10 twips (9016 on A4 with inch margins). The
//     field " TOC \o "1-3" \h \z \u " begins in the first entry's paragraph and ends in a paragraph
//     of its own after the last, whose run is bold. Each entry is a w:hyperlink to a bookmark,
//     history on: the heading's text in the Hyperlink style, a tab, and
//     " PAGEREF _Toc243668740 \h " with the page's number as its result — every run in w:noProof,
//     those after the text w:webHidden too. Each heading is wrapped in its bookmark,
//     "_Toc" and nine digits, the start before its first run and the end after its last.
//
// What page a heading is on is the layout's to say, which the editor knows and this does not: the
// table is written with every page as 1, and SetContentsPages fills them in afterwards.
static partial class DocumentEditor
{
    const string contentsGallery = "Table of Contents";
    const string contentsInstruction = " TOC \\o \"1-3\" \\h \\z \\u ";

    // Word's own text where there is nothing to list, a bold run (probed 2026-12-24).
    const string noEntries = "No table of contents entries found.";
    const string noFigures = "No table of figures entries found.";

    /// <summary>
    /// Puts the number of the page — or, <paramref name="total"/>, the number of pages — at a place, as
    /// a field. The place returned is after it.
    /// </summary>
    public static EditResult InsertPageNumber(byte[] docx, int paragraph, int offset, bool total, EditOptions options) =>
        Edit(docx, options, _ => _.Field(paragraph, offset, total ? " NUMPAGES   \\* MERGEFORMAT " : " PAGE   \\* MERGEFORMAT ", "1"));

    /// <summary>
    /// Puts a date at a place, written in a format of Word's Date and Time dialog (<c>d MMMM yyyy</c>):
    /// as a DATE field when it is to <paramref name="update"/>, otherwise as text. The place returned
    /// is after it. The names of days and months are <paramref name="culture"/>'s, the invariant
    /// culture's by default; a <c>/</c> or <c>:</c> in the format is written as itself, as Word's
    /// <c>\@</c> switch writes it, whatever the culture's separators.
    /// </summary>
    public static EditResult InsertDate(byte[] docx, int paragraph, int offset, string format, DateTime date, bool update, EditOptions options, CultureInfo? culture = null)
    {
        var text = date.ToString(Literal(format), culture ?? CultureInfo.InvariantCulture);
        if (update)
        {
            return Edit(docx, options, _ => _.Field(paragraph, offset, $" DATE \\@ \"{format}\" ", text));
        }

        return Edit(docx, options, _ => _.Text(paragraph, offset, text));
    }

    // A format of Word's as .NET's custom format spells it: the separators .NET takes from the culture
    // escaped, outside the quoted text where they are already themselves.
    [return: DateTimeFormat]
    internal static string Literal(string format)
    {
        var builder = new StringBuilder(format.Length);
        var quoted = false;
        foreach (var character in format)
        {
            if (character == '\'')
            {
                quoted = !quoted;
            }
            else if (!quoted &&
                     character is '/' or ':')
            {
                builder.Append('\\');
            }

            builder.Append(character);
        }

        return builder.ToString();
    }

    /// <summary>
    /// Puts the time at a place as a TIME field, as Word's Alt+Shift+T does: <c>h:mm am/pm</c>, shown
    /// as <c>2:37 PM</c> (WordProbe E-100). The place returned is after it.
    /// </summary>
    public static EditResult InsertTime(byte[] docx, int paragraph, int offset, DateTime time, EditOptions options) =>
        Edit(docx, options, _ => _.Field(paragraph, offset, " TIME \\@ \"h:mm am/pm\" ", time.ToString("h:mm tt", CultureInfo.InvariantCulture)));

    /// <summary>
    /// Puts Word's Automatic Table 1 at a place: the paragraph is divided there and the table stands
    /// between the halves, listing the body's headings of levels 1 to 3. The place returned is the
    /// paragraph after it.
    /// </summary>
    public static EditResult InsertContents(byte[] docx, int paragraph, int offset, EditOptions options) =>
        Edit(docx, options, _ => _.Contents(paragraph, offset));

    /// <summary>
    /// Lists anew what every table of contents in the body lists, as Word's Update Table (Update entire
    /// table) does: headings, styles and outline levels, or a table of figures' captions, as the field's
    /// instruction asks (<see cref="ContentsInstruction"/>). A table that asks for what is not done here
    /// is left as it is. What was typed into a table is lost with the rest, and its pages are 1 until
    /// <see cref="SetContentsPages"/> says otherwise.
    /// </summary>
    public static byte[] UpdateContents(byte[] docx, EditOptions options) =>
        Edit(
            docx,
            options,
            edit =>
            {
                edit.UpdateContents();
                return null;
            }).Document;

    /// <summary>
    /// Writes the page each table of contents entry's heading is on into the entry:
    /// <paramref name="pageOf"/> takes a paragraph's ordinal and gives its page's number, or null for
    /// one on no page. Untracked: Word does not track a field's result changing.
    /// </summary>
    public static byte[] SetContentsPages(byte[] docx, Func<int, int?> pageOf) =>
        Edit(
            docx,
            new("", DateTimeOffset.UnixEpoch, Track: false),
            edit =>
            {
                edit.ContentsPages(pageOf);
                return null;
            }).Document;

    /// <summary>Whether the body has a table of contents to update.</summary>
    public static bool HasContents(byte[] docx)
    {
        using var stream = new MemoryStream(docx, false);
        using var document = WordprocessingDocument.Open(stream, false);
        return document.MainDocumentPart?.Document?.Body is { } body &&
               body.Descendants<OoxmlFieldCode>().Any(IsContents);
    }

    /// <summary>Whether a paragraph holds a table of contents' field code: where one begins.</summary>
    public static bool HasContents(Paragraph paragraph) =>
        paragraph.Descendants<OoxmlFieldCode>().Any(IsContents);

    static bool IsContents(OoxmlFieldCode code) =>
        code.Text.AsSpan().TrimStart().StartsWith("TOC ", StringComparison.Ordinal);

    sealed partial class Editing
    {
        // A field at a place, its result what it shows until the layout works it out.
        public (Paragraph Paragraph, int Offset) Field(int ordinal, int offset, string instruction, string result)
        {
            var paragraph = Find(ordinal);
            Put(paragraph, offset, FieldRuns(instruction, result));
            return (paragraph, offset + 1);
        }

        // Text at a place, as a run of its own.
        public (Paragraph Paragraph, int Offset) Text(int ordinal, int offset, string text)
        {
            var paragraph = Find(ordinal);
            Put(paragraph, offset, [
                new(new Text(text)
                {
                    Space = SpaceProcessingModeValues.Preserve
                })
            ]);
            return (paragraph, offset + text.Length);
        }

        // Runs at a place, outside any link: tracked, as one insertion.
        void Put(Paragraph paragraph, int offset, IReadOnlyList<OoxmlRun> runs)
        {
            var point = At(paragraph, offset);
            while (point.Parent is Hyperlink)
            {
                point = Divide(point);
            }

            if (!options.Track)
            {
                foreach (var run in runs)
                {
                    point.Insert(run);
                }

                return;
            }

            if (point.Parent is InsertedRun or MoveToRun)
            {
                if (IsOwn(point.Parent))
                {
                    foreach (var run in runs)
                    {
                        point.Insert(run);
                    }

                    return;
                }

                point = Divide(point);
            }

            var insertion = Stamp(new InsertedRun());
            insertion.Append(runs);
            point.Insert(insertion);
        }

        static List<OoxmlRun> FieldRuns(string instruction, string result) =>
        [
            new(new FieldChar
            {
                FieldCharType = FieldCharValues.Begin
            }),
            new(new OoxmlFieldCode(instruction)
            {
                Space = SpaceProcessingModeValues.Preserve
            }),
            new(new FieldChar
            {
                FieldCharType = FieldCharValues.Separate
            }),
            new(new OoxmlRunProperties(new NoProof()), new Text(result)
            {
                Space = SpaceProcessingModeValues.Preserve
            }),
            new(new FieldChar
            {
                FieldCharType = FieldCharValues.End
            })
        ];

        // Tables of contents

        public (Paragraph Paragraph, int Offset) Contents(int ordinal, int offset)
        {
            var paragraph = Find(ordinal);
            if (!ReferenceEquals(PartOf(paragraph), main))
            {
                throw new InvalidOperationException("A table of contents goes in the body of the document.");
            }

            if (offset > 0)
            {
                Split(At(paragraph, offset));
            }

            Define("TOCHeading");
            var heading = new Paragraph(
                new OoxmlParagraphProperties(new ParagraphStyleId
                {
                    Val = "TOCHeading"
                }),
                new OoxmlRun(new Text("Contents")));
            var ids = Stories()
                .SelectMany(_ => _.Descendants<SdtId>())
                .Select(_ => _.Val?.Value ?? 0)
                .DefaultIfEmpty(0)
                .Max();
            var block = new SdtBlock(
                new SdtProperties(
                    new SdtId
                    {
                        Val = ids + 1
                    },
                    new SdtContentDocPartObject(new DocPartGallery
                    {
                        Val = contentsGallery
                    }, new DocPartUnique())),
                new SdtContentBlock(heading));
            paragraph.InsertBeforeSelf(block);

            var content = block.SdtContentBlock!;
            var instruction = ContentsInstruction.Read(contentsInstruction)!;
            var entries = Entries(instruction, TabStop(paragraph));
            if (entries.Count == 0)
            {
                content.AppendChild(new Paragraph([.. FieldStart(contentsInstruction), Nothing(instruction), FieldEnd()]));
            }
            else
            {
                content.Append(entries);
                AtStart(entries[0], FieldStart(contentsInstruction));
                content.AppendChild(new Paragraph(FieldEnd()));
            }

            Track(content);
            return (paragraph, 0);
        }

        public void UpdateContents()
        {
            foreach (var code in ContentsCodes())
            {
                // What the instruction asks for and there is no answering is left as Word last wrote it, and
                // so is a table of a bookmark the document has not got, which Word replaces with an error. A
                // table in the old entries of another went with them.
                if (!code.Ancestors<Body>().Any() ||
                    SpanOf(code) is not { } field ||
                    Instruction(field) is not { } text ||
                    ContentsInstruction.Read(text) is not { } instruction ||
                    (instruction.Bookmark is { } bookmark &&
                     Marked(bookmark) == null))
                {
                    continue;
                }

                Fill(field, instruction, Entries(instruction, TabStop(field.Paragraphs[0])));
            }
        }

        // The codes that begin the body's tables of contents.
        List<OoxmlFieldCode> ContentsCodes() =>
            main.Document!.Body!.Descendants<OoxmlFieldCode>().Where(IsContents).ToList();

        // Gives a table's field its entries for a result. Only the result is the field's: what stands ahead
        // of the field in its first paragraph and after it in its last stays, and so do the marks and the
        // code. As Word writes it (probed 2026-12-24, "before " and " after" round a table's field), the
        // first entry's paragraph is the one the field begins in unless there is text ahead of it, and the
        // field's end stands in the paragraph it was in, which keeps its own properties. A heading right
        // behind the end is there in documents of Word's own.
        //
        // Tracked, the old entries are struck and the new ones inserted, the field itself left out of it
        // (probed the same day), so rejecting puts the old table back.
        void Fill(FieldSpan field, ContentsInstruction instruction, List<Paragraph> entries)
        {
            if (field.Separate is not { } separate)
            {
                separate = new()
                {
                    FieldCharType = FieldCharValues.Separate
                };
                AtMark(field.End, behind: false).Insert(new OoxmlRun(separate));
            }

            var first = field.Paragraphs[0];
            var last = field.Paragraphs[^1];
            var result = AtMark(separate, behind: true);
            if (entries.Count == 0)
            {
                var none = Nothing(instruction);
                if (options.Track)
                {
                    result.Insert(Stamp(new InsertedRun(none)));
                }
                else
                {
                    result.Insert(none);
                }
            }
            else
            {
                foreach (var entry in entries)
                {
                    Track(entry);
                }

                var ahead = AtMark(field.Begin, behind: false);
                if (Inside(first)
                    .TakeWhile(_ => !ReferenceEquals(_, ahead.Before))
                    .SelectMany(_ => _.Descendants<OoxmlRun>().Prepend(_ as OoxmlRun))
                    .Any(_ => _?.ChildElements.Any(child => child is not (OoxmlRunProperties or LastRenderedPageBreak)) == true))
                {
                    Split(result);
                }
                else
                {
                    AtStart(entries[0], Inside(first).TakeWhile(_ => !ReferenceEquals(_, result.Before)).ToList());
                }

                foreach (var entry in entries)
                {
                    first.InsertBeforeSelf(entry);
                }
            }

            // The old result is what is left of it, from the first paragraph's place for it to the end.
            var end = AtMark(field.End, behind: false).Before;
            var old = Inside(first).SkipWhile(_ => !ReferenceEquals(_, result.Before)).ToList();
            foreach (var paragraph in field.Paragraphs.Skip(1))
            {
                old.AddRange(Inside(paragraph));
            }

            old = old.TakeWhile(_ => !ReferenceEquals(_, end)).ToList();
            if (options.Track)
            {
                foreach (var run in old.SelectMany(_ => _ is OoxmlRun single ? [single] : _.Descendants<OoxmlRun>()).ToList())
                {
                    Strike(run);
                }

                foreach (var paragraph in field.Paragraphs.SkipLast(1).Reverse())
                {
                    Join(paragraph);
                }

                return;
            }

            // A bookmark or a comment that only begins or only ends in the old result is not the result's.
            var paired = old
                .Where(IsRangeMark)
                .GroupBy(_ => (_.LocalName.Replace("Start", "").Replace("End", ""), RevisionElements.Id(_)))
                .Where(_ => _.Count() > 1)
                .SelectMany(_ => _)
                .ToHashSet();
            foreach (var gone in old.Where(_ => _ is ProofError || !IsRangeMark(_) || paired.Contains(_)))
            {
                gone.Remove();
            }

            if (!ReferenceEquals(first, last))
            {
                AtStart(last, field.Paragraphs.SkipLast(1).SelectMany(Inside).ToList());
                foreach (var paragraph in field.Paragraphs.SkipLast(1))
                {
                    paragraph.Remove();
                }
            }
        }

        static List<OpenXmlElement> Inside(Paragraph paragraph) =>
            paragraph.ChildElements.Where(_ => _ is not OoxmlParagraphProperties).ToList();

        // Puts nodes at the start of a paragraph, taken from wherever they were.
        static void AtStart(Paragraph paragraph, IEnumerable<OpenXmlElement> nodes)
        {
            var point = new Point(paragraph, Inside(paragraph).FirstOrDefault());
            foreach (var node in nodes)
            {
                if (node.Parent != null)
                {
                    node.Remove();
                }

                point.Insert(node);
            }
        }

        // The place right ahead of a field's mark, or right behind it, between the paragraph's own children:
        // the run is divided there, and so is what wraps it.
        Point AtMark(FieldChar mark, bool behind)
        {
            var point = Ahead((OoxmlRun) mark.Parent!, mark, behind ? int.MaxValue : 0);
            while (point.Parent is not Paragraph)
            {
                point = Divide(point);
            }

            return point;
        }

        public void ContentsPages(Func<int, int?> pageOf)
        {
            var all = AllParagraphs().ToList();
            var ordinals = new Dictionary<Paragraph, int>(ReferenceEqualityComparer.Instance);
            for (var index = 0; index < all.Count; index++)
            {
                ordinals[all[index]] = index;
            }

            var marks = main.Document!.Body!.Descendants<BookmarkStart>()
                .Where(_ => _.Name?.Value is { } name &&
                            name.StartsWith("_Toc", StringComparison.Ordinal))
                .GroupBy(_ => _.Name!.Value!, StringComparer.Ordinal)
                .ToDictionary(_ => _.Key, _ => _.First(), StringComparer.Ordinal);
            var contents = main.Document.Body.Descendants<OoxmlFieldCode>().Where(IsContents).SelectMany(_ => SpanOf(_)?.Paragraphs ?? []).ToHashSet(ReferenceEqualityComparer.Instance);
            foreach (var code in main.Document.Body.Descendants<OoxmlFieldCode>().ToList())
            {
                if (PageReference(code.Text) is not { } name ||
                    !marks.TryGetValue(name, out var mark) ||
                    code.Ancestors<Paragraph>().FirstOrDefault() is not { } entry ||
                    !contents.Contains(entry) ||
                    Holder(mark) is not { } heading ||
                    !ordinals.TryGetValue(heading, out var ordinal) ||
                    pageOf(ordinal) is not { } page)
                {
                    continue;
                }

                SetResult(code, page.ToString(CultureInfo.InvariantCulture));
            }
        }

        // The paragraph a bookmark marks: the one it stands in, or the one after it when it stands
        // between blocks.
        static Paragraph? Holder(BookmarkStart mark) =>
            mark.Ancestors<Paragraph>().FirstOrDefault() ?? NextBlock(mark) as Paragraph;

        static string? PageReference(string instruction)
        {
            var parts = instruction.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (parts is ["PAGEREF", var name, ..])
            {
                return name;
            }

            return null;
        }

        // Makes a field's result read as text: its first run of text between separate and end takes
        // it, and any other text there goes.
        static void SetResult(OoxmlFieldCode code, string text)
        {
            var run = code.Parent;
            var separated = false;
            var written = false;
            for (var current = run?.NextSibling(); current != null; current = current.NextSibling())
            {
                if (current is not OoxmlRun each)
                {
                    continue;
                }

                if (each.GetFirstChild<FieldChar>() is {FieldCharType.Value: var type})
                {
                    if (type == FieldCharValues.Separate)
                    {
                        separated = true;
                        continue;
                    }

                    if (type == FieldCharValues.End)
                    {
                        if (!written &&
                            separated)
                        {
                            each.InsertBeforeSelf(new OoxmlRun(
                                new OoxmlRunProperties(new NoProof(), new WebHidden()),
                                new Text(text)));
                        }

                        return;
                    }

                    // A field inside this one's result is not this one's.
                    return;
                }

                if (!separated)
                {
                    continue;
                }

                foreach (var gone in each.Elements<Text>().ToList())
                {
                    if (written)
                    {
                        gone.Remove();
                    }
                    else
                    {
                        gone.Text = text;
                        written = true;
                    }
                }
            }
        }

        // A field and what it spans: the paragraphs from the one it begins in to the one it ends in, all in
        // one container, and its marks. One never worked out has nothing to separate its code from.
        readonly record struct FieldSpan(List<Paragraph> Paragraphs, FieldChar Begin, FieldChar? Separate, FieldChar End);

        // Where the field a code begins is, or null when its end is not found in the same container.
        static FieldSpan? SpanOf(OoxmlFieldCode code)
        {
            if (code.Ancestors<Paragraph>().FirstOrDefault() is not { } first)
            {
                return null;
            }

            // The field's own begin is the last ahead of its code still open.
            var open = new Stack<FieldChar>();
            foreach (var mark in first.Descendants().TakeWhile(_ => !ReferenceEquals(_, code)).OfType<FieldChar>())
            {
                if (mark.FieldCharType?.Value == FieldCharValues.Begin)
                {
                    open.Push(mark);
                }
                else if (mark.FieldCharType?.Value == FieldCharValues.End)
                {
                    open.TryPop(out _);
                }
            }

            if (!open.TryPop(out var begin))
            {
                return null;
            }

            var paragraphs = new List<Paragraph>();
            FieldChar? separate = null;
            var depth = 1;
            for (OpenXmlElement? block = first; block is Paragraph paragraph; block = NextBlock(block))
            {
                paragraphs.Add(paragraph);
                var elements = paragraph.Descendants();
                if (ReferenceEquals(paragraph, first))
                {
                    elements = elements.SkipWhile(_ => !ReferenceEquals(_, code));
                }

                foreach (var mark in elements.OfType<FieldChar>())
                {
                    var type = mark.FieldCharType?.Value;
                    if (type == FieldCharValues.Begin)
                    {
                        depth++;
                    }
                    else if (type == FieldCharValues.Separate &&
                             depth == 1)
                    {
                        separate = mark;
                    }
                    else if (type == FieldCharValues.End &&
                             --depth == 0)
                    {
                        return new(paragraphs, begin, separate, mark);
                    }
                }
            }

            return null;
        }

        // The whole of a field's instruction, which Word writes in as many runs as it was typed in; null
        // where another field is part of it, or it runs into another paragraph.
        static string? Instruction(FieldSpan field)
        {
            var builder = new StringBuilder();
            foreach (var element in field.Paragraphs[0].Descendants().SkipWhile(_ => !ReferenceEquals(_, field.Begin)).Skip(1))
            {
                switch (element)
                {
                    case OoxmlFieldCode code:
                        builder.Append(code.Text);
                        break;
                    case FieldChar mark when mark.FieldCharType?.Value == FieldCharValues.Begin:
                        return null;
                    case FieldChar:
                        return builder.ToString();
                }
            }

            return null;
        }

        // Where an entry's page number stands: the text's right edge, less Word's 10 twips.
        int TabStop(Paragraph paragraph) =>
            TextWidth(paragraph) - 10;

        // A table's entries, a paragraph each, with nothing of the field that is to hold them; none where
        // there is nothing to list. Each points at a bookmark round what it lists, which is made here.
        List<Paragraph> Entries(ContentsInstruction instruction, int tab)
        {
            var entries = new List<Paragraph>();
            var styles = new Dictionary<int, string>();
            foreach (var (listed, after, level, text) in Listed(instruction))
            {
                if (!styles.TryGetValue(level, out var style))
                {
                    // A table of figures has one style for all its entries, headings among them.
                    styles[level] = style = instruction.Caption == null
                        ? EntryStyle($"toc {level}", $"TOC{level}")
                        : EntryStyle("table of figures", "TableofFigures");
                }

                if (instruction.Linked)
                {
                    Define("Hyperlink");
                }

                var name = Bookmarked(listed, after);
                List<OpenXmlElement> runs =
                [
                    new OoxmlRun(
                    [
                        instruction.Linked
                            ? new(new RunStyle
                            {
                                Val = "Hyperlink"
                            }, new NoProof())
                            : new OoxmlRunProperties(new NoProof()),
                        .. Content(text)
                    ])
                ];
                if (instruction.Unnumbered is not { } unnumbered ||
                    level < unnumbered.From ||
                    level > unnumbered.To)
                {
                    runs.AddRange(
                    [
                        Number(new TabChar()),
                        Number(new FieldChar
                        {
                            FieldCharType = FieldCharValues.Begin
                        }),
                        Number(new OoxmlFieldCode($" PAGEREF {name} \\h ")
                        {
                            Space = SpaceProcessingModeValues.Preserve
                        }),
                        Number(),
                        Number(new FieldChar
                        {
                            FieldCharType = FieldCharValues.Separate
                        }),
                        Number(new Text("1")),
                        Number(new FieldChar
                        {
                            FieldCharType = FieldCharValues.End
                        })
                    ]);
                }

                var entry = new Paragraph(new OoxmlParagraphProperties(
                    new ParagraphStyleId
                    {
                        Val = style
                    },
                    new Tabs(new OoxmlTabStop
                    {
                        Val = TabStopValues.Right,
                        Leader = TabStopLeaderCharValues.Dot,
                        Position = tab
                    }),
                    new ParagraphMarkRunProperties(new NoProof())));
                if (instruction.Linked)
                {
                    entry.AppendChild(new Hyperlink(runs)
                    {
                        Anchor = name,
                        History = Literal<OnOffValue>("1")
                    });
                }
                else
                {
                    entry.Append(runs);
                }

                entries.Add(entry);
            }

            return entries;

            // A run of what follows an entry's text: its tab, and its page's number.
            OoxmlRun Number(params OpenXmlElement[] content) =>
                [with([instruction.WebHidden ? new(new NoProof(), new WebHidden()) : new OoxmlRunProperties(new NoProof()), .. content])];
        }

        // The style of Word's own an entry is in, found by its name, since its id is in the language of the
        // Word that wrote it, and added to a document without it.
        string EntryStyle(string name, string styleId)
        {
            var named = main.StyleDefinitionsPart?.Styles?.Elements<Style>()
                .FirstOrDefault(_ => _.Type?.Value == StyleValues.Paragraph &&
                                     string.Equals(_.StyleName?.Val?.Value, name, StringComparison.OrdinalIgnoreCase));
            if (named is {StyleId.Value: { } id})
            {
                return id;
            }

            Define(styleId);
            return styleId;
        }

        // What a table lists, in document order: the body's paragraphs, those in its cells and text boxes
        // among them, that the instruction names by style, by outline level or by the caption they number,
        // each with the text its entry is to show. A paragraph of a table of contents is in none, but for
        // what stands behind the field that ends in it.
        IEnumerable<(Paragraph Paragraph, FieldChar? After, int Level, string Text)> Listed(ContentsInstruction instruction)
        {
            var tables = new Dictionary<Paragraph, FieldChar?>(ReferenceEqualityComparer.Instance);
            foreach (var code in ContentsCodes())
            {
                if (SpanOf(code) is not { } field)
                {
                    continue;
                }

                foreach (var paragraph in field.Paragraphs)
                {
                    tables[paragraph] = null;
                }

                tables[field.Paragraphs[^1]] = field.End;
            }

            var marked = instruction.Bookmark is { } bookmark ? Marked(bookmark) : null;
            foreach (var paragraph in main.Document!.Body!.Descendants<Paragraph>().ToList())
            {
                if ((tables.TryGetValue(paragraph, out var after) &&
                     after == null) ||
                    marked?.Contains(paragraph) == false ||
                    paragraph.Ancestors<AlternateContentFallback>().Any())
                {
                    continue;
                }

                var level = LevelIn(instruction, paragraph);
                var number = instruction.Caption == null ? null : CaptionNumber(instruction, paragraph, after);
                if (level == null &&
                    number == null)
                {
                    continue;
                }

                var from = instruction.Unlabelled && number != null ? number : after;
                if (Shown(paragraph, from, instruction.Broken) is {Length: > 0} text)
                {
                    yield return (paragraph, after, level ?? 1, text);
                }
            }
        }

        // The paragraphs that have something of theirs in a bookmark, or null when the body has none of
        // that name.
        HashSet<Paragraph>? Marked(string name)
        {
            HashSet<Paragraph>? marked = null;
            string? id = null;
            foreach (var element in main.Document!.Body!.Descendants())
            {
                if (marked == null)
                {
                    if (element is BookmarkStart start &&
                        string.Equals(start.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
                    {
                        marked = new(ReferenceEqualityComparer.Instance);
                        id = start.Id?.Value;
                    }
                }
                else if (element is BookmarkEnd end &&
                         end.Id?.Value == id)
                {
                    break;
                }
                else if (element is OoxmlRun &&
                         element.Ancestors<Paragraph>().FirstOrDefault() is { } holder)
                {
                    marked.Add(holder);
                }
            }

            return marked;
        }

        // The level a paragraph is listed at for its style or its outline level, or null when it is not.
        // \o lists Word's own heading styles, which are known by name, and \u the paragraphs with an
        // outline level besides.
        int? LevelIn(ContentsInstruction instruction, Paragraph paragraph)
        {
            var name = Chain(paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value).FirstOrDefault()?.StyleName?.Val?.Value;
            if (name != null &&
                instruction.Styles.TryGetValue(name, out var styled))
            {
                return styled;
            }

            if (!instruction.Headings)
            {
                return null;
            }

            int? level = null;
            if (instruction.Outlined)
            {
                level = OutlineLevel(paragraph) + 1;
            }

            if (level == null &&
                name is {Length: 9} &&
                name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) &&
                name[^1] is >= '1' and <= '9' and var digit)
            {
                level = digit - '0';
            }

            if (level < instruction.Levels.From ||
                level > instruction.Levels.To)
            {
                return null;
            }

            return level;
        }

        // The end of the field that numbers a paragraph as a caption the instruction lists, or null when it
        // has none.
        static OpenXmlElement? CaptionNumber(ContentsInstruction instruction, Paragraph paragraph, OpenXmlElement? after)
        {
            var codes = new Stack<StringBuilder>();
            foreach (var (child, deletion, field) in Behind(paragraph, after))
            {
                if (deletion != null)
                {
                    continue;
                }

                if (field?.Instruction?.Value is { } simple &&
                    instruction.Numbers(simple))
                {
                    return field.Descendants<OoxmlRun>().Last().LastChild;
                }

                switch (child)
                {
                    case FieldChar mark when mark.FieldCharType?.Value == FieldCharValues.Begin:
                        codes.Push(new());
                        break;
                    case OoxmlFieldCode code when codes.TryPeek(out var written):
                        written.Append(code.Text);
                        break;
                    case FieldChar mark when mark.FieldCharType?.Value == FieldCharValues.End &&
                                             codes.TryPop(out var ended) &&
                                             instruction.Numbers(ended.ToString()):
                        return mark;
                }
            }

            return null;
        }

        // A paragraph's text as an entry shows it: its fields' results and not their codes, nothing that is
        // deleted or hidden, and a space for a tab — which Word keeps, with a stop of its own set for it —
        // and for a line break.
        static string Shown(Paragraph paragraph, OpenXmlElement? after, bool breaks)
        {
            var builder = new StringBuilder();
            foreach (var (child, deletion, _) in Behind(paragraph, after))
            {
                if (deletion != null ||
                    child.Parent is OoxmlRun {RunProperties.Vanish: { } vanish} &&
                    vanish.Val?.Value != false)
                {
                    continue;
                }

                switch (child)
                {
                    case Text text:
                        builder.Append(text.Text);
                        break;
                    case NoBreakHyphen:
                        builder.Append('‑');
                        break;
                    case TabChar:
                        builder.Append(' ');
                        break;
                    case CarriageReturn:
                    case Break lineBreak when SourceRuns.IsLineBreak(lineBreak):
                        builder.Append(breaks ? '\n' : ' ');
                        break;
                }
            }

            return builder.TrimmedToString();
        }

        // What a paragraph's own runs hold, from a node of one of them on, or from the first.
        static IEnumerable<(OpenXmlElement Child, OpenXmlElement? Deletion, SimpleField? Field)> Behind(Paragraph paragraph, OpenXmlElement? after)
        {
            var behind = after == null;
            foreach (var (run, deletion, field) in ParagraphContent.Runs(paragraph))
            {
                foreach (var child in run.ChildElements)
                {
                    if (behind)
                    {
                        yield return (child, deletion, field);
                    }
                    else
                    {
                        behind = ReferenceEquals(child, after);
                    }
                }
            }
        }

        // What stands in a table there is nothing to put in, in Word's words.
        static OoxmlRun Nothing(ContentsInstruction instruction) =>
            new(
                new OoxmlRunProperties(new Bold(), new BoldComplexScript(), new NoProof()),
                new Text(instruction.Caption == null ? noEntries : noFigures));

        static OoxmlRun FieldEnd() =>
            new(
                new OoxmlRunProperties(new Bold(), new BoldComplexScript(), new NoProof()),
                new FieldChar
                {
                    FieldCharType = FieldCharValues.End
                });

        // ReSharper disable UseCollectionExpression
        static IEnumerable<OoxmlRun> FieldStart(string instruction) =>
        [
            new(
                new FieldChar
                {
                    FieldCharType = FieldCharValues.Begin
                }),
            new(
                new OoxmlFieldCode(instruction)
                {
                    Space = SpaceProcessingModeValues.Preserve
                }),
            new(
                new FieldChar
                {
                    FieldCharType = FieldCharValues.Separate
                })
        ];
        // ReSharper restore UseCollectionExpression

        // A paragraph's outline level, 0 for a level-1 heading: its own, or its style's, or what
        // that is based on. Null for body text (level 9 is body text too).
        int? OutlineLevel(Paragraph paragraph)
        {
            var level = paragraph.ParagraphProperties?.OutlineLevel?.Val?.Value;
            if (level == null)
            {
                foreach (var style in Chain(paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value))
                {
                    if (style.StyleParagraphProperties?.OutlineLevel?.Val?.Value is { } styled)
                    {
                        level = styled;
                        break;
                    }
                }
            }

            if (level is null or >= 9)
            {
                return null;
            }

            return level;
        }

        // The highest number of a _Toc bookmark, and the highest id of any: read once, for a table that bookmarks
        // every heading, and counted on from there.
        (long Number, int Id)? lastBookmark;

        (long Number, int Id) LastBookmark()
        {
            var number = 200000000L;
            var id = -1;
            foreach (var start in Stories().SelectMany(_ => _.Descendants<BookmarkStart>()))
            {
                if (start.Name?.Value is { } name &&
                    name.StartsWith("_Toc", StringComparison.Ordinal) &&
                    long.TryParse(name.AsSpan(4), NumberStyles.None, CultureInfo.InvariantCulture, out var taken))
                {
                    number = Math.Max(number, taken);
                }

                if (int.TryParse(start.Id?.Value, out var value))
                {
                    id = Math.Max(id, value);
                }
            }

            return (number, id);
        }

        // The _Toc bookmark round a heading: the one it has, or a new one round its runs — those behind the
        // end of a table of contents, where one ends in it.
        string Bookmarked(Paragraph heading, FieldChar? after)
        {
            if (heading.Elements<BookmarkStart>().FirstOrDefault(_ => _.Name?.Value?.StartsWith("_Toc", StringComparison.Ordinal) == true) is {Name.Value: { } existing})
            {
                return existing;
            }

            var (number, id) = lastBookmark ??= LastBookmark();
            number++;
            id++;
            lastBookmark = (number, id);
            var name = $"_Toc{number}";
            var key = id.ToString(CultureInfo.InvariantCulture);
            var content = Inside(heading);
            if (after != null)
            {
                var behind = AtMark(after, behind: true).Before;
                content = Inside(heading).SkipWhile(_ => !ReferenceEquals(_, behind)).ToList();
            }

            var start = new BookmarkStart
            {
                Id = key,
                Name = name
            };
            var end = new BookmarkEnd
            {
                Id = key
            };
            if (content.Count == 0)
            {
                heading.Append(start, end);
            }
            else
            {
                content[0].InsertBeforeSelf(start);
                content[^1].InsertAfterSelf(end);
            }

            return name;
        }

        // Tracked, what was just written is an insertion: its runs, and its paragraphs' marks.
        void Track(OpenXmlElement written)
        {
            if (!options.Track)
            {
                return;
            }

            var paragraphs = written as Paragraph is { } single ? [single] : written.Descendants<Paragraph>().ToList();
            foreach (var paragraph in paragraphs)
            {
                // Runs side by side are one insertion, as Word writes them; a field's page number is found
                // beside its code only there (SetResult).
                InsertedRun? insertion = null;
                foreach (var run in paragraph.Descendants<OoxmlRun>().ToList())
                {
                    if (run.Ancestors<InsertedRun>().Any())
                    {
                        continue;
                    }

                    if (insertion == null ||
                        !ReferenceEquals(run.PreviousSibling(), insertion))
                    {
                        insertion = Stamp(new InsertedRun());
                        run.InsertBeforeSelf(insertion);
                    }

                    run.Remove();
                    insertion.AppendChild(run);
                }

                Mark(paragraph).PrependChild(Stamp(new Inserted()));
            }
        }
    }
}
