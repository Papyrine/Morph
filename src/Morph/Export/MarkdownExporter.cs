/// <summary>
/// Serializes a <see cref="ParsedDocument"/> to Markdown: CommonMark with GFM pipe tables and
/// strikeout. Where Markdown has no syntax the exporter falls back to inline HTML —
/// <c>&lt;u&gt;</c>, <c>&lt;sup&gt;</c>, <c>&lt;sub&gt;</c>, and <c>&lt;br&gt;</c> for line
/// breaks in headings and table cells.
/// </summary>
static class MarkdownExporter
{
    public static string Export(ParsedDocument document, MarkdownExportOptions? options, Cancel cancel) =>
        Export(
            document,
            (options ?? new()) with
            {
                Cancellation = cancel
            });

    public static string Export(ParsedDocument document, MarkdownExportOptions? options = null) =>
        Write(document, options, null).ToString();

    // Writes the export to output as it goes (TextOutput), so the document is never held whole.
    public static void Export(ParsedDocument document, MarkdownExportOptions? options, TextWriter output, Cancel cancel)
    {
        var rest = Write(
            document,
            (options ?? new()) with
            {
                Cancellation = cancel
            },
            output);
        TextOutput.Spill(rest, rest.Length, output);
    }

    // Writes the export, handing it on to output as it goes when there is one, and returns what it
    // has not handed on.
    static StringBuilder Write(ParsedDocument document, MarkdownExportOptions? options, TextWriter? output)
    {
        options?.Cancellation.ThrowIfCancellationRequested();
        var writer = new MarkdownWriter(options ?? new(), document.Footnotes, document.Endnotes, document.PageFieldsPreEvaluated, document.Comments, output)
        {
            MonospaceBody = DocumentExportHelpers.IsMonospace(HtmlExporter.DominantFont(document.Elements))
        };
        writer.WriteElements(document.Elements);
        writer.WriteNoteDefinitions();
        writer.WriteCommentDefinitions();
        return writer.Finish();
    }

    sealed class MarkdownWriter(MarkdownExportOptions options, IReadOnlyList<Footnote> footnotes, IReadOnlyList<Endnote> endnotes, bool pageFieldsPreEvaluated = false, IReadOnlyList<Comment>? comments = null, TextWriter? output = null)
    {
        StringBuilder builder = new();
        HandledImages? handledImages = options.ImageHandler is { } imageHandler ? new(imageHandler) : null;

        Dictionary<string, string> footnoteTexts = footnotes.GroupBy(_ => _.Id).ToDictionary(_ => _.Key, _ => _.First().Text);
        Dictionary<string, string> endnoteTexts = endnotes.GroupBy(_ => _.Id).ToDictionary(_ => _.Key, _ => _.First().Text);
        List<(int Number, string Text)> notes = [];
        Dictionary<string, int> noteNumbers = [];

        // The comments shown (ExportOptions.ShowComments), by id, and those whose range has been
        // written, in the order their ranges ended — HtmlExporter's, as footnotes.
        Dictionary<string, Comment> commentsById = options.ShowComments
            ? (comments ?? [])
            .Where(_ => _.Number != null)
            .GroupBy(_ => _.Id)
            .ToDictionary(_ => _.Key, _ => _.First())
            : [];

        List<Comment> commentsWritten = [];

        // Whether the document's body is set in a fixed-width face (DocumentExportHelpers.IsCodeParagraph).
        public bool MonospaceBody { get; init; }

        // Ends the document on one newline, and returns what has not been handed on (Spill).
        public StringBuilder Finish()
        {
            // Trim trailing newlines in place — ToString().TrimEnd() duplicated the whole
            // document to drop a few characters.
            var length = builder.Length;
            while (length > 0 &&
                   builder[length - 1] == '\n')
            {
                length--;
            }

            builder.Length = length;
            builder.Append('\n');
            return builder;
        }

        // Hands what has been written on to the output the export streams to, once there is
        // TextOutput.SpillAt of it. The newlines it ends with stay, and the two characters before
        // them: EnsureBlankLine reads them, and Finish trims the newlines the document ends with.
        void Spill()
        {
            if (output == null ||
                builder.Length < TextOutput.SpillAt)
            {
                return;
            }

            var newlines = 0;
            while (newlines < builder.Length &&
                   builder[builder.Length - 1 - newlines] == '\n')
            {
                newlines++;
            }

            var keep = Math.Min(builder.Length, newlines + 2);
            spilled += builder.Length - keep;
            TextOutput.Spill(builder, builder.Length - keep, output);
        }

        // How much has been handed on (Spill), and whether the output has run over
        // MarkdownExportOptions.MaxOutputCharacters, so the warning is raised once.
        long spilled;
        bool outputExceeded;

        // How much the export has written, handed on or not.
        long Written => spilled + builder.Length;

        // Whether the output has run past MarkdownExportOptions.MaxOutputCharacters, warning the
        // first time. Checked where cancellation is, so what follows is left out a block, a list item
        // or a table row at a time.
        bool OutputExceeded()
        {
            if (outputExceeded)
            {
                return true;
            }

            if (options.MaxOutputCharacters is not { } maximum ||
                Written <= maximum)
            {
                return false;
            }

            outputExceeded = true;
            LimitExceeded($"The output passed {maximum} characters, and what followed was left out (MarkdownExportOptions.MaxOutputCharacters).");
            return true;
        }

        void LimitExceeded(string message) =>
            options.OnWarning?.Invoke(new(WarningKind.LimitExceeded, message));

        public void WriteElements(IReadOnlyList<DocumentElement> elements)
        {
            elements = DocumentExportHelpers.WithBoxesAfterLines(elements);
            for (var index = 0; index < elements.Count; index++)
            {
                if (OutputExceeded())
                {
                    return;
                }

                var element = elements[index];

                if (DocumentExportHelpers.IsListItem(element))
                {
                    var items = new List<ParagraphElement>();
                    while (index < elements.Count &&
                           DocumentExportHelpers.IsListItem(elements[index]))
                    {
                        items.Add((ParagraphElement) elements[index]);
                        index++;
                    }

                    index--;
                    WriteList(DocumentExportHelpers.BuildListForest(items), "");
                    builder.Append('\n');
                    continue;
                }

                if (DocumentExportHelpers.IsCodeParagraph(element, MonospaceBody))
                {
                    var lines = new List<ParagraphElement>();
                    while (index < elements.Count &&
                           DocumentExportHelpers.IsCodeParagraph(elements[index], MonospaceBody))
                    {
                        lines.Add((ParagraphElement) elements[index]);
                        index++;
                    }

                    index--;
                    if (DocumentExportHelpers.IsCodeBlock(lines))
                    {
                        WriteCodeBlock(lines);
                        continue;
                    }
                }

                if (element is ParagraphElement { } quoteParagraph &&
                    DocumentExportHelpers.IsQuote(quoteParagraph.Properties))
                {
                    var quoteItems = new List<ParagraphElement>();
                    while (index < elements.Count &&
                           elements[index] is ParagraphElement candidate &&
                           DocumentExportHelpers.IsQuote(candidate.Properties))
                    {
                        quoteItems.Add(candidate);
                        index++;
                    }

                    index--;
                    WriteBlockQuote(quoteItems);
                    continue;
                }

                WriteBlock(element);
            }
        }

        // Lines of code in a row are one fenced block, its text as typed. The fence is longer than
        // any run of backticks inside it, so the code cannot close it.
        void WriteCodeBlock(IReadOnlyList<ParagraphElement> lines)
        {
            var text = string.Join('\n', lines.Select(_ => string.Concat(_.Runs.Select(run => run.IsTab ? "\t" : run.Text))));
            var longest = 0;
            var current = 0;
            foreach (var ch in text)
            {
                current = ch == '`' ? current + 1 : 0;
                longest = Math.Max(longest, current);
            }

            var fence = new string('`', Math.Max(3, longest + 1));
            builder.Append(fence).Append('\n').Append(text).Append('\n').Append(fence).Append("\n\n");
        }

        void WriteBlock(DocumentElement element)
        {
            options.Cancellation.ThrowIfCancellationRequested();
            Spill();
            switch (element)
            {
                case ParagraphElement paragraph:
                    WriteParagraph(paragraph);
                    break;
                case TableElement table:
                    WriteTable(table);
                    break;
                case ImageElement image:
                    AppendBlock(Image(image.ImageData, image.ContentType, image.WidthPoints, image.HeightPoints, image.Description));
                    break;
                case FloatingImageElement floatingImage:
                    AppendBlock(Image(floatingImage.ImageData, floatingImage.ContentType, floatingImage.WidthPoints, floatingImage.HeightPoints, floatingImage.Description));
                    break;
                case HorizontalRuleElement:
                    AppendBlock("---");
                    break;
                case FloatingTextBoxElement textBox:
                    WriteElements(textBox.Content);
                    break;
                case PositionedFrameElement frame:
                    WriteElements(frame.Content);
                    break;
                case ContentControlElement contentControl:
                    if (contentControl.Runs is {Count: > 0} runs)
                    {
                        AppendInlineBlock(Inline(runs, inTable: false));
                    }
                    else
                    {
                        AppendTextBlock(contentControl.Content);
                    }

                    break;
                case WordArtElement wordArt:
                    AppendTextBlock(wordArt.Text);
                    break;
                case FloatingWordArtElement {IsWatermark: true}:
                    // Word's watermark is decoration, not text of the document.
                    break;
                case FloatingWordArtElement floatingWordArt:
                    AppendTextBlock(floatingWordArt.Text);
                    break;
                case TextFormFieldElement textField:
                    AppendTextBlock(textField.Value.Length > 0 ? textField.Value : textField.DefaultText ?? "");
                    break;
                case CheckBoxFormFieldElement checkBox:
                    AppendBlock(checkBox.Checked ? "☑" : "☐");
                    break;
                case DropDownFormFieldElement dropDown:
                    AppendTextBlock(SelectedItem(dropDown));
                    break;
                case InkElement:
                case FloatingShapeElement:
                    options.OnWarning?.Invoke(
                        new(
                            WarningKind.UnsupportedElement,
                            $"{element.GetType().Name} cannot be represented in Markdown and was dropped."));
                    break;
            }
        }

        void WriteParagraph(ParagraphElement paragraph)
        {
            if (DocumentExportHelpers.IsBlank(paragraph, vectorShapesRender: false))
            {
                return;
            }

            var level = DocumentExportHelpers.TryGetHeadingLevel(paragraph.Properties);
            var inline = Inline(paragraph.Runs, inTable: false, inHeading: level != null);
            if (inline.Length == 0)
            {
                return;
            }

            if (level != null)
            {
                var number = DocumentExportHelpers.HeadingNumber(paragraph.Properties) is { } heading ? EscapeInline(heading, inTable: false) : "";
                AppendBlock($"{new string('#', level.Value)} {number}{HtmlBreaks(inline)}");
                return;
            }

            AppendInlineBlock(inline);
        }

        // Consecutive Quote / Intense Quote paragraphs become one CommonMark block quote: every
        // line is prefixed with "> ", and paragraphs are separated by a bare ">" line so they stay
        // in the same quote instead of splitting into adjacent ones.
        void WriteBlockQuote(IReadOnlyList<ParagraphElement> paragraphs)
        {
            var lines = new List<string>();
            foreach (var paragraph in paragraphs)
            {
                if (DocumentExportHelpers.IsBlank(paragraph, vectorShapesRender: false))
                {
                    continue;
                }

                var inline = EscapeLineStart(HardBreaks(Inline(paragraph.Runs, inTable: false)).TrimStart(' ', '\t'));
                if (inline.Length == 0)
                {
                    continue;
                }

                if (lines.Count > 0)
                {
                    lines.Add("");
                }

                lines.AddRange(inline.Split('\n'));
            }

            if (lines.Count == 0)
            {
                return;
            }

            EnsureBlankLine();
            foreach (var line in lines)
            {
                builder.Append(line.Length == 0 ? ">" : "> ").Append(line).Append('\n');
            }

            builder.Append('\n');
        }

        void WriteList(IReadOnlyList<ListNode> nodes, string indent)
        {
            var ordinal = 0;
            var delimiter = '.';
            var previousOrdered = false;
            foreach (var node in nodes)
            {
                if (node.Ordered)
                {
                    // An item has its own number ("10." after a w:startOverride, the next one after
                    // body text). Markdown takes a list's numbers from its first item alone, and
                    // begins another list only where the mark after the number changes, so an item
                    // whose number is not the next one has the other mark. It has no number below 0, or of ten
                    // figures.
                    var next = ordinal + 1;
                    ordinal = Math.Clamp(node.Paragraph.Properties.Numbering!.Number ?? (previousOrdered ? next : 1), 0, 999_999_999);
                    if (!previousOrdered)
                    {
                        delimiter = '.';
                    }
                    else if (ordinal != next)
                    {
                        delimiter = delimiter == '.' ? ')' : '.';
                    }
                }

                previousOrdered = node.Ordered;
                options.Cancellation.ThrowIfCancellationRequested();
                if (OutputExceeded())
                {
                    return;
                }

                Spill();
                var marker = node.Ordered ? $"{ordinal}{delimiter} " : "- ";
                var inline = EscapeLineStart(HardBreaks(Inline(node.Paragraph.Runs, inTable: false)));
                builder.Append(indent).Append(marker).Append(inline).Append('\n');

                if (node.Children.Count > 0)
                {
                    WriteList(node.Children, indent + "    ");
                }
            }
        }

        void WriteTable(TableElement table)
        {
            if (table.Rows.Count == 0)
            {
                return;
            }

            // Markdown has no caption: an HTML table's stands as text over the table or under it.
            if (table.Rows.Any(_ => _.IsCaption))
            {
                var above = table.Rows.TakeWhile(_ => _.IsCaption).ToList();
                WriteElements(CaptionContent(above));
                WriteTable(table.WithRows([.. table.Rows.Where(_ => !_.IsCaption)]));
                WriteElements(CaptionContent(table.Rows.Skip(above.Count).Where(_ => _.IsCaption)));
                return;
            }

            var columnCount = 0;
            foreach (var row in table.Rows)
            {
                var width = row.GridBefore + row.GridAfter;
                foreach (var cell in row.Cells)
                {
                    width += Math.Max(1, cell.Properties.GridSpan);
                }

                columnCount = Math.Max(columnCount, width);
            }

            // A table with no cell content is decoration, not data — templates use bordered or
            // shaded empty tables as dividers and colour blocks. An empty pipe table renders as a
            // blank header strip, so a decorated blank table degrades to a thematic break and a
            // bare one is dropped.
            if (IsBlankTable(table))
            {
                if (HasVisibleDecoration(table, columnCount))
                {
                    AppendBlock("---");
                }

                return;
            }

            EnsureBlankLine();

            WriteTableRow(table.Rows[0], columnCount);
            builder.Append('|');
            for (var column = 0; column < columnCount; column++)
            {
                builder.Append(" --- |");
            }

            builder.Append('\n');

            for (var rowIndex = 1; rowIndex < table.Rows.Count; rowIndex++)
            {
                if (OutputExceeded())
                {
                    break;
                }

                WriteTableRow(table.Rows[rowIndex], columnCount);
            }

            builder.Append('\n');
        }

        static List<DocumentElement> CaptionContent(IEnumerable<TableRow> rows) =>
            [.. rows.SelectMany(_ => _.Cells).SelectMany(_ => _.Content)];

        void WriteTableRow(TableRow row, int columnCount)
        {
            options.Cancellation.ThrowIfCancellationRequested();
            Spill();
            builder.Append('|');
            var column = 0;

            // w:gridBefore columns are empty cells ahead of the row's first.
            for (; column < row.GridBefore; column++)
            {
                builder.Append("  |");
            }

            foreach (var cell in row.Cells)
            {
                var span = Math.Max(1, cell.Properties.GridSpan);
                var text = cell.Properties.VerticalMerge == VerticalMergeType.Continue
                    ? ""
                    : CellText(CellContent(cell));
                builder.Append($" {text} |");
                // GFM has no column spanning; pad spanned columns with empty cells.
                for (var extra = 1; extra < span; extra++)
                {
                    builder.Append("  |");
                }

                column += span;
            }

            for (; column < columnCount; column++)
            {
                builder.Append("  |");
            }

            builder.Append('\n');
        }

        // What a cell holds, what floats in it (TableCell.Floats) ahead of its lines, as a drawing's anchor stands.
        static IReadOnlyList<DocumentElement> CellContent(TableCell cell) =>
            cell.Floats.Count == 0 ? cell.Content : [.. cell.Floats, .. cell.Content];

        string CellText(IReadOnlyList<DocumentElement> content)
        {
            var parts = new List<string>();
            foreach (var element in DocumentExportHelpers.WithBoxesAfterLines(content))
            {
                switch (element is ContentControlElement control ? control.CellParagraph : element)
                {
                    case ParagraphElement paragraph when !DocumentExportHelpers.IsBlank(paragraph, vectorShapesRender: false):
                    {
                        var paragraphText = HtmlBreaks(Inline(paragraph.Runs, inTable: true));

                        // A pipe-table cell cannot hold a real Markdown list, so a list paragraph
                        // keeps its marker as literal text — "• item" / "1. item" — the same way
                        // paragraph boundaries survive as <br>.
                        if (paragraph.Properties.Numbering is { } numbering)
                        {
                            var marker = DocumentExportHelpers.IsOrderedList(numbering) ? numbering.Text : "•";
                            paragraphText = $"{marker} {paragraphText}";
                        }

                        parts.Add(paragraphText);
                        break;
                    }
                    case TableElement nestedTable:
                        // A pipe-table cell cannot hold a table, so flatten the nested cells'
                        // text into the host cell rather than dropping the content.
                        foreach (var row in nestedTable.Rows)
                        {
                            foreach (var cell in row.Cells)
                            {
                                var text = CellText(CellContent(cell));
                                if (text.Length > 0)
                                {
                                    parts.Add(text);
                                }
                            }
                        }

                        break;
                    case FloatingTextBoxElement textBox when CellText(textBox.Content) is {Length: > 0} boxed:
                        parts.Add(boxed);
                        break;
                    case FloatingWordArtElement {IsWatermark: false} wordArt when !string.IsNullOrWhiteSpace(wordArt.Text):
                        parts.Add(HtmlBreaks(EscapeInline(wordArt.Text, inTable: true)));
                        break;
                    case ImageElement image:
                        parts.Add(Image(image.ImageData, image.ContentType, image.WidthPoints, image.HeightPoints, image.Description));
                        break;
                    case FloatingImageElement floatingImage:
                        parts.Add(Image(floatingImage.ImageData, floatingImage.ContentType, floatingImage.WidthPoints, floatingImage.HeightPoints, floatingImage.Description));
                        break;
                }
            }

            // A pipe-table cell cannot hold real block structure, so consecutive paragraphs join
            // with <br> — keeping the paragraph boundaries visible instead of flowing into one line.
            return string.Join("<br>", parts);
        }

        // Blank in the same sense CellText renders empty: no non-blank paragraph, no image, and no
        // nested table with content anywhere in the cell tree.
        static bool IsBlankTable(TableElement table)
        {
            foreach (var row in table.Rows)
            {
                foreach (var cell in row.Cells)
                {
                    if (!CellContent(cell).All(IsBlankInCell))
                    {
                        return false;
                    }
                }
            }

            return true;
        }

        static bool IsBlankInCell(DocumentElement element) =>
            (element is ContentControlElement control ? control.CellParagraph : element) switch
            {
                ParagraphElement paragraph => DocumentExportHelpers.IsBlank(paragraph, vectorShapesRender: false) &&
                                              !paragraph.Runs.Any(_ => _.TextBoxes.Any()),
                ImageElement or FloatingImageElement => false,
                TableElement nested => IsBlankTable(nested),
                FloatingTextBoxElement textBox => textBox.Content.All(IsBlankInCell),
                FloatingWordArtElement wordArt => wordArt.IsWatermark || string.IsNullOrWhiteSpace(wordArt.Text),
                _ => true
            };

        // Whether any cell shows a border (through the cell → row-override → table cascade) or a
        // shading fill — the signals that a blank table is a visual divider / colour block.
        static bool HasVisibleDecoration(TableElement table, int columnCount)
        {
            var rows = table.Rows;
            for (var rowIndex = 0; rowIndex < rows.Count; rowIndex++)
            {
                var gridColumn = rows[rowIndex].GridBefore;
                foreach (var cell in rows[rowIndex].Cells)
                {
                    var properties = cell.Properties;
                    if (DocumentExportHelpers.NormalizeColor(properties.BackgroundColorHex) != null)
                    {
                        return true;
                    }

                    var borders = TableLayout.ResolveCellBorders(
                        properties,
                        table.Properties,
                        rowIndex,
                        gridColumn,
                        rows.Count,
                        columnCount,
                        rows[rowIndex],
                        rows);
                    if (borders is
                        {
                            HasAnyBorder: true
                        })
                    {
                        return true;
                    }

                    gridColumn += Math.Max(1, properties.GridSpan);
                }
            }

            return false;
        }

        string Inline(IReadOnlyList<Run> sourceRuns, bool inTable, bool inHeading = false)
        {
            var runs = DocumentExportHelpers.CoalesceRuns(sourceRuns);
            var inline = new StringBuilder();
            var index = 0;
            Comment? open = null;
            while (index < runs.Count)
            {
                var run = runs[index];
                var comment = Commented(run);
                if (comment != open)
                {
                    CommentMarker(inline, open);
                    open = comment;
                }

                if (run.HyperlinkUrl is {Length: > 0} url)
                {
                    var linkText = new StringBuilder();
                    while (index < runs.Count &&
                           runs[index].HyperlinkUrl == url)
                    {
                        AppendRun(linkText, runs[index], inTable, inHeading);
                        index++;
                    }

                    // A target that could run script (javascript:, data:) keeps its text and
                    // loses the link, as in the HTML export.
                    if (DocumentExportHelpers.IsSafeLink(url))
                    {
                        inline.Append($"[{linkText}]({EscapeUrl(url)})");
                    }
                    else
                    {
                        DocumentExportHelpers.WarnUnsafeLink(options, url);
                        inline.Append(linkText);
                    }

                    continue;
                }

                AppendRun(inline, run, inTable, inHeading);
                index++;
            }

            CommentMarker(inline, open);
            return inline.ToString();
        }

        Comment? Commented(Run run)
        {
            if (run.Properties.CommentId is { } id &&
                commentsById.TryGetValue(id, out var comment))
            {
                return comment;
            }

            return null;
        }

        // A comment's range ends in a footnote marker for its text, which WriteCommentDefinitions
        // emits after the notes.
        void CommentMarker(StringBuilder target, Comment? comment)
        {
            if (comment == null)
            {
                return;
            }

            if (!commentsWritten.Contains(comment))
            {
                commentsWritten.Add(comment);
            }

            target.Append($"[^comment-{comment.Number}]");
        }

        // "[^comment-n]: **Commented [R1]:** text" for every comment whose range was written, each of
        // its paragraphs a line of the definition.
        public void WriteCommentDefinitions()
        {
            foreach (var comment in commentsWritten)
            {
                var paragraphs = comment.Paragraphs.Count > 0 ? comment.Paragraphs : [comment.Text];
                var text = string.Join("<br>", paragraphs.Select(_ => EscapeInline(_, inTable: false)));
                AppendBlock($"[^comment-{comment.Number}]: **Commented [{comment.Initials}{comment.Number}]:** {text}");
            }
        }

        void AppendRun(StringBuilder target, Run run, bool inTable, bool inHeading)
        {
            // Markdown has no stacked form, so a built-up fraction is written on the line.
            if (run.InlineFraction is { } fraction)
            {
                var numerator = string.Concat(fraction.Numerator.Select(_ => _.Text));
                var denominator = string.Concat(fraction.Denominator.Select(_ => _.Text));
                target.Append(EscapeInline($"{numerator}/{denominator}", inTable));
                return;
            }

            if (run.InlineShapeGroup is { } shapeGroup)
            {
                AppendShapeGroup(target, shapeGroup, run.InlineImageWidthPoints, run.InlineImageHeightPoints);
                return;
            }

            if (run.InlineImageData is { } imageData)
            {
                AppendImage(target, imageData, run.InlineImageContentType, run.InlineImageWidthPoints, run.InlineImageHeightPoints, run.InlineImageDescription);
                return;
            }

            if (run.FootnoteReferenceId is { } footnoteId)
            {
                target.Append(NoteMarker(footnoteId, endnote: false));
                return;
            }

            if (run.EndnoteReferenceId is { } endnoteId)
            {
                target.Append(NoteMarker(endnoteId, endnote: true));
                return;
            }

            if (run.IsTab)
            {
                target.Append(' ');
                return;
            }

            if (string.IsNullOrEmpty(run.Text))
            {
                return;
            }

            // Preserve source case for AllCaps — Markdown has no styling layer to recover the
            // visual uppercasing, but keeping the case makes the text reusable.
            // A w:br arrives as '\n' in run text and survives Inline(): body text renders it as a
            // backslash hard break (HardBreaks); headings and table cells — single-line constructs
            // where a real newline would end the block — render it as an inline <br> (HtmlBreaks).
            // A page-numbering field evaluates as a one-page document ("Page 1 of 1") rather than
            // shipping the source's cached total — mirroring the HTML export.
            var raw = run.PageField is PageFieldKind.None or PageFieldKind.PageReference || pageFieldsPreEvaluated ? run.Text : "1";

            // A phonetic guide has no Markdown syntax: it falls back to inline HTML, as underline does.
            if (run.Ruby is { } guide)
            {
                target.Append("<ruby>");
                AppendDecorated(target, EscapeInline(raw, inTable), run.Properties, suppressBold: inHeading);
                target.Append("<rt>").Append(EscapeInline(guide.Text, inTable)).Append("</rt></ruby>");
                return;
            }

            var leadingLength = LeadingWhitespaceLength(raw);
            var trailingLength = TrailingWhitespaceLength(raw, leadingLength);
            if (leadingLength + trailingLength >= raw.Length)
            {
                target.Append(raw);
                return;
            }

            var core = raw.Substring(leadingLength, raw.Length - leadingLength - trailingLength);
            target.Append(raw, 0, leadingLength);
            AppendDecorated(target, EscapeInline(core, inTable), run.Properties, suppressBold: inHeading);
            target.Append(raw, raw.Length - trailingLength, trailingLength);
        }

        // A heading's leading "#" already carries the emphasis, so heading runs skip the bold marker
        // (Word's Heading styles are bold by default, which would otherwise yield non-idiomatic
        // "## **Title**"). Explicit italic/strike/under stay — they signal intent beyond the style.
        // Underline, superscript and subscript have no Markdown syntax, so they fall back to inline
        // HTML (<u>, <sup>, <sub>), which Markdown renderers pass through; literal '<' in the text
        // is already escaped by EscapeInline, so the generated tags stay unambiguous.
        // Appends the decorated run directly into the destination: markers open in fixed order
        // (bold, italic, strike, sup/sub) and close in exact reverse, with underline's HTML
        // fallback wrapping the whole thing — the same nesting the old
        // prefix/Insert(0)-suffix builders produced, without the per-run builder churn.
        static void AppendDecorated(StringBuilder target, string text, RunProperties properties, bool suppressBold = false)
        {
            var bold = properties.Bold &&
                       !suppressBold;
            var sup = properties.VerticalAlignment == VerticalRunAlignment.Superscript;
            var sub = properties.VerticalAlignment == VerticalRunAlignment.Subscript;

            if (properties.Underline)
            {
                target.Append("<u>");
            }

            if (bold)
            {
                target.Append("**");
            }

            if (properties.Italic)
            {
                target.Append('*');
            }

            if (properties.Strikethrough)
            {
                target.Append("~~");
            }

            if (sup)
            {
                target.Append("<sup>");
            }
            else if (sub)
            {
                target.Append("<sub>");
            }

            target.Append(text);

            if (sup)
            {
                target.Append("</sup>");
            }
            else if (sub)
            {
                target.Append("</sub>");
            }

            if (properties.Strikethrough)
            {
                target.Append("~~");
            }

            if (properties.Italic)
            {
                target.Append('*');
            }

            if (bold)
            {
                target.Append("**");
            }

            if (properties.Underline)
            {
                target.Append("</u>");
            }
        }

        // A footnote / endnote reference becomes a GFM footnote marker "[^n]", where n counts up
        // in first-reference order across footnotes and endnotes together (GFM has no separate
        // endnote concept). Repeat references to one note reuse its number; a reference whose note
        // body is missing emits nothing. WriteNoteDefinitions() emits the matching definitions.
        string NoteMarker(string id, bool endnote)
        {
            var key = (endnote ? "e" : "f") + id;
            if (!noteNumbers.TryGetValue(key, out var number))
            {
                var texts = endnote ? endnoteTexts : footnoteTexts;
                if (!texts.TryGetValue(id, out var text))
                {
                    return "";
                }

                number = notes.Count + 1;
                noteNumbers[key] = number;
                notes.Add((number, text));
            }

            return $"[^{number}]";
        }

        // Emits the "[^n]: text" definitions for every referenced note, in reference order, after
        // the body, each of a note's paragraphs a line of its definition as a comment's are. GFM
        // collects them into a footnotes section regardless of position.
        public void WriteNoteDefinitions()
        {
            foreach (var (number, text) in notes)
            {
                AppendBlock($"[^{number}]: {EscapeInline(text, inTable: false).Replace("\n", "<br>")}");
            }
        }

        /// <summary>Emits run-built inline content as a body block: hard breaks rendered, leading
        /// whitespace dropped (4+ spaces would re-parse as an indented code block; fewer are
        /// stripped by the parser anyway), and block-start characters escaped so the text cannot
        /// re-parse as a heading / quote / list / rule.</summary>
        void AppendInlineBlock(string inline) =>
            AppendBlock(EscapeLineStart(HardBreaks(inline).TrimStart(' ', '\t')));

        /// <summary>Emits a plain string (form field value, WordArt text, …) as a body block.</summary>
        void AppendTextBlock(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            AppendInlineBlock(EscapeInline(text, inTable: false));
        }

        void AppendBlock(string content)
        {
            if (content.Length == 0)
            {
                return;
            }

            EnsureBlankLine();
            builder.Append(content).Append("\n\n");
        }

        void EnsureBlankLine()
        {
            if (builder.Length == 0)
            {
                return;
            }

            if (builder[^1] != '\n')
            {
                builder.Append("\n\n");
                return;
            }

            if (builder.Length < 2 || builder[^2] != '\n')
            {
                builder.Append('\n');
            }
        }

        // Block-level call sites (standalone image elements, table-cell flattening) still want a
        // string; the run-level path appends straight into the destination via AppendImage.
        string Image(byte[] data, string? contentType, double widthPoints, double heightPoints, string? description)
        {
            var image = new StringBuilder();
            AppendImage(image, data, contentType, widthPoints, heightPoints, description);
            return image.ToString();
        }

        /// <summary>
        /// Markdown has no vector primitives, so an inline <c>wpg:wgp</c> group contributes only its
        /// pictures — Word's icon graphics and circle-cropped photos, the parts that carry meaning.
        /// The surrounding decoration (the coloured bubble behind an icon, connector-line divider
        /// rules, arrow glyphs) is dropped rather than approximated.
        /// </summary>
        void AppendShapeGroup(StringBuilder target, InlineShapeGroup group, double widthPoints, double heightPoints)
        {
            var written = 0;
            foreach (var member in group.Members)
            {
                AppendShapes(member.After);
                if (member.Element is FloatingShapeElement {ImageData: { } picture} filled)
                {
                    AppendImage(target, picture, filled.ImageContentType, filled.WidthPoints, filled.HeightPoints, null);
                }
                else if (member.Element is FloatingImageElement image)
                {
                    AppendImage(target, image.ImageData, image.ContentType, image.WidthPoints, image.HeightPoints, image.Description);
                }
            }

            AppendShapes(group.Shapes.Count);

            void AppendShapes(int until)
            {
                for (; written < until; written++)
                {
                    var shape = group.Shapes[written];
                    if (shape.ImageData is not { } imageData)
                    {
                        continue;
                    }

                    // The handler sees the picture's own rendered size, not the group's.
                    var pictureWidth = group.ChildExtentX > 0 ? shape.Width / group.ChildExtentX * widthPoints : widthPoints;
                    var pictureHeight = group.ChildExtentY > 0 ? shape.Height / group.ChildExtentY * heightPoints : heightPoints;
                    AppendImage(target, imageData, shape.ImageContentType, pictureWidth, pictureHeight, shape.ImageDescription);
                }
            }
        }

        void AppendImage(StringBuilder target, byte[] data, string? contentType, double widthPoints, double heightPoints, string? description)
        {
            // Base64 writes four characters for every three bytes: an image repeated through a
            // small document can otherwise make an output many times its size.
            if (handledImages == null &&
                (OutputExceeded() || Written + data.Length / 3L * 4 > options.MaxOutputCharacters))
            {
                LimitExceeded("An image was left out: embedding it would pass MarkdownExportOptions.MaxOutputCharacters.");
                return;
            }

            if (!string.IsNullOrEmpty(description))
            {
                target.Append($"![{EscapeImageAlt(description)}](");
            }
            else
            {
                target.Append("![](");
            }

            if (handledImages != null)
            {
                target.Append(EscapeUrl(handledImages.Source(data, contentType, widthPoints, heightPoints)));
            }
            else
            {
                // Base64 never contains the characters EscapeUrl guards against (space and
                // parens), so the data URI is appended directly — a multi-megabyte image used
                // to be copied several times through interpolation and escaping on its way in.
                var mime = string.IsNullOrEmpty(contentType) ? "image/png" : contentType;
                target.Append("data:").Append(mime).Append(";base64,").Append(Convert.ToBase64String(data));
            }

            target.Append(')');
        }

        // Alt text sits inside the ![...] brackets: flatten line breaks and escape the characters
        // that would otherwise unbalance or terminate the bracket.
        static string EscapeImageAlt(string text)
        {
            var escaped = new StringBuilder(text.Length);
            foreach (var character in text)
            {
                switch (character)
                {
                    case '\r' or '\n':
                        escaped.Append(' ');
                        break;
                    case '\\' or '[' or ']':
                        escaped.Append('\\').Append(character);
                        break;
                    default:
                        escaped.Append(character);
                        break;
                }
            }

            return escaped.ToString();
        }

        static string SelectedItem(DropDownFormFieldElement dropDown)
        {
            if (dropDown.SelectedIndex >= 0 &&
                dropDown.SelectedIndex < dropDown.Items.Count)
            {
                return dropDown.Items[dropDown.SelectedIndex];
            }

            return "";
        }

        static int LeadingWhitespaceLength(string text)
        {
            var count = 0;
            while (count < text.Length &&
                   char.IsWhiteSpace(text[count]))
            {
                count++;
            }

            return count;
        }

        static int TrailingWhitespaceLength(string text, int leadingLength)
        {
            var count = 0;
            while (count < text.Length - leadingLength &&
                   char.IsWhiteSpace(text[text.Length - 1 - count]))
            {
                count++;
            }

            return count;
        }

        // A '\n' surviving Inline() is a w:br hard line break. Render it as a backslash before
        // the newline. Continuation lines are left-trimmed (paragraph parsing
        // strips the whitespace anyway, and 0-3 leading spaces would not stop a block construct
        // from matching) and line-start escaped so "- next" cannot re-parse as a nested block.
        // Leading / trailing breaks are dropped: a backslash at the very start or end of a
        // paragraph reads as a literal backslash, not a break.
        static string HardBreaks(string inline)
        {
            if (!inline.Contains('\n'))
            {
                return inline;
            }

            var lines = new List<string>(inline.Split('\n'));
            while (lines.Count > 0 &&
                   string.IsNullOrWhiteSpace(lines[0]))
            {
                lines.RemoveAt(0);
            }

            while (lines.Count > 0 &&
                   string.IsNullOrWhiteSpace(lines[^1]))
            {
                lines.RemoveAt(lines.Count - 1);
            }

            var joined = new StringBuilder(inline.Length + lines.Count);
            for (var index = 0; index < lines.Count; index++)
            {
                if (index == 0)
                {
                    joined.Append(lines[index]);
                    continue;
                }

                joined
                    .Append("\\\n")
                    .Append(EscapeLineStart(lines[index].TrimStart()));
            }

            return joined.ToString();
        }

        // A '\n' surviving Inline() is a w:br. Headings and table cells occupy a single source
        // line — a real newline would end the heading / break the row — so the break becomes an
        // inline <br>, matching the HTML exporter. Leading / trailing breaks are dropped.
        static string HtmlBreaks(string inline)
        {
            if (!inline.Contains('\n'))
            {
                return inline;
            }

            var segments = new List<string>(inline.Split('\n'));
            while (segments.Count > 0 &&
                   string.IsNullOrWhiteSpace(segments[0]))
            {
                segments.RemoveAt(0);
            }

            while (segments.Count > 0 &&
                   string.IsNullOrWhiteSpace(segments[^1]))
            {
                segments.RemoveAt(segments.Count - 1);
            }

            return string.Join("<br>", segments);
        }

        // Escapes the leading character(s) of a line that would otherwise open a block construct
        // when the Markdown is re-parsed: ATX headings ("# "), block quotes (">"), bullet items
        // ("- ", "+ "), thematic breaks ("---"), setext underlines ("==="), tilde code fences
        // ("~~~"), and ordered-list items ("12. x" / "12) x"). '*', '`' and '_' starters are
        // already escaped by EscapeInline; generated markup ("**", "[", "![") is left untouched.
        static string EscapeLineStart(string line)
        {
            if (line.Length == 0)
            {
                return line;
            }

            switch (line[0])
            {
                case '>':
                    return $"\\{line}";
                case '#':
                {
                    var hashes = 0;
                    while (hashes < line.Length &&
                           line[hashes] == '#')
                    {
                        hashes++;
                    }

                    if (hashes <= 6 &&
                        (hashes == line.Length || line[hashes] is ' ' or '\t'))
                    {
                        return $"\\{line}";
                    }

                    return line;
                }
                case '-' or '+':
                    if (line.Length == 1 ||
                        line[1] is ' ' or '\t' ||
                        (line[0] == '-' &&
                         line[1] == '-'))
                    {
                        return $"\\{line}";
                    }

                    return line;
                case '=':
                {
                    // Only a line consisting entirely of '=' is a setext-heading underline.
                    var equalsCount = 0;
                    while (equalsCount < line.Length &&
                           line[equalsCount] == '=')
                    {
                        equalsCount++;
                    }

                    if (equalsCount == line.AsSpan().TrimEnd().Length)
                    {
                        return $"\\{line}";
                    }

                    return line;
                }
                case '~' when line.StartsWith("~~~", StringComparison.Ordinal):
                    return $"\\{line}";
                case >= '0' and <= '9':
                {
                    var digits = 0;
                    while (digits < line.Length &&
                           char.IsAsciiDigit(line[digits]))
                    {
                        digits++;
                    }

                    // "1998. was ..." — escape the separator ("1998\.") so it stays prose; the
                    // digits themselves are not escapable characters.
                    if (digits <= 9 &&
                        digits < line.Length &&
                        line[digits] is '.' or ')' &&
                        (digits + 1 == line.Length ||
                         line[digits + 1] is ' ' or '\t'))
                    {
                        return $"{line.AsSpan(..digits)}\\{line.AsSpan(digits)}";
                    }

                    return line;
                }
                default:
                    return line;
            }
        }

        static string EscapeInline(string text, bool inTable)
        {
            var escaped = new StringBuilder(text.Length);
            for (var index = 0; index < text.Length; index++)
            {
                var character = text[index];
                switch (character)
                {
                    // '<' is escaped because inline HTML and autolinks pass straight through
                    // Markdown — "use <b> here" would otherwise bold the following text.
                    case '\\' or '`' or '*' or '_' or '[' or ']' or '<':
                        escaped.Append('\\').Append(character);
                        break;
                    case '&' when IsEntityLike(text, index):
                        escaped.Append("\\&");
                        break;
                    case '|' when inTable:
                        escaped.Append("\\|");
                        break;
                    default:
                        escaped.Append(character);
                        break;
                }
            }

            return escaped.ToString();
        }

        // "&amp;", "&#169;" and "&#x2019;" would be decoded as character references by a Markdown
        // renderer (entities pass through to the HTML layer), so an ampersand introducing one
        // needs escaping. A bare ampersand ("AT&T") stays — escaping every '&' is pure noise.
        static bool IsEntityLike(string text, int ampersand)
        {
            var index = ampersand + 1;
            if (index < text.Length &&
                text[index] == '#')
            {
                index++;
                if (index < text.Length &&
                    text[index] is 'x' or 'X')
                {
                    index++;
                }
            }

            var nameLength = 0;
            while (index < text.Length &&
                   char.IsAsciiLetterOrDigit(text[index]))
            {
                index++;
                nameLength++;
            }

            if (nameLength <= 0)
            {
                return false;
            }

            if (index >= text.Length)
            {
                return false;
            }

            return text[index] == ';';
        }

        // '(' and ')' would end (or unbalance) the "](…)" destination; spaces are invalid in a
        // bare destination.
        static string EscapeUrl(string url) => url
            .Replace(" ", "%20")
            .Replace("(", "%28")
            .Replace(")", "%29");
    }
}
