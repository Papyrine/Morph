/// <summary>
/// Serializes a <see cref="ParsedDocument"/> to plain text: what <see cref="HtmlExporter"/>'s
/// export reads as, in its order and without its look — the header it shows, the body, the notes,
/// the comments and the footer. A paragraph or a heading is a line with a blank line after it, a
/// list item a line opening "- ", a table row its cells' text joined by tabs, a rule ten hyphens.
/// Inline whitespace collapses to single spaces, a tab included, and a line break stays one.
/// </summary>
static class TextExporter
{
    public static string Export(ParsedDocument document, TextExportOptions options)
    {
        var firstPageOnly = document.PageSettings.DifferentFirstPage;
        var writer = new PlainTextWriter(options, document);
        writer.WriteElements(HtmlExporter.PickHeaderFooter(document.Header, document.FirstPageHeader, firstPageOnly)?.Elements ?? []);
        writer.WriteElements(document.Elements);
        writer.WriteNoteDefinitions();
        writer.WriteCommentDefinitions();
        writer.WriteElements(HtmlExporter.PickHeaderFooter(document.Footer, document.FirstPageFooter, firstPageOnly)?.Elements ?? []);
        return writer.Finish();
    }

    sealed class PlainTextWriter(TextExportOptions options, ParsedDocument document)
    {
        StringBuilder builder = new();

        Dictionary<string, string> footnoteTexts = document.Footnotes.GroupBy(_ => _.Id).ToDictionary(_ => _.Key, _ => _.First().Text);
        Dictionary<string, string> endnoteTexts = document.Endnotes.GroupBy(_ => _.Id).ToDictionary(_ => _.Key, _ => _.First().Text);
        List<string> notes = [];
        Dictionary<string, int> noteNumbers = [];

        // The comments shown (ExportOptions.ShowComments), by id, and those whose range has been
        // written, in the order their ranges ended — as HtmlExporter keeps them.
        Dictionary<string, Comment> commentsById = options.ShowComments
            ? document
                .Comments
                .Where(_ => _.Number != null)
                .GroupBy(_ => _.Id)
                .ToDictionary(_ => _.Key, _ => _.First())
            : [];

        List<Comment> commentsWritten = [];

        public void WriteElements(IReadOnlyList<DocumentElement> elements)
        {
            elements = DocumentExportHelpers.WithBoxesAfterLines(elements);
            for (var index = 0; index < elements.Count; index++)
            {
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
                    WriteList(DocumentExportHelpers.BuildListForest(items));
                    EndBlock();
                    continue;
                }

                if (element is ParagraphElement quote &&
                    DocumentExportHelpers.IsQuote(quote.Properties))
                {
                    var quotes = new List<ParagraphElement>();
                    while (index < elements.Count &&
                           elements[index] is ParagraphElement candidate &&
                           DocumentExportHelpers.IsQuote(candidate.Properties))
                    {
                        quotes.Add(candidate);
                        index++;
                    }

                    index--;
                    WriteBlockQuote(quotes);
                    continue;
                }

                WriteBlock(element);
            }
        }

        void WriteBlock(DocumentElement element)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    WriteParagraph(paragraph);
                    break;
                case TableElement table:
                    WriteTable(table);
                    EndBlock();
                    break;
                case HorizontalRuleElement:
                    NewLine();
                    builder.Append("----------\n");
                    break;
                case FloatingTextBoxElement textBox:
                    WriteBox(textBox.Content);
                    break;
                case PositionedFrameElement frame:
                    WriteBox(frame.Content);
                    break;
                case ContentControlElement contentControl:
                    if (contentControl.Runs is {Count: > 0} runs)
                    {
                        NewLine();
                        AppendInline(runs);
                        builder.Append("\n\n");
                    }
                    else
                    {
                        WriteTextParagraph(contentControl.Content);
                    }

                    break;
                // Word's watermark ("CONCEPT" behind every page) is decoration, not text of the document.
                case FloatingWordArtElement {IsWatermark: true}:
                    break;
                case IWordArtVisual wordArt:
                    WriteTextParagraph(wordArt.Text);
                    break;
                case TextFormFieldElement textField:
                    WriteTextParagraph(textField.Value.Length > 0 ? textField.Value : textField.DefaultText ?? "");
                    break;
                case DropDownFormFieldElement dropDown:
                    WriteTextParagraph(SelectedItem(dropDown));
                    break;
                case CheckBoxFormFieldElement checkBox:
                    WriteTextParagraph(checkBox.Checked ? "☑" : "☐");
                    break;
                case FloatingChartElement chart:
                    WriteChartLabels(chart);
                    break;
            }
        }

        // An empty paragraph is a line of its own in the export (a spacer), which reads as a blank
        // line: after a paragraph that already has one it adds nothing, after a list or a table it
        // parts them from what follows.
        // A numbered heading is written as a heading rather than a list item, its number before
        // its text as Word draws it.
        void AppendHeadingNumber(ParagraphElement paragraph)
        {
            if (DocumentExportHelpers.HeadingNumber(paragraph.Properties) is { } number)
            {
                AppendText(number);
            }
        }

        void WriteParagraph(ParagraphElement paragraph)
        {
            NewLine();
            if (!DocumentExportHelpers.IsBlank(paragraph, lineBreaksRender: true))
            {
                AppendHeadingNumber(paragraph);
                AppendInline(paragraph.Runs);
            }

            builder.Append("\n\n");
        }

        void WriteTextParagraph(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            NewLine();
            AppendText(text);
            builder.Append("\n\n");
        }

        void WriteBox(IReadOnlyList<DocumentElement> content)
        {
            NewLine();
            WriteElements(content);
            NewLine();
        }

        void WriteBlockQuote(IReadOnlyList<ParagraphElement> paragraphs)
        {
            foreach (var paragraph in paragraphs)
            {
                if (!DocumentExportHelpers.IsBlank(paragraph, lineBreaksRender: true))
                {
                    WriteParagraph(paragraph);
                }
            }
        }

        void WriteList(IReadOnlyList<ListNode> nodes)
        {
            NewLine();
            foreach (var node in nodes)
            {
                builder.Append("- ");
                AppendInline(node.Paragraph.Runs);
                NewLine();
                if (node.Children.Count > 0)
                {
                    WriteList(node.Children);
                }
            }
        }

        // A row is a line of its cells' text, each followed by a tab, so an empty cell still holds
        // its column. A cell merged into the one above it is left out, as the export leaves it.
        void WriteTable(TableElement table)
        {
            NewLine();
            foreach (var row in table.Rows)
            {
                NewLine();
                if (row.GridBefore > 0)
                {
                    builder.Append('\t');
                }

                foreach (var cell in row.Cells)
                {
                    if (cell.Properties.VerticalMerge == VerticalMergeType.Continue)
                    {
                        continue;
                    }

                    WriteCell(cell);
                    builder.Append('\t');
                }

                builder.Append('\n');
            }
        }

        // A cell of one line reads on in its row. Each line of a cell of more starts a line of its
        // own, and so does whatever follows the cell, as each paragraph of it is a block of its own.
        // An empty paragraph between two lines is a blank line, as Word's spacer inside a cell is.
        void WriteCell(TableCell cell)
        {
            foreach (var element in cell.Floats)
            {
                switch (element)
                {
                    case FloatingTextBoxElement textBox:
                        WriteBox(textBox.Content);
                        break;
                    case FloatingWordArtElement {IsWatermark: false} wordArt:
                        WriteTextParagraph(wordArt.Text);
                        break;
                }
            }

            if (cell.Properties.Icon is { } icon &&
                DocumentExportHelpers.IconGlyph(icon) is var (glyph, _))
            {
                AppendText(glyph);
                AppendText(" ");
            }

            var content = DocumentExportHelpers.WithBoxesAfterLines(cell.Content);
            if (OneLine(content) is { } line)
            {
                AppendInline(line.Runs);
                return;
            }

            // Whether a line has been written, and whether an empty paragraph (or a picture, which
            // reads as one) has come since.
            var written = false;
            var blank = false;
            for (var index = 0; index < content.Count; index++)
            {
                var element = content[index];
                if (DocumentExportHelpers.IsListItem(element))
                {
                    var items = new List<ParagraphElement>();
                    while (index < content.Count &&
                           DocumentExportHelpers.IsListItem(content[index]))
                    {
                        items.Add((ParagraphElement) content[index]);
                        index++;
                    }

                    index--;
                    WriteList(DocumentExportHelpers.BuildListForest(items));
                    written = true;
                    blank = false;
                    continue;
                }

                switch (element)
                {
                    case ParagraphElement paragraph when !DocumentExportHelpers.IsBlank(paragraph, lineBreaksRender: true):
                        NewLine();
                        if (written && blank)
                        {
                            builder.Append('\n');
                        }

                        AppendHeadingNumber(paragraph);
                        AppendInline(paragraph.Runs);
                        builder.Append('\n');
                        written = true;
                        blank = false;
                        break;
                    case ParagraphElement:
                    case ImageElement:
                    case FloatingImageElement:
                        blank = true;
                        break;
                    case TableElement nested:
                        WriteTable(nested);
                        written = true;
                        blank = false;
                        break;
                    case FloatingTextBoxElement textBox:
                        WriteBox(textBox.Content);
                        written = true;
                        blank = false;
                        break;
                    case WordArtElement wordArt:
                        NewLine();
                        AppendText(wordArt.Text);
                        builder.Append('\n');
                        written = true;
                        blank = false;
                        break;
                }
            }
        }

        // The cell's one paragraph when it holds nothing else that reads: no other text, list,
        // table, text box or WordArt.
        static ParagraphElement? OneLine(IReadOnlyList<DocumentElement> content)
        {
            ParagraphElement? line = null;
            foreach (var element in content)
            {
                switch (element)
                {
                    case ParagraphElement {Properties.Numbering: not null}:
                        return null;
                    case ParagraphElement paragraph when !DocumentExportHelpers.IsBlank(paragraph, lineBreaksRender: true):
                        if (line != null)
                        {
                            return null;
                        }

                        line = paragraph;
                        break;
                    case TableElement or WordArtElement or FloatingTextBoxElement:
                        return null;
                }
            }

            return line;
        }

        // A chart's text is its labels — the title, the axes' titles and values, the legend — each a
        // line of its own, as the export sets each in a box of its own. Where they stand is the
        // chart's layout, which measures them, so the fonts are the export's.
        void WriteChartLabels(FloatingChartElement chart)
        {
            if (chart.WidthPoints <= 0.01 ||
                chart.HeightPoints <= 0.01)
            {
                return;
            }

            List<IReadOnlyList<DocumentElement>> labels = [];
            using (var fontResolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback))
            {
                var measurer = LayoutFonts.Measurer(fontResolver, DefaultFontSettings.FontWidthScale);
                var composer = new ChartComposer(measurer, (content, _, _, _, _, _) =>
                {
                    labels.Add(content);
                    return [];
                });
                composer.Compose(chart.Chart, 0, 0, (float) chart.WidthPoints, (float) chart.HeightPoints, chart.Scale);
            }

            foreach (var label in labels)
            {
                foreach (var paragraph in label.OfType<ParagraphElement>())
                {
                    NewLine();
                    AppendText(string.Concat(paragraph.Runs.Select(_ => _.Text)));
                    NewLine();
                }
            }
        }

        void AppendInline(IReadOnlyList<Run> sourceRuns)
        {
            Comment? open = null;
            foreach (var run in DocumentExportHelpers.CoalesceRuns(sourceRuns))
            {
                var comment = Commented(run);
                if (comment != open)
                {
                    CloseComment(open);
                    open = comment;
                }

                AppendRun(run);
            }

            CloseComment(open);
        }

        void AppendRun(Run run)
        {
            if (run.InlineFraction is { } fraction)
            {
                foreach (var level in fraction.Numerator.Concat(fraction.Denominator))
                {
                    AppendText(level.Text);
                }

                return;
            }

            if (run.InlineShapeGroup != null ||
                run.InlineImageData != null)
            {
                return;
            }

            if (run.FootnoteReferenceId is { } footnoteId)
            {
                AppendText(NoteMarker(footnoteId, endnote: false));
                return;
            }

            if (run.EndnoteReferenceId is { } endnoteId)
            {
                AppendText(NoteMarker(endnoteId, endnote: true));
                return;
            }

            if (run.IsTab)
            {
                AppendText(" ");
                return;
            }

            // A page-numbering field in a pageless export reads as a one-page document's, as
            // HtmlExporter writes it; a PAGEREF keeps Word's number.
            if (run.PageField is PageFieldKind.None or PageFieldKind.PageReference ||
                document.PageFieldsPreEvaluated)
            {
                AppendText(run.Text);
                return;
            }

            AppendText("1");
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

        void CloseComment(Comment? comment)
        {
            if (comment == null)
            {
                return;
            }

            if (!commentsWritten.Contains(comment))
            {
                commentsWritten.Add(comment);
            }

            AppendText($"[{comment.Initials}{comment.Number}]");
        }

        // A note's number, counted in first-reference order across footnotes and endnotes together
        // as the export counts them; nothing for a note whose body is missing.
        string NoteMarker(string id, bool endnote)
        {
            var key = (endnote ? "e" : "f") + id;
            if (noteNumbers.TryGetValue(key, out var existing))
            {
                return existing.ToString(CultureInfo.InvariantCulture);
            }

            var texts = endnote ? endnoteTexts : footnoteTexts;
            if (!texts.TryGetValue(id, out var text))
            {
                return "";
            }

            notes.Add(text);
            noteNumbers[key] = notes.Count;
            return notes.Count.ToString(CultureInfo.InvariantCulture);
        }

        public void WriteNoteDefinitions()
        {
            if (notes.Count == 0)
            {
                return;
            }

            NewLine();
            foreach (var text in notes)
            {
                builder.Append("- ");
                AppendText(text);
                builder.Append('\n');
            }
        }

        public void WriteCommentDefinitions()
        {
            foreach (var comment in commentsWritten)
            {
                NewLine();
                AppendText($"Commented [{comment.Initials}{comment.Number}]: ");
                var paragraphs = comment.Paragraphs.Count > 0 ? comment.Paragraphs : [comment.Text];
                for (var index = 0; index < paragraphs.Count; index++)
                {
                    if (index > 0)
                    {
                        builder.Append('\n');
                    }

                    AppendText(paragraphs[index]);
                }

                builder.Append("\n\n");
            }
        }

        // Every run of whitespace but a line break reads as one space.
        void AppendText(string text)
        {
            foreach (var character in text)
            {
                if (character == '\n')
                {
                    builder.Append('\n');
                    continue;
                }

                if (!char.IsWhiteSpace(character))
                {
                    builder.Append(character);
                    continue;
                }

                if (builder.Length == 0 ||
                    builder[^1] != ' ')
                {
                    builder.Append(' ');
                }
            }
        }

        void NewLine()
        {
            if (builder.Length > 0 &&
                builder[^1] != '\n')
            {
                builder.Append('\n');
            }
        }

        // A list or a table in the flow is parted from what follows it by a blank line, as a
        // paragraph is. One in a cell is not, since its row goes on after it.
        void EndBlock()
        {
            NewLine();
            builder.Append('\n');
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

        // Each line trimmed, the blank lines at either end dropped and any run of them made one, so
        // the text is tidy however the blocks above spaced themselves.
        public string Finish()
        {
            var output = new StringBuilder();
            var pendingBlank = false;
            foreach (var untrimmed in builder.ToString().Split('\n'))
            {
                var line = untrimmed.Trim();
                if (line.Length == 0)
                {
                    pendingBlank = output.Length > 0;
                    continue;
                }

                if (pendingBlank)
                {
                    output.Append('\n');
                    pendingBlank = false;
                }

                output.Append(line).Append('\n');
            }

            return output.ToString();
        }
    }
}
