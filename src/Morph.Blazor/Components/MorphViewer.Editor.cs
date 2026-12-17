using VerticalPositionValues = DocumentFormat.OpenXml.Wordprocessing.VerticalPositionValues;
using SixLabors.ImageSharp;
using SixLabors.ImageSharp.Metadata;
using Image = SixLabors.ImageSharp.Image;

namespace Morph;

// What MorphEditor's ribbon runs beyond typing: a paragraph's style, its list, its indent and its
// spacing; a page break, a table, a picture or a link put in; a table's rows and columns; text found
// and replaced; a count of the words; the document exported, or a new one begun.
//
// Each acts where the reader is (TargetAsync): in the paragraph open for typing — which is handed in
// first, so the command acts on the file as the reader left it — or else on the text selected across
// the pages. Each is an edit to the file like any other (ReviseAsync): one step of undo, the pages
// laid out again, and the paragraph opened again where the caret was.
public partial class MorphViewer
{
    // The address the blank document a new one starts from is fetched at.
    [Uri]
    internal const string BlankAsset = MorphAssets.ContentRoot + "/blank.docx";

    // Space Word's Add Space Before (and After) Paragraph gives.
    const double addedSpace = 12;

    internal static readonly double[] LineSpacings = [1, 1.15, 1.5, 2, 2.5, 3];

    ElementReference replaceInput;
    internal bool replaceOpen;
    bool focusReplace;
    string replaceText = "";
    string? replaceNote;
    int untitled;

    // The bytes as last saved or opened, which is what tells an edit not yet saved.
    byte[]? savedBytes;

    // A save handed to OnSave is under way.
    internal bool saving;

    // The paragraph the ribbon shows the state of: the one open for typing, or where the selection on
    // the pages starts.
    int? caretParagraph;

    internal bool Dirty =>
        sourceBytes is not null &&
        !ReferenceEquals(sourceBytes, savedBytes);

    internal bool ReplaceShown =>
        replaceOpen &&
        editOpen &&
        CanWrite;

    // Where a command acts

    internal async Task<EditTarget?> TargetAsync()
    {
        if (handle is not { } viewer)
        {
            return null;
        }

        int[] place;
        try
        {
            // No answer at all is no place, as an empty one is: Cancel in a dialog lands here to put the
            // reader back, and must not fail for want of one.
            place = await viewer.EditTargetAsync() ?? [];
        }
        catch (JSDisconnectedException)
        {
            return null;
        }

        // Where the command acts is where its edit's undo step puts the reader back.
        var target = FromEditor(place) ?? FromSelection();
        if (target != null)
        {
            beforeEdit = PlaceOf(target);
        }

        return target;
    }

    // The place the script names: in paragraphs of the file as it now stands. The script keeps the last
    // paragraph open's place after its box is gone, in the ordinals of the file that paragraph was
    // opened in (or handed in to): once another edit has laid the pages out again — a change accepted
    // in the pane, an undo — those ordinals name other paragraphs, and the place is refused.
    EditTarget? FromEditor(int[] place)
    {
        var count = outline.Paragraphs.Count;
        if ((targetDocument >= 0 &&
             targetDocument != documentId) ||
            place.Length != 8 ||
            place.Any(_ => _ < 0) ||
            place[0] >= count ||
            place[1] >= count ||
            place[4] >= count ||
            place[6] >= count ||
            place[0] > place[1])
        {
            return null;
        }

        var caret = Math.Min(place[3], outline.Paragraphs[place[2]].Length);
        SourcePosition? start = null;
        SourcePosition? end = null;
        if (place[4] != place[6] ||
            place[5] != place[7])
        {
            start = outline.Paragraphs[place[4]].PositionAt(place[5], ending: false);
            end = outline.Paragraphs[place[6]].PositionAt(place[7], ending: true);
        }

        return new(place[0], place[1], place[2], caret, start, end, Typing: true)
        {
            Quote = Text(place[4], place[5], place[6], place[7]),
            StartParagraph = place[4],
            StartOffset = place[5],
            Page = readerPage
        };
    }

    // The text between two places, a line to each paragraph, as the outline reads it.
    string Text(int firstParagraph, int from, int lastParagraph, int to)
    {
        var builder = new StringBuilder();
        for (var ordinal = firstParagraph;
             ordinal <= lastParagraph &&
             ordinal < outline.Paragraphs.Count;
             ordinal++)
        {
            if (ordinal > firstParagraph)
            {
                builder.Append('\n');
            }

            var at = 0;
            var start = ordinal == firstParagraph ? from : 0;
            var end = ordinal == lastParagraph ? to : int.MaxValue;
            foreach (var unit in outline.Paragraphs[ordinal].Units)
            {
                var span = unit.Editable ? unit.Text.Length : 1;
                if (unit.Editable)
                {
                    for (var index = 0; index < unit.Text.Length; index++)
                    {
                        if (at + index >= start &&
                            at + index < end)
                        {
                            builder.Append(unit.Text[index]);
                        }
                    }
                }

                at += span;
            }
        }

        return builder.ToString();
    }

    // A comment on what is selected: in the paragraph open for typing, or across the pages — or, at a
    // caret, on the word it is in, as Word's New Comment takes it.
    internal async Task CommentAsync()
    {
        if (!CanComment)
        {
            return;
        }

        await SettledAsync();

        if (selection.Length == 4)
        {
            if (!InBody(reviewMap.Before(selection[0], selection[1])))
            {
                editNote = bodyOnly;
                return;
            }

            await OpenReviewAsync();
            await BeginCommentAsync();
            return;
        }

        var target = await TargetAsync();
        if (target is {HasSelection: false} &&
            Word(target) is var (from, to) &&
            outline.Paragraphs[target.Paragraph].PositionAt(from, ending: false) is { } first &&
            outline.Paragraphs[target.Paragraph].PositionAt(to, ending: true) is { } last)
        {
            target = target with
            {
                Start = first,
                End = last,
                Quote = Text(target.Paragraph, from, target.Paragraph, to)
            };
        }

        if (target is not {HasSelection: true, Start: { } start, End: { } end})
        {
            editNote = "Select the text to comment on, or click in a word, first.";
            return;
        }

        if (!InBody(start))
        {
            editNote = bodyOnly;
            return;
        }

        await OpenReviewAsync();
        draft = new(ReviewDraftKind.Comment)
        {
            Start = start,
            End = end,
            Quote = Excerpt(target.Quote),
            Ranges = []
        };
        activeKey = null;
        focusDraft = true;
        await PushReviewAsync(false);
    }

    Task OpenReviewAsync()
    {
        if (!reviewOpen)
        {
            return ToggleReviewAsync();
        }

        return Task.CompletedTask;
    }

    EditTarget? FromSelection()
    {
        if (selection.Length != 4)
        {
            return null;
        }

        // A stretch of the pages from one page onto the next runs through the first page's footer and
        // the next page's header, which Word's selection never reaches: the target is the story the
        // selection starts in, and a paragraph of another story is left out of it. Headers, footers and
        // notes are numbered after the body, so a range to one of them would otherwise take in every
        // body paragraph to the end of the document.
        var reached = reviewMap.Runs(selection[0], selection[1], selection[2], selection[3])
            .Select(_ => outline.ParagraphOf(_))
            .OfType<EditParagraph>()
            .ToList();
        var story = reached.FirstOrDefault()?.Root;
        var paragraphs = reached
            .Where(_ => _.Root == story)
            .Select(_ => _.Ordinal)
            .Distinct()
            .Order()
            .ToList();
        var start = reviewMap.Before(selection[0], selection[1]);
        var end = reviewMap.After(selection[2], selection[3] - 1);
        if (paragraphs.Count == 0 ||
            Place(end) is not var (paragraph, offset))
        {
            return null;
        }

        var target = new EditTarget(paragraphs[0], paragraphs[^1], paragraph.Ordinal, offset, start, end, Typing: false)
        {
            Page = selection[2]
        };
        if (Place(start) is var (first, from))
        {
            target = target with
            {
                StartParagraph = first.Ordinal,
                StartOffset = from
            };
        }

        return target;
    }

    // A command with nowhere to act says so.
    internal async Task<EditTarget?> RequireAsync(string note = "Click in the document first, or select some of its text.")
    {
        if (!editOpen ||
            !CanWrite)
        {
            return null;
        }

        // A command given while the pages are laid out again after an edit waits for them, and then asks
        // where the reader is in the file that edit made: queued, rather than dropped without a word.
        await SettledAsync();
        editNote = null;
        if (await TargetAsync() is { } target)
        {
            return target;
        }

        editNote = note;
        StateHasChanged();
        return null;
    }

    // Hands in what is being typed, so that what is saved, printed or exported is the file as the
    // reader sees it.
    async Task HandInAsync()
    {
        await FinishSheetTypingAsync();
        if (!editOpen ||
            handle is not { } viewer)
        {
            return;
        }

        try
        {
            await viewer.EditTargetAsync();
        }
        catch (JSDisconnectedException)
        {
            // The page is gone.
        }
    }

    // An edit that leaves the caret somewhere, and the paragraph open again there.
    async Task EditAtAsync(Func<byte[], EditOptions, EditResult> edit, bool resume = true)
    {
        var options = await EditOptionsAsync();
        EditResult? result = null;
        var edited = await ReviseAsync(
            _ =>
            {
                result = edit(_, options);
                return result.Document;
            },
            relayout: true,
            () => activeKey);
        if (edited &&
            resume &&
            result is {Paragraph: >= 0} landed)
        {
            await ResumeAsync(landed.Paragraph, landed.Offset);
        }
    }

    // Something put in over text selected takes the text's place, as Word's does: the text is deleted
    // first, within the same edit and so the same step of undo, and the thing goes in where that left
    // the caret. With nothing selected it goes in at the caret.
    Task InsertAsync(EditTarget target, Func<byte[], int, int, EditOptions, EditResult> insert) =>
        EditAtAsync((_, options) =>
        {
            if (target is {HasSelection: true, Start: { } start, End: { } end} &&
                DocumentEditor.Delete(_, start, end, options) is {Paragraph: >= 0} cleared)
            {
                return insert(cleared.Document, cleared.Paragraph, cleared.Offset, options);
            }

            return insert(_, target.Paragraph, target.Offset, options);
        });

    // An edit to paragraphs as they are, after which the caret goes back where it was.
    internal async Task EditParagraphsAsync(EditTarget target, Func<byte[], EditOptions, byte[]> edit)
    {
        var options = await EditOptionsAsync();
        var edited = await ReviseAsync(_ => edit(_, options), relayout: true, () => activeKey);
        if (!edited)
        {
            return;
        }

        if (target.Typing)
        {
            await ResumeAsync(target.Paragraph, target.Offset, page: target.Page);
            return;
        }

        await ReselectAsync(target);
    }

    // What the ribbon shows of the paragraph the reader is in

    internal ParagraphProperties? CurrentProperties
    {
        get
        {
            if ((session?.Paragraph.Ordinal ?? caretParagraph) is not { } paragraph)
            {
                return null;
            }

            var blocks = editMap.Blocks(paragraph);
            if (blocks.Count == 0)
            {
                return null;
            }

            return blocks[0].Element.Properties;
        }
    }

    EditParagraph? CurrentParagraph
    {
        get
        {
            if ((session?.Paragraph.Ordinal ?? caretParagraph) is { } paragraph &&
                paragraph < outline.Paragraphs.Count)
            {
                return outline.Paragraphs[paragraph];
            }

            return null;
        }
    }

    internal IReadOnlyList<StyleChoice> Styles => outline.Styles;

    // The document's bookmarks as Word's dialog lists them: Word's own hidden ones left out.
    internal IReadOnlyList<BookmarkPlace> Bookmarks =>
        [.. outline.Bookmarks.Where(_ => !_.Hidden)];

    // Word's ruler: the caret's page and paragraph, drawn by the script, whose markers set the
    // paragraph's indents as Word's do.

    internal async Task SetRulerAsync(string? model)
    {
        if (handle is { } viewer)
        {
            await viewer.SetRulerAsync(model);
        }
    }

    // The right-click menu, just drawn at the pointer, moved by the script to stay inside the editor.
    internal async Task PlaceMenuAsync()
    {
        if (handle is { } viewer)
        {
            await viewer.PlaceMenuAsync();
        }
    }

    /// <summary>
    /// Called from JavaScript when a ruler marker is let go: the paragraph's left and right indents and
    /// its first line's (negative, hanging), in points.
    /// </summary>
    [JSInvokable]
    public Task OnRulerIndent(double left, double right, double firstLine) =>
        InvokeAsync(async () =>
        {
            if (await RequireAsync() is not { } target)
            {
                return;
            }

            var now = PropertiesOf(target.Paragraph);
            var format = new ParagraphFormat();
            if (now == null ||
                Math.Abs(now.LeftIndentPoints - left) > 0.05)
            {
                format = format with
                {
                    LeftPoints = left
                };
            }

            if (now == null ||
                Math.Abs(now.RightIndentPoints - right) > 0.05)
            {
                format = format with
                {
                    RightPoints = right
                };
            }

            var first = 0.0;
            if (now != null)
            {
                first = now.FirstLineIndentPoints - now.HangingIndentPoints;
            }

            if (Math.Abs(first - firstLine) > 0.05)
            {
                format = format with
                {
                    FirstLinePoints = firstLine
                };
            }

            if (format != default)
            {
                await EditParagraphsAsync(
                    target,
                    (_, options) => DocumentEditor.FormatParagraphs(_, target.Paragraphs, format, options));
            }

            StateHasChanged();
        });

    // Bookmarks: a name for the caret's place or the text selected, which a link to #name goes to.

    internal Task AddBookmarkAsync(EditTarget target, string name) =>
        EditAtAsync((_, options) => DocumentEditor.AddBookmark(_, target.Paragraph, target.Offset, target.Start, target.End, name, options));

    internal Task DeleteBookmarkAsync(EditTarget target, string name) =>
        EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.DeleteBookmark(_, name, options));

    // Opens the paragraph a bookmark starts in, the caret where it starts.
    internal Task GoToBookmarkAsync(string name)
    {
        if (outline.Bookmarks.FirstOrDefault(_ => _.Name == name) is not { } place)
        {
            return Task.CompletedTask;
        }

        // Going somewhere is not where the last edit left the reader, which redo puts back.
        placingAfter = false;
        return ResumeAsync(place.Paragraph, place.Offset);
    }

    internal string CurrentStyle =>
        CurrentProperties?.StyleId ?? CurrentProperties?.ResolvedStyleId ?? outline.DefaultStyle;

    internal string CurrentStyleName =>
        outline.Styles.FirstOrDefault(_ => _.Id == CurrentStyle)?.Name ?? CurrentStyle;

    internal ListKind CurrentList => ListOf(CurrentProperties);

    internal double CurrentLineSpacing
    {
        get
        {
            if (CurrentProperties is {LineSpacingRule: LineSpacingRule.Auto} properties)
            {
                return properties.LineSpacingMultiplier;
            }

            return 0;
        }
    }

    internal bool HasSpaceBefore => CurrentProperties?.SpacingBeforePoints > 0;

    internal bool HasSpaceAfter => CurrentProperties?.SpacingAfterPoints > 0;

    internal bool InTable => CurrentParagraph?.InTable == true;

    // The paragraph the ribbon shows the state of, and the width the cell it stands in was laid out at,
    // in points: what Table › Width shows, and what it shows afresh as the caret moves.
    internal int? CurrentOrdinal => session?.Paragraph.Ordinal ?? caretParagraph;

    internal float? CurrentCellWidth
    {
        get
        {
            if (CurrentOrdinal is { } paragraph &&
                editMap.Blocks(paragraph) is [var block, ..])
            {
                return block.CellWidth;
            }

            return null;
        }
    }

    internal ReviewPart CurrentStory => CurrentParagraph?.Part ?? ReviewPart.Body;

    // The caret's paragraph holds a link somewhere: what the ribbon can know of the caret as it moves,
    // since the script keeps the caret to itself while the reader types.
    internal bool InLink => CurrentParagraph?.Units.Any(_ => _.Linked) == true;

    // The caret stands in a link, where the paragraph was opened: fresh for a menu opened by a click,
    // which opens the paragraph there first.
    internal bool CaretInLink => CurrentParagraph is { } paragraph && LinkedAt(paragraph, caretOffset);

    // Whether the character before a place in a paragraph is a link's text — or the one after it, at
    // the paragraph's start.
    static bool LinkedAt(EditParagraph paragraph, int offset)
    {
        var at = 0;
        foreach (var unit in paragraph.Units)
        {
            var span = unit.Editable ? unit.Text.Length : 1;
            if (offset <= at + span &&
                (offset > at || at == 0))
            {
                return unit.Linked;
            }

            at += span;
        }

        return false;
    }

    static ListKind ListOf(ParagraphProperties? properties)
    {
        if (properties?.Numbering is not { } numbering)
        {
            return ListKind.None;
        }

        if (numbering.Format == ListNumberFormat.Bullet)
        {
            return ListKind.Bullet;
        }

        return ListKind.Number;
    }

    ListKind ListOf(int paragraph)
    {
        var blocks = editMap.Blocks(paragraph);
        if (blocks.Count == 0)
        {
            return ListKind.None;
        }

        return ListOf(blocks[0].Element.Properties);
    }

    // Paragraphs

    internal async Task ApplyStyleAsync(string styleId)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetStyle(_, target.Paragraphs, styleId, options));
    }

    // Word's Ctrl+Q: the paragraphs' own formatting off, their style's left (WordProbe E-82).
    internal async Task ResetParagraphAsync()
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.ResetParagraphs(_, target.Paragraphs, options));
    }

    // Word's outline keys, Alt+Shift+Left and Alt+Shift+Right (WordProbe E-95d, E-95e, L-05b): a heading
    // goes a level up or down, Heading 1 the top and Heading 9 the bottom; any other paragraph, a list's
    // too, becomes a heading at the level of the heading before it, or one level under it, Heading 1
    // (or 2) where there is none.
    internal async Task OutlineAsync(int steps)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        var level = HeadingLevel(target.Paragraph);
        if (level == null)
        {
            level = 1;
            for (var paragraph = target.Paragraph - 1; paragraph >= 0; paragraph--)
            {
                if (HeadingLevel(paragraph) is { } before)
                {
                    level = before;
                    break;
                }
            }

            if (steps > 0)
            {
                level++;
            }
        }
        else
        {
            level += steps;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetStyle(_, target.Paragraphs, $"Heading{Math.Clamp(level.Value, 1, 9)}", options));
    }

    // The level of a paragraph in one of Word's built-in headings, or null.
    int? HeadingLevel(int paragraph)
    {
        if (PropertiesOf(paragraph)?.ResolvedStyleId is { } style &&
            style.StartsWith("Heading", StringComparison.Ordinal) &&
            int.TryParse(style.AsSpan(7), out var level) &&
            level is >= 1 and <= 9)
        {
            return level;
        }

        return null;
    }

    // As Word's list buttons do: on, unless every paragraph is in a list of the kind already.
    internal async Task ToggleListAsync(ListKind kind)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        var listed = target.Paragraphs.All(_ => ListOf(_) == kind);
        var chosen = listed ? ListKind.None : kind;
        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetList(_, target.Paragraphs, chosen, options));
    }

    // A library item from the Bullets or Numbering menu: the list the caret is in takes its look, or
    // the paragraphs start one.
    internal async Task SetListStyleAsync(ListStyle style)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetListStyle(_, target.Paragraphs, style, options));
    }

    internal async Task RestartNumberingAsync(bool restart)
    {
        if (await RequireAsync("Click in a list first.") is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) =>
            {
                if (restart)
                {
                    return DocumentEditor.RestartNumbering(_, target.Paragraph, options);
                }

                return DocumentEditor.ContinueNumbering(_, target.Paragraph, options);
            });
    }

    // The library item the caret's list looks like, for the menus to mark.
    internal ListStyle? CurrentListStyle
    {
        get
        {
            if ((session?.Paragraph.Ordinal ?? caretParagraph) is not { } paragraph ||
                sourceBytes is not { } bytes ||
                !IsWord ||
                CurrentList == ListKind.None)
            {
                return null;
            }

            return DocumentEditor.ListStyleOf(bytes, paragraph);
        }
    }

    // Enter in an empty paragraph of a list ends the list there, as Word's does: the paragraph is
    // left out of it, at no indent.
    internal async Task EndListAsync()
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetList(_, [target.Paragraph], ListKind.None, options));
    }

    // Backspace at the start of a list's paragraph takes its number off, and at an indented one's a
    // step of its indent; with neither, it joins the paragraph to the one before, as anywhere else.
    internal async Task UnindentAsync()
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        if (outline.Paragraphs[target.Paragraph].Indented)
        {
            await EditParagraphsAsync(
                target,
                (_, options) => DocumentEditor.Unindent(_, target.Paragraph, options));
            return;
        }

        if (target.Paragraph == 0 ||
            !outline.Paragraphs[target.Paragraph].HasPrevious)
        {
            return;
        }

        var options = await EditOptionsAsync();
        EditResult? result = null;
        var joined = await ReviseAsync(
            _ =>
            {
                result = DocumentEditor.Join(_, target.Paragraph - 1, options);
                return result.Document;
            },
            relayout: true,
            () => activeKey);
        if (joined &&
            result is {Paragraph: >= 0} met)
        {
            await ResumeAsync(met.Paragraph, met.Offset);
        }
    }

    // Pasting HTML: what it keeps is PastedHtml's to say, and the text goes in where the caret was,
    // which is where the editor is opened again — after it.
    internal async Task PasteAsync(string html, string text)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        var content = PastedHtml.Read(html);
        if (content.Count == 0)
        {
            content = text
                .Replace("\r\n", "\n")
                .Split('\n')
                .Select(_ => new PastedParagraph([new(_)]))
                .ToList();
        }

        var options = await EditOptionsAsync();
        EditResult? result = null;
        editLabel = "Paste";
        var pasted = await ReviseAsync(
            _ =>
            {
                result = DocumentEditor.Paste(_, target.Paragraph, target.Offset, content, options);
                return result.Document;
            },
            relayout: true,
            () => activeKey);
        if (pasted &&
            result is { } end)
        {
            await ResumeAsync(end.Paragraph, end.Offset);
        }
    }

    // Tab and Shift+Tab in a list: the list's first paragraph moves the whole list, any other a level.
    internal async Task TabInListAsync(int steps)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.TabInList(_, target.Paragraphs, steps, options));
    }

    // Enter at the end of a heading: the paragraph it began is in the file, in the style the heading
    // names next (DocumentEditor.Rewrite gives it that), and typing goes on in it.
    internal async Task FollowOnAsync()
    {
        if (await TargetAsync() is {Typing: true} target)
        {
            await ResumeAsync(target.Paragraph, target.Offset);
        }
    }

    internal async Task IndentAsync(int steps)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.Indent(_, target.Paragraphs, steps, options));
    }

    internal async Task SpaceAsync(ParagraphSpacing spacing)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.Space(_, target.Paragraphs, spacing, options));
    }

    internal Task ToggleSpaceBeforeAsync()
    {
        var before = addedSpace;
        if (HasSpaceBefore)
        {
            before = 0;
        }

        return SpaceAsync(new(BeforePoints: before));
    }

    internal Task ToggleSpaceAfterAsync()
    {
        var after = addedSpace;
        if (HasSpaceAfter)
        {
            after = 0;
        }

        return SpaceAsync(new(AfterPoints: after));
    }

    // Inserting

    internal async Task InsertPageBreakAsync()
    {
        if (await RequireAsync("Click in the document where the page is to break.") is not { } target)
        {
            return;
        }

        await InsertAsync(target, DocumentEditor.InsertPageBreak);
    }

    // Word's column break, in the line at the caret, which goes on after it.
    internal async Task InsertColumnBreakAsync()
    {
        if (await RequireAsync("Click in the document where the column is to break.") is not { } target)
        {
            return;
        }

        await InsertAsync(target, DocumentEditor.InsertColumnBreak);
    }

    // Word's Blank Page: two page breaks at the caret, as one step to undo, the caret between them on
    // the page they make.
    internal async Task InsertBlankPageAsync()
    {
        if (await RequireAsync("Click in the document where the page is to go.") is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) =>
        {
            var first = DocumentEditor.InsertPageBreak(_, target.Paragraph, target.Offset, options);
            var second = DocumentEditor.InsertPageBreak(first.Document, first.Paragraph, first.Offset, options);
            return second with
            {
                Paragraph = first.Paragraph,
                Offset = first.Offset
            };
        });
    }

    internal async Task InsertTableAsync(int rows, int columns)
    {
        if (await RequireAsync("Click in the document where the table is to go.") is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.InsertTable(_, target.Paragraph, target.Offset, rows, columns, options));
    }

    internal async Task EditTableAsync(TableEdit change)
    {
        if (await RequireAsync("Click in a table first.") is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.EditTable(_, target.Paragraph, change, options));
    }

    // Word's keys between a table's cells (WordProbe T-01, T-09, T-14): Tab and Shift+Tab to the next or
    // the previous cell with its text selected — Tab in the last cell adding a row first, Shift+Tab in
    // the first doing nothing — and Alt+Home, Alt+End, Alt+PgUp and Alt+PgDn to the row's first and last
    // cell and the column's top and bottom one, the caret at its start. Only a cell of the same table
    // counts, so a nested table's cells are not stepped into.
    internal async Task MoveInTableAsync(string move)
    {
        if (await RequireAsync() is not { } target ||
            target.Paragraph >= outline.Paragraphs.Count ||
            outline.Paragraphs[target.Paragraph].Cell is not { } here)
        {
            return;
        }

        // Going to another cell is not where the last edit left the reader, which redo puts back; a row
        // added on the way is an edit, and where it leaves the reader is.
        placingAfter = false;
        var landing = CellTo(target.Paragraph, here, move);
        if (landing == null &&
            move == "next")
        {
            var options = await EditOptionsAsync();
            if (!await ReviseAsync(_ => DocumentEditor.EditTable(_, target.Paragraph, TableEdit.InsertRowBelow, options).Document, relayout: true, () => activeKey) ||
                outline.Paragraphs[target.Paragraph].Cell is not { } after)
            {
                return;
            }

            landing = CellTo(target.Paragraph, after, move);
        }

        if (landing is not { } paragraph)
        {
            return;
        }

        var length = 0;
        if (move is "next" or "previous")
        {
            // The whole of the cell's text, every paragraph of it, without the cell's mark (WordProbe T-01b):
            // a cell of several paragraphs is selected on the pages, as one paragraph's open for typing.
            var cell = outline.Paragraphs[paragraph].Cell;
            var last = outline.Paragraphs.Last(_ => _.Cell == cell).Ordinal;
            if (last != paragraph)
            {
                await SelectAsync(new(paragraph, 0, last, outline.Paragraphs[last].Length), target.Page);
                return;
            }

            length = outline.Paragraphs[paragraph].Length;
        }

        await ResumeAsync(paragraph, 0, length, target.Page);
    }

    // The first paragraph of the cell a move lands in, or null where there is none.
    int? CellTo(int from, EditCell here, string move)
    {
        var cells = outline.Paragraphs
            .Where(_ => _.Cell is { } cell && cell.Table == here.Table)
            .Select(_ => (_.Ordinal, Cell: _.Cell!.Value))
            .ToList();
        var row = cells.Where(_ => _.Cell.Row == here.Row).ToList();
        var column = cells.Where(_ => _.Cell.Column == here.Column).ToList();
        var wanted = move switch
        {
            "next" => cells.Where(_ => _.Ordinal > from && _.Cell != here).Select(_ => (EditCell?) _.Cell).FirstOrDefault(),
            "previous" => cells.Where(_ => _.Ordinal < from && _.Cell != here).Select(_ => (EditCell?) _.Cell).LastOrDefault(),
            "row-start" => row.MinBy(_ => _.Cell.Column).Cell,
            "row-end" => row.MaxBy(_ => _.Cell.Column).Cell,
            "column-top" => column.MinBy(_ => _.Cell.Row).Cell,
            "column-bottom" => column.MaxBy(_ => _.Cell.Row).Cell,
            _ => null
        };
        if (wanted is not { } cell)
        {
            return null;
        }

        return cells.First(_ => _.Cell == cell).Ordinal;
    }

    // Word's Alt+Shift+Up and Alt+Shift+Down (WordProbe E-96, L-24): the paragraph past its neighbour.
    internal async Task MoveParagraphAsync(bool up)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.MoveParagraph(_, target.Paragraph, target.Offset, up, options));
    }

    // Word's Ctrl+Home and Ctrl+End (WordProbe N-11): the start or the end of the story the caret is in —
    // the document's from a cell too, a header's in a header.
    internal async Task StoryEndAsync(bool end)
    {
        if (await RequireAsync() is not { } target ||
            target.Paragraph >= outline.Paragraphs.Count)
        {
            return;
        }

        // A story is a part's: one header's paragraphs, not every header's.
        var root = outline.Paragraphs[target.Paragraph].Root;
        var story = outline.Paragraphs.Where(_ => _.Root == root).ToList();
        var paragraph = story[0];
        var offset = 0;
        if (end)
        {
            paragraph = story[^1];
            offset = paragraph.Length;
        }

        // Going somewhere is not where the last edit left the reader, which redo puts back.
        placingAfter = false;
        await ResumeAsync(paragraph.Ordinal, offset, page: target.Page);
    }

    // Headers, footers and footnotes. A header or footer is opened for typing, made if the section
    // has none; a footnote is put at the caret and its note opened.
    internal async Task EditHeaderAsync(bool footer)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.EditHeader(_, target.Paragraph, footer, options));
    }

    internal async Task InsertFootnoteAsync()
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.InsertFootnote(_, target.Paragraph, target.Offset, options));
    }

    internal async Task InsertEndnoteAsync()
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.InsertEndnote(_, target.Paragraph, target.Offset, options));
    }

    // Fields and the table of contents. A page number and a date go in at the caret; a table of
    // contents goes in before the caret's paragraph, and updates in place, and either way the pages
    // its entries name are read off the edited file laid out — which only this side of the edit
    // knows — before the edit is handed in, so it is one step to undo.

    internal async Task InsertPageNumberAsync(bool total)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await InsertAsync(target, (_, paragraph, offset, options) => DocumentEditor.InsertPageNumber(_, paragraph, offset, total, options));
    }

    // Dates of the kinds Word's Date and Time dialog offers (not read off the dialog itself), each
    // spelt alike by Word's \@ switch and .NET's custom formats. A 12-hour time is left out: Word's
    // switch writes am/pm where .NET writes tt.
    internal static readonly string[] DateFormats =
    [
        "d/MM/yyyy",
        "dddd, d MMMM yyyy",
        "d MMMM yyyy",
        "d/MM/yy",
        "yyyy-MM-dd",
        "d-MMM-yy",
        "d.MM.yyyy",
        "MMMM yy",
        "MMM-yy",
        "HH:mm"
    ];

    internal async Task<DateTime> ReaderDateAsync() =>
        (await ReaderClockAsync()).DateTime;

    // The browser's spelling of a date, asked for once: it does not change while the page is open.
    CultureInfo? browserDates;
    bool browserDatesRead;

    // The culture dates are spelt in, or null for Word's list alone: the host's, else the runtime's,
    // else — on a runtime with no culture data — the reader's browser's.
    internal async Task<CultureInfo?> DateCultureAsync()
    {
        if (Culture is { } given)
        {
            if (given.Name.Length == 0)
            {
                return null;
            }

            return given;
        }

        if (CultureInfo.CurrentCulture.Name.Length > 0)
        {
            return CultureInfo.CurrentCulture;
        }

        if (!browserDatesRead &&
            handle != null)
        {
            browserDatesRead = true;
            try
            {
                browserDates = (await handle.ReaderDatesAsync())?.ToCulture();
            }
            catch (JSException)
            {
                // A browser whose Intl cannot answer leaves Word's list.
            }
        }

        return browserDates;
    }

    // The first of the formats a culture offers: its own short date, as Word's Alt+Shift+D writes the
    // language's.
    internal async Task InsertShortDateAsync() =>
        await InsertDateAsync(MorphEditor.DateFormatsFor(await DateCultureAsync())[0], true);

    internal async Task InsertDateAsync(string format, bool update)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        // Spelt in the reader's culture, as the dialog showed it.
        var now = await ReaderDateAsync();
        var culture = await DateCultureAsync() ?? CultureInfo.InvariantCulture;
        await InsertAsync(target, (_, paragraph, offset, options) => DocumentEditor.InsertDate(_, paragraph, offset, format, now, update, options, culture));
    }

    internal async Task InsertTimeAsync()
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        var now = await ReaderDateAsync();
        await InsertAsync(target, (_, paragraph, offset, options) => DocumentEditor.InsertTime(_, paragraph, offset, now, options));
    }

    internal async Task InsertContentsAsync()
    {
        if (await RequireAsync("Click in the document where the table of contents is to go.") is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) =>
        {
            var inserted = DocumentEditor.InsertContents(_, target.Paragraph, target.Offset, options);
            return inserted with
            {
                Document = Paginated(inserted.Document)
            };
        });
    }

    internal async Task UpdateContentsAsync()
    {
        if (!editOpen ||
            !CanWrite)
        {
            return;
        }

        await SettledAsync();
        await HandInFirstAsync();
        if (sourceBytes is not { } bytes ||
            !DocumentEditor.HasContents(bytes))
        {
            editNote = "The document has no table of contents.";
            StateHasChanged();
            return;
        }

        var options = await EditOptionsAsync();
        await ReviseAsync(_ => Paginated(DocumentEditor.UpdateContents(_, options)), relayout: true, () => activeKey);
    }

    // The table of contents' pages, from the file laid out as it now is. The page is its place in the
    // document, counted from 1: a section that numbers its pages afresh is not followed.
    byte[] Paginated(byte[] docx)
    {
        using var laidOut = PagedDocument.Open(docx, InputFormat.Docx, fontDirectory!, traceSources: true);
        var map = laidOut.Edits(DocumentOutline.Read(docx));
        return DocumentEditor.SetContentsPages(docx, _ => map.Blocks(_) is [var first, ..] ? first.Page + 1 : null);
    }

    // A section's page: margins, which way up, the paper, and breaks between sections. They act on the
    // section the caret is in.

    // Word's margin presets, in twips: top, right, bottom, left.
    internal static readonly (string Name, int Top, int Right, int Bottom, int Left)[] MarginPresets =
    [
        ("Normal", 1440, 1440, 1440, 1440),
        ("Narrow", 720, 720, 720, 720),
        ("Moderate", 1440, 1080, 1440, 1080),
        ("Wide", 1440, 2880, 1440, 2880)
    ];

    // Word's paper sizes, upright, in twips.
    internal static readonly (string Name, int Width, int Height)[] PaperSizes =
    [
        ("Letter", 12240, 15840),
        ("Legal", 12240, 20160),
        ("Executive", 10440, 15120),
        ("A3", 16838, 23811),
        ("A4", 11906, 16838),
        ("A5", 8391, 11906)
    ];

    byte[]? pageBytes;
    int pageParagraph = -1;

    // The page of the section the caret is in, read once for each file and paragraph.
    internal PageSetup? CurrentPage
    {
        get
        {
            var paragraph = session?.Paragraph.Ordinal ?? caretParagraph ?? 0;
            if (sourceBytes is not { } bytes ||
                !IsWord)
            {
                return null;
            }

            if (!ReferenceEquals(bytes, pageBytes) ||
                paragraph != pageParagraph)
            {
                pageBytes = bytes;
                pageParagraph = paragraph;
                try
                {
                    field = DocumentEditor.PageSetupOf(bytes, paragraph);
                }
                catch (Exception)
                {
                    field = null;
                }
            }

            return field;
        }
    }

    internal async Task SetMarginsAsync(int top, int right, int bottom, int left)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetMargins(_, target.Paragraph, top, right, bottom, left, options));
    }

    internal async Task SetOrientationAsync(bool landscape)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetOrientation(_, target.Paragraph, landscape, options));
    }

    internal async Task SetColumnsAsync(int count, bool lineBetween)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetColumns(_, target.Paragraph, count, lineBetween, options));
    }

    internal async Task SetPaperSizeAsync(int width, int height)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetPaperSize(_, target.Paragraph, width, height, options));
    }

    internal async Task InsertSectionBreakAsync(bool continuous)
    {
        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.InsertSectionBreak(_, target.Paragraph, target.Offset, continuous, options));
    }

    // A picture sized: the one selected, or the one just before the caret.
    const string pictureNote = "Click a picture first.";

    internal async Task ResizePictureAsync(double width, double height)
    {
        if (await RequireAsync(pictureNote) is not { } target)
        {
            return;
        }

        var (paragraph, offset) = PictureAt(target);
        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.ResizePicture(_, paragraph, offset, width, height, options));
    }

    // Back to the size its image was made for, as when it was put in.
    internal async Task ResetPictureAsync()
    {
        if (await RequireAsync(pictureNote) is not { } target ||
            sourceBytes is not { } bytes)
        {
            return;
        }

        var (paragraph, offset) = PictureAt(target);
        if (DocumentEditor.PictureData(bytes, paragraph, offset) is not var (data, _) ||
            Picture(data, "") is not { } natural)
        {
            editNote = "That picture's size could not be read.";
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.ResizePicture(_, paragraph, offset, natural.WidthPoints, natural.HeightPoints, options));
    }

    static (int Paragraph, int Offset) PictureAt(EditTarget target)
    {
        if (target is {HasSelection: true, StartParagraph: >= 0})
        {
            return (target.StartParagraph, target.StartOffset);
        }

        return (target.Paragraph, Math.Max(0, target.Offset - 1));
    }

    // A table's look and its cells: borders, shading, merging and splitting, widths. They act on the
    // table the caret is in, and shading and merging on the cells from where a selection starts to
    // where it ends.

    // Word's border widths, in eighths of a point.
    internal static readonly (int Size, string Name)[] BorderSizes = [(4, "½ pt"), (8, "1 pt"), (12, "1½ pt"), (18, "2¼ pt"), (24, "3 pt")];

    internal int BorderSize { get; set; } = 4;

    internal string LastShading { get; set; } = "D9D9D9";

    const string tableNote = "Click in a table first.";

    internal async Task SetTableBordersAsync(BorderPreset preset)
    {
        if (await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetTableBorders(_, target.Paragraph, preset, BorderSize, options));
    }

    // Pictures: a floating one selected on the page (the script frames it, and says which), or an
    // inline one selected in the paragraph being typed — a selection of the one place it is.
    (int Paragraph, int Offset)? floatingPicture;

    // The paragraph being typed has a picture selected, alone: the script says so as it comes and goes,
    // and the script's target says which, when a command asks.
    bool inlinePicture;

    internal bool PictureSelected => floatingPicture != null || inlinePicture;

    internal bool FloatingPictureSelected => floatingPicture != null;

    // What Merge Cells needs: a selection on the pages from one paragraph to another. It is not told apart
    // from two paragraphs of one cell, which only the file could say.
    internal bool SpansParagraphs => FromSelection() is { } target &&
                                     target.First != target.Last;

    /// <summary>Called from JavaScript when a floating picture is selected on a page, or none is (-1).</summary>
    [JSInvokable]
    public Task OnPictureSelected(int paragraph, int offset) =>
        InvokeAsync(() =>
        {
            floatingPicture = paragraph >= 0 ? (paragraph, offset) : null;
            StateHasChanged();
        });

    /// <summary>
    /// Called from JavaScript when a picture comes to be selected alone in the paragraph being typed, or
    /// stops being: only then, never as the caret moves.
    /// </summary>
    [JSInvokable]
    public Task OnEditPicture(bool selected) =>
        InvokeAsync(() =>
        {
            inlinePicture = selected;
            StateHasChanged();
        });

    bool typedSelection;

    // Text selected in the paragraph open for typing, rather than a caret.
    internal bool TypedSelection => session != null && typedSelection;

    /// <summary>
    /// Called from JavaScript when text comes to be selected in the paragraph being typed, or stops
    /// being: only then, never as the selection grows or the caret moves.
    /// </summary>
    [JSInvokable]
    public Task OnEditSelected(bool selected) =>
        InvokeAsync(() =>
        {
            if (typedSelection == selected)
            {
                return;
            }

            typedSelection = selected;
            StateHasChanged();
        });

    /// <summary>Called from JavaScript when Delete or Backspace is pressed with a floating picture selected.</summary>
    [JSInvokable]
    public Task OnPictureDelete(int paragraph, int offset) =>
        InvokeAsync(async () =>
        {
            if (!editOpen ||
                !CanWrite)
            {
                return;
            }

            // The picture named is one of the file being replaced.
            if (revising)
            {
                Busy();
                return;
            }

            // Undone, the caret goes back where it was: the picture's own place is not one it can take.
            beforeEdit = null;
            var options = await EditOptionsAsync();
            if (await ReviseAsync(_ => DocumentEditor.DeletePicture(_, paragraph, offset, options), relayout: true, () => activeKey))
            {
                floatingPicture = null;
            }

            StateHasChanged();
        });

    /// <summary>Called from JavaScript when an arrow key nudges a floating picture: by how far, in points.</summary>
    [JSInvokable]
    public Task OnPictureNudge(int paragraph, int offset, double right, double down) =>
        MovePictureAsync(paragraph, offset, right, down, Nudged(right, down));

    /// <summary>Called from JavaScript when a floating picture has been dragged by its body: by how far, in points.</summary>
    [JSInvokable]
    public Task OnPictureMove(int paragraph, int offset, double right, double down) =>
        MovePictureAsync(paragraph, offset, right, down, "Move Object");

    // Word's names for a picture moved by an arrow key (WordProbe U-02j: Right is Draw Nudge Right) and by
    // a drag (I-15: Move Object).
    static string Nudged(double right, double down)
    {
        if (right > 0)
        {
            return "Draw Nudge Right";
        }

        if (right < 0)
        {
            return "Draw Nudge Left";
        }

        if (down < 0)
        {
            return "Draw Nudge Up";
        }

        return "Draw Nudge Down";
    }

    Task MovePictureAsync(int paragraph, int offset, double right, double down, string name) =>
        InvokeAsync(async () =>
        {
            if (!editOpen ||
                !CanWrite)
            {
                return;
            }

            // The picture named is one of the file being replaced.
            if (revising)
            {
                Busy();
                return;
            }

            beforeEdit = null;
            var options = await EditOptionsAsync();
            editLabel = name;
            await ReviseAsync(_ => DocumentEditor.NudgePicture(_, paragraph, offset, right, down, options), relayout: true, () => activeKey);
            StateHasChanged();
        });

    /// <summary>
    /// Called from JavaScript when a floating picture is dragged with Ctrl held: a copy of it is left
    /// moved by as much, in points, and the picture stays (<see cref="DocumentEditor.DuplicatePicture"/>).
    /// </summary>
    [JSInvokable]
    public Task OnPictureDuplicate(int paragraph, int offset, double right, double down) =>
        InvokeAsync(async () =>
        {
            if (!editOpen ||
                !CanWrite)
            {
                return;
            }

            // The picture named is one of the file being replaced.
            if (revising)
            {
                Busy();
                return;
            }

            beforeEdit = null;
            var options = await EditOptionsAsync();
            editLabel = "Duplicate";
            if (await ReviseAsync(_ => DocumentEditor.DuplicatePicture(_, paragraph, offset, right, down, options), relayout: true, () => activeKey))
            {
                // The copy is the one selected, as Word's is; it stands where the picture did, which moves on.
                floatingPicture = (paragraph, offset);
            }

            StateHasChanged();
        });

    /// <summary>Called from JavaScript when a floating picture's corner has sized it: its size in points.</summary>
    [JSInvokable]
    public Task OnPictureResize(int paragraph, int offset, double width, double height) =>
        InvokeAsync(async () =>
        {
            if (!editOpen ||
                !CanWrite)
            {
                return;
            }

            // The picture named is one of the file being replaced.
            if (revising)
            {
                Busy();
                return;
            }

            beforeEdit = null;
            var options = await EditOptionsAsync();
            await ReviseAsync(_ => DocumentEditor.ResizePicture(_, paragraph, offset, width, height, options), relayout: true, () => activeKey);
            StateHasChanged();
        });

    // The picture Wrap Text acts on: the floating one selected, or the inline one the open paragraph
    // has selected — one place wide, by the places the script names. Not by the selection's positions
    // in the file: a picture takes no position there, and one that ends its paragraph has no text after
    // it for its start to be found at, so it would read as nothing selected.
    async Task<(int Paragraph, int Offset)?> PictureTargetAsync()
    {
        if (floatingPicture is { } floating)
        {
            return floating;
        }

        if (await TargetAsync() is {StartParagraph: >= 0} target &&
            target.StartParagraph == target.Paragraph &&
            target.Offset - target.StartOffset == 1 &&
            sourceBytes is { } bytes &&
            DocumentEditor.PictureWrapOf(bytes, target.Paragraph, target.StartOffset) != null)
        {
            return (target.Paragraph, target.StartOffset);
        }

        return null;
    }

    internal PictureWrap? CurrentWrap
    {
        get
        {
            if (floatingPicture is { } floating &&
                sourceBytes is { } bytes)
            {
                return DocumentEditor.PictureWrapOf(bytes, floating.Paragraph, floating.Offset);
            }

            return null;
        }
    }

    internal async Task WrapPictureAsync(PictureWrap wrap)
    {
        if (!editOpen ||
            !CanWrite)
        {
            return;
        }

        // Only an inline picture's target is asked of the script, and only that says where undo goes back
        // to: a place left from an earlier command, or from a picture not found, is no undo step's.
        await SettledAsync();
        beforeEdit = null;
        if (await PictureTargetAsync() is not var (paragraph, offset))
        {
            beforeEdit = null;
            editNote = "Select a picture first.";
            StateHasChanged();
            return;
        }

        // The floating picture stays selected until the wrap is made: one refused is still there to try again.
        var options = await EditOptionsAsync();
        if (await ReviseAsync(_ => DocumentEditor.SetPictureWrap(_, paragraph, offset, wrap, options), relayout: true, () => activeKey))
        {
            floatingPicture = null;
        }
    }

    // Home > Format Painter: pressed, it picks up the formatting where the caret is and hands in what
    // was typed; the next text selected on the pages is painted with it, and the painter is off again.
    // Pressed again, it is off without painting.
    FormatCopy? painter;

    internal bool Painting => painter != null;

    internal async Task FormatPainterAsync()
    {
        if (painter != null)
        {
            painter = null;
            if (handle != null)
            {
                await handle.SetPaintingAsync(false);
            }

            return;
        }

        if (await RequireAsync() is not { } target ||
            sourceBytes is not { } bytes)
        {
            return;
        }

        var at = target.Start;
        if (at == null &&
            target.Paragraph < outline.Paragraphs.Count)
        {
            // The character before the caret, as Word reads the formatting at it.
            at = outline.Paragraphs[target.Paragraph].PositionAt(Math.Max(target.Offset - 1, 0), ending: false);
        }

        painter = DocumentEditor.CopyFormat(bytes, target.StartParagraph >= 0 ? target.StartParagraph : target.Paragraph, at);

        // Picked up, not an edit: where the caret was is no undo step's.
        beforeEdit = null;
        editNote = "Select the text to paint.";
        if (handle != null)
        {
            await handle.SetPaintingAsync(true);
        }
    }

    /// <summary>Called from JavaScript with the text selected on the pages while Format Painter is on.</summary>
    [JSInvokable]
    public Task OnPaint(int[] range) =>
        InvokeAsync(async () =>
        {
            if (painter is not { } copy ||
                !editOpen ||
                !CanWrite)
            {
                return;
            }

            // The text named is on the pages being replaced.
            if (revising)
            {
                Busy();
                return;
            }

            painter = null;
            editNote = null;
            selection = range.Length == 4 ? range : [];
            if (FromSelection() is not {Start: { } start, End: { } end} target)
            {
                StateHasChanged();
                return;
            }

            // The paragraphs the selection takes whole, which take the paragraph's formatting too.
            var whole = target.Paragraphs
                .Where(_ => _ < outline.Paragraphs.Count &&
                            (_ != target.First || outline.Paragraphs[_].OffsetOf(start) == 0) &&
                            (_ != target.Last || outline.Paragraphs[_].OffsetOf(end) == outline.Paragraphs[_].Length))
                .ToList();

            // Undone, the text painted is selected again.
            beforeEdit = PlaceOf(target);
            var options = await EditOptionsAsync();
            await ReviseAsync(_ => DocumentEditor.PasteFormat(_, start, end, whole, copy, options), relayout: true, () => activeKey);
            StateHasChanged();
        });

    // Home > Borders and Shading, on the caret's paragraph or the paragraphs selected; the width and
    // the colour are the Table tab's, so the last chosen is the next drawn in either.
    internal ParagraphBorder LastParagraphBorder { get; set; } = ParagraphBorder.Bottom;

    internal async Task BorderParagraphsAsync(ParagraphBorder border)
    {
        if (border != ParagraphBorder.None)
        {
            LastParagraphBorder = border;
        }

        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetParagraphBorders(_, target.Paragraphs, border, BorderSize, options));
    }

    internal async Task ShadeParagraphsAsync(string? fill)
    {
        if (fill != null)
        {
            LastShading = fill;
        }

        if (await RequireAsync() is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetParagraphShading(_, target.Paragraphs, fill, options));
    }

    internal async Task ShadeCellsAsync(string? fill)
    {
        if (fill != null)
        {
            LastShading = fill;
        }

        if (await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        var (first, last) = Cells(target);
        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.ShadeCells(_, first, last, fill, options));
    }

    internal async Task MergeCellsAsync()
    {
        if (await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        var (first, last) = Cells(target);
        await EditAtAsync((_, options) => DocumentEditor.MergeCells(_, first, last, options));
    }

    internal async Task SplitCellAsync(int columns, int rows)
    {
        if (await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        await EditAtAsync((_, options) => DocumentEditor.SplitCell(_, target.Paragraph, columns, rows, options));
    }

    // A width in centimetres, as the ribbon takes it: 567 twips to the centimetre.
    internal async Task SetColumnWidthAsync(double centimetres)
    {
        if (centimetres <= 0 ||
            await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        var twips = (int) Math.Round(centimetres * 1440 / 2.54);
        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.SetColumnWidth(_, target.Paragraph, twips, options));
    }

    internal async Task DistributeColumnsAsync()
    {
        if (await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.DistributeColumns(_, target.Paragraph, options));
    }

    internal async Task FitTableAsync(TableFit fit)
    {
        if (await RequireAsync(tableNote) is not { } target)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.FitTable(_, target.Paragraph, fit, options));
    }

    // Where a selection of cells starts and ends, in paragraphs; with none, the caret's cell.
    static (int First, int Last) Cells(EditTarget target)
    {
        if (target is
            {
                HasSelection: true,
                StartParagraph: >= 0
            })
        {
            return (Math.Min(target.StartParagraph, target.Paragraph), Math.Max(target.StartParagraph, target.Paragraph));
        }

        if (target.First != target.Last)
        {
            return (target.First, target.Last);
        }

        return (target.Paragraph, target.Paragraph);
    }

    // Where a picture goes is taken when the reader asks for one, before the file picker opens: by the
    // time a file is picked, focus has been elsewhere.
    Task<EditTarget?>? pictureTarget;

    internal void BeginPicture() =>
        pictureTarget = TargetAsync();

    internal async Task InsertPictureAsync(InputFileChangeEventArgs args)
    {
        var target = pictureTarget is { } pending ? await pending : await TargetAsync();
        pictureTarget = null;
        if (!editOpen ||
            !CanWrite)
        {
            return;
        }

        if (target == null)
        {
            editNote = "Click in the document where the picture is to go.";
            return;
        }

        try
        {
            await using var stream = args.File.OpenReadStream(MaxFileSize);
            using var memory = new MemoryStream();
            await stream.CopyToAsync(memory, lifetime.Token);
            var bytes = memory.ToArray();
            if (Picture(bytes, args.File.Name) is not { } picture)
            {
                editNote = $"'{args.File.Name}' is not a picture this can put in a document: choose a PNG, JPEG, GIF or BMP.";
                return;
            }

            await InsertAsync(target, (_, paragraph, offset, options) => DocumentEditor.InsertPicture(_, paragraph, offset, picture, options));
        }
        catch (IOException exception)
        {
            ReportError($"Could not read '{args.File.Name}'", exception);
        }
    }

    // A picture's size is its pixels at the resolution it says it was made for, 96 DPI when it says
    // none — as Word sizes a picture it inserts.
    static NewPicture? Picture(byte[] bytes, string name)
    {
        ImageInfo info;
        try
        {
            info = Image.Identify(bytes);
        }
        catch (Exception exception)
            when (exception is
                      UnknownImageFormatException or
                      InvalidImageContentException or
                      NotSupportedException)
        {
            return null;
        }

        if (info.Metadata.DecodedImageFormat?.DefaultMimeType is not ("image/png" or "image/jpeg" or "image/gif" or "image/bmp") ||
            info.Width <= 0 ||
            info.Height <= 0)
        {
            return null;
        }

        var dpiX = Dpi(info.Metadata.HorizontalResolution, info.Metadata.ResolutionUnits);
        var dpiY = Dpi(info.Metadata.VerticalResolution, info.Metadata.ResolutionUnits);
        return new(
            bytes,
            info.Metadata.DecodedImageFormat.DefaultMimeType,
            info.Width * 72d / dpiX,
            info.Height * 72d / dpiY,
            Path.GetFileNameWithoutExtension(name));

        static double Dpi(double resolution, PixelResolutionUnit unit)
        {
            var dpi = unit switch
            {
                PixelResolutionUnit.PixelsPerInch => resolution,
                PixelResolutionUnit.PixelsPerCentimeter => resolution * 2.54,
                PixelResolutionUnit.PixelsPerMeter => resolution * 0.0254,
                _ => 0
            };
            if (dpi is < 24 or > 2400)
            {
                return 96;
            }

            return dpi;
        }
    }

    // Links: the dialog asks for the address, so the place is taken when it opens.
    internal EditTarget? linkTarget;

    /// <summary>The place the link dialog was opened at is in a link: the dialog then offers to remove it.</summary>
    internal bool LinkInLink { get; private set; }

    internal async Task<bool> BeginLinkAsync()
    {
        // With nothing selected the link is put in at the caret, its text asked for with its address,
        // as Word's Insert Link does.
        if (await RequireAsync("Put the caret where the link goes, or select the text to make one.") is not { } target)
        {
            return false;
        }

        linkTarget = target;
        LinkInLink = TargetInLink(target);
        ExistingLink = LinkInLink ? LinkAt(target) : null;
        return true;
    }

    /// <summary>The address of the link the dialog was opened in, which it starts from; null outside one.</summary>
    internal string? ExistingLink { get; private set; }

    // The address of the link a target's caret stands in, as the pages drew it.
    string? LinkAt(EditTarget target)
    {
        var paragraph = target.HasSelection ? target.StartParagraph : target.Paragraph;
        var offset = target.HasSelection ? target.StartOffset + 1 : target.Offset;
        if (paragraph < 0 ||
            paragraph >= outline.Paragraphs.Count)
        {
            return null;
        }

        return LinkAt(outline.Paragraphs[paragraph], offset);
    }

    // The address of the link the character before a place in a paragraph is — or the one after it, at
    // the paragraph's start — as the pages drew it; null for text in none.
    string? LinkAt(EditParagraph paragraph, int offset)
    {
        var at = 0;
        foreach (var unit in paragraph.Units)
        {
            var span = unit.Editable ? unit.Text.Length : 1;
            if (offset <= at + span &&
                (offset > at || at == 0))
            {
                if (unit.Linked)
                {
                    return editMap.Link(unit.Run);
                }

                return null;
            }

            at += span;
        }

        return null;
    }

    // The address of the link the caret stands in, where the paragraph was opened (CaretInLink).
    internal string? CaretLink
    {
        get
        {
            if (CurrentParagraph is { } paragraph)
            {
                return LinkAt(paragraph, caretOffset);
            }

            return null;
        }
    }

    // A link followed — from the right-click menu, or a Ctrl+click: a bookmark's in the document, where
    // the caret goes (the paragraph being typed handed in first); any other address the script opens in
    // a new tab, if it is a web or mail address.
    internal async Task FollowLinkAsync(string address)
    {
        if (address.StartsWith('#'))
        {
            await HandInFirstAsync();
            await SettledAsync();
            await GoToBookmarkAsync(address[1..]);
            return;
        }

        if (handle is { } viewer)
        {
            await viewer.OpenLinkAsync(address);
        }
    }

    // Word's Copy Hyperlink: the address on the clipboard.
    internal async Task CopyLinkAsync(string address)
    {
        if (handle is { } viewer)
        {
            await viewer.CopyTextAsync(address);
        }
    }

    // Whether a target's caret stands in a link — the text selected, where there is some, by its start.
    bool TargetInLink(EditTarget target)
    {
        var paragraph = target.HasSelection ? target.StartParagraph : target.Paragraph;
        var offset = target.HasSelection ? target.StartOffset + 1 : target.Offset;
        if (paragraph < 0 ||
            paragraph >= outline.Paragraphs.Count)
        {
            return false;
        }

        return LinkedAt(outline.Paragraphs[paragraph], offset);
    }

    internal Task LinkAsync(string address)
    {
        if (linkTarget is not
            {
                Start: { } start,
                End: { } end
            } target)
        {
            return Task.CompletedTask;
        }

        linkTarget = null;
        var uri = LinkAddress(address);
        return EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.Link(_, start, end, uri, options));
    }

    /// <summary>Puts <paramref name="text"/> in at the caret the link dialog was opened at, linked.</summary>
    internal Task LinkTextAsync(string text, string address)
    {
        if (linkTarget is not { } target)
        {
            return Task.CompletedTask;
        }

        linkTarget = null;
        return InsertLinkAsync(target, text, LinkAddress(address));
    }

    // The caret is left after the link's text, as Word leaves it.
    async Task InsertLinkAsync(EditTarget target, string text, string uri)
    {
        var options = await EditOptionsAsync();
        if (await ReviseAsync(_ => DocumentEditor.InsertLink(_, target.Paragraph, target.Offset, text, uri, options), relayout: true, () => activeKey) &&
            target.Typing)
        {
            await ResumeAsync(target.Paragraph, target.Offset + text.Length, page: target.Page);
        }
    }

    // An address as typed, made one: a bare host is a web address, a #name a bookmark.
    static string LinkAddress(string address)
    {
        if (!address.StartsWith('#') &&
            !address.Contains("://", StringComparison.Ordinal) &&
            !address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
        {
            return $"https://{address}";
        }

        return address;
    }

    internal async Task UnlinkAsync()
    {
        var target = linkTarget ?? await RequireAsync();
        linkTarget = null;
        if (target == null)
        {
            return;
        }

        // The ribbon greys Remove link out by the paragraph, which is all it can know as the caret
        // moves; pressed with the caret beside the link rather than in it, the paragraph stays open.
        if (!target.HasSelection &&
            !TargetInLink(target))
        {
            editNote = "Click in the link to remove it.";
            StateHasChanged();
            if (target.Typing)
            {
                await ResumeAsync(target.Paragraph, target.Offset);
            }

            return;
        }

        var start = target.Start ?? CaretPosition(target);
        var end = target.End ?? start;
        if (start is not { } from ||
            end is not { } to)
        {
            return;
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.Unlink(_, from, to, options));
    }

    SourcePosition? CaretPosition(EditTarget target)
    {
        if (target.Paragraph >= outline.Paragraphs.Count)
        {
            return null;
        }

        var paragraph = outline.Paragraphs[target.Paragraph];
        return paragraph.PositionAt(target.Offset, ending: true) ?? paragraph.PositionAt(target.Offset, ending: false);
    }

    // Find and replace

    internal Task OpenReplaceAsync()
    {
        replaceOpen = true;
        focusReplace = !string.IsNullOrWhiteSpace(findQuery);
        replaceNote = null;
        return OpenFindAsync();
    }

    void OnReplaceInput(ChangeEventArgs args) =>
        replaceText = args.Value as string ?? "";

    Task OnReplaceKeyDownAsync(KeyboardEventArgs args)
    {
        switch (args.Key)
        {
            case "Enter":
                return ReplaceOneAsync();
            case "Escape":
                return CloseFindAsync();
        }

        return Task.CompletedTask;
    }

    // A match as a stretch of one paragraph; null for one that runs on from one paragraph to the next.
    TextRange? RangeOf(TextMatch match)
    {
        if (match.Length <= 0 ||
            Place(reviewMap.Before(match.Page, match.Start)) is not var (first, from) ||
            Place(reviewMap.After(match.Page, match.Start + match.Length - 1)) is not var (last, to) ||
            first.Ordinal != last.Ordinal ||
            to <= from)
        {
            return null;
        }

        return new(first.Ordinal, from, to);
    }

    async Task ReplaceOneAsync()
    {
        if (!CanWrite ||
            matches.Count == 0)
        {
            return;
        }

        if (revising)
        {
            Busy();
            return;
        }

        var current = Math.Clamp(currentMatch, 0, matches.Count - 1);
        var chosen = matches[current];
        var was = RangeOf(chosen);
        handedIn = null;
        if (await HandInFirstAsync())
        {
            // The hand-in laid the pages out again and found the matches afresh, from the first on the
            // page: the match the reader had is found again where what was typed moved it — on the page
            // it was on, for a header's, which matches on every page.
            current = -1;
            if (was is { } old &&
                Moved(old.Paragraph, old.From) is var (paragraph, from))
            {
                var found = Enumerable.Range(0, matches.Count)
                    .Where(_ => RangeOf(matches[_]) is { } candidate &&
                                candidate.Paragraph == paragraph &&
                                candidate.From == from)
                    .ToList();
                current = found.Where(_ => matches[_].Page == chosen.Page).DefaultIfEmpty(found.DefaultIfEmpty(-1).First()).First();
            }

            if (current < 0)
            {
                replaceNote = "What was typed moved the match: Replace again to replace the one now chosen.";
                if (handle is { } shown)
                {
                    await PushFindAsync(shown);
                }

                return;
            }

            currentMatch = current;
        }

        if (RangeOf(matches[current]) is not { } range)
        {
            replaceNote = "That match runs from one paragraph into the next, and is left as it is.";
            await StepMatchAsync(1);
            return;
        }

        var text = replaceText;
        var replaced = matches[current];
        var options = await EditOptionsAsync();
        if (await ReviseAsync(_ => DocumentEditor.Replace(_, [range], text, options), relayout: true, () => activeKey))
        {
            replaceNote = null;

            // On to the first match after what was put in, as Word's Replace goes: the text put in
            // can match itself — "e" replaced with "E", the case not matched — and is not found again.
            var after = replaced.Start + text.Length;
            currentMatch = -1;
            for (var index = 0; index < matches.Count; index++)
            {
                var match = matches[index];
                if (match.Page > replaced.Page ||
                    (match.Page == replaced.Page &&
                     match.Start >= after))
                {
                    currentMatch = index;
                    break;
                }
            }

            if (currentMatch < 0 &&
                matches.Count > 0)
            {
                currentMatch = 0;
            }

            if (handle is { } viewer)
            {
                await PushFindAsync(viewer);
            }
        }
    }

    async Task ReplaceAllAsync()
    {
        if (!CanWrite ||
            matches.Count == 0)
        {
            return;
        }

        if (revising)
        {
            Busy();
            return;
        }

        await HandInFirstAsync();
        // A header, a footer or a repeated table header row is drawn on every page it is on, so one
        // match in it is found once per page: replaced once.
        var ranges = matches.Select(RangeOf).OfType<TextRange>().Distinct().ToList();
        var skipped = matches.Count(_ => RangeOf(_) is null);
        if (ranges.Count == 0)
        {
            replaceNote = "Every match runs from one paragraph into the next, and none was replaced.";
            return;
        }

        var text = replaceText;
        var options = await EditOptionsAsync();
        if (await ReviseAsync(_ => DocumentEditor.Replace(_, ranges, text, options), relayout: true, () => activeKey))
        {
            replaceNote = $"Replaced {ranges.Count}{(ranges.Count == TextSearch.MaxMatches ? "+" : "")}";
            if (skipped > 0)
            {
                replaceNote += $"; {skipped} running across paragraphs left as they were";
            }
        }
    }

    const string bodyOnly = "Comments go on the body's text, not a header's, a footer's or a note's.";

    // Whether a place is in the body, where comments are anchored; one the pages could not place is
    // taken as in it.
    bool InBody(SourcePosition? place) =>
        place is not { } known ||
        outline.ParagraphOf(known.Run)?.Part is null or ReviewPart.Body;

    // Counting

    // The count of the document as it now is, and what it was counted from: the status bar asks at every
    // render, of which there is one for each page scrolled past, and the counting reads every word.
    (DocumentOutline Outline, EditMap Map, int Pages, DocumentCount Count)? counted;

    internal DocumentCount Count()
    {
        if (counted is { } kept &&
            ReferenceEquals(kept.Outline, outline) &&
            ReferenceEquals(kept.Map, editMap) &&
            kept.Pages == pageCount)
        {
            return kept.Count;
        }

        var count = CountDocument();
        counted = (outline, editMap, pageCount, count);
        return count;
    }

    DocumentCount CountDocument()
    {
        var words = 0;
        var characters = 0;
        var spaced = 0;
        var paragraphs = 0;
        var lines = 0;
        // The body's words, as Word's status bar counts them: not the headers', footers' or notes'.
        foreach (var paragraph in outline.Paragraphs.Where(_ => _.Part == ReviewPart.Body))
        {
            var text = new StringBuilder();
            foreach (var unit in paragraph.Units)
            {
                if (unit.Kind is EditUnitKind.Text or EditUnitKind.Field)
                {
                    text.Append(unit.Text);
                }
            }

            var counted = DocumentCount.Of(text.ToString());
            words += counted.Words;
            characters += counted.Characters;
            spaced += counted.CharactersWithSpaces;
            if (counted.Words > 0)
            {
                paragraphs++;
            }

            lines += editMap.Blocks(paragraph.Ordinal).Sum(_ => _.Lines.Count);
        }

        return new(words, characters, spaced, paragraphs, lines, pageCount);
    }

    // What is selected on the pages, counted: null when nothing is.
    // What is selected, counted as the document is: the paragraphs' own text, in the story the
    // selection is in. The pages' text would count a footer the stretch ran through, and more words
    // than the document has.
    internal DocumentCount? CountSelected()
    {
        if (selection.Length != 4 ||
            FromSelection() is not {StartParagraph: >= 0} target)
        {
            return null;
        }

        var text = new StringBuilder();
        for (var ordinal = target.StartParagraph; ordinal <= target.Paragraph; ordinal++)
        {
            if (ordinal >= outline.Paragraphs.Count)
            {
                break;
            }

            var paragraph = new StringBuilder();
            foreach (var unit in outline.Paragraphs[ordinal].Units)
            {
                paragraph.Append(unit.Editable ? unit.Text : " ");
            }

            var from = ordinal == target.StartParagraph ? Math.Clamp(target.StartOffset, 0, paragraph.Length) : 0;
            var to = ordinal == target.Paragraph ? Math.Clamp(target.Offset, from, paragraph.Length) : paragraph.Length;
            if (text.Length > 0)
            {
                text.Append('\n');
            }

            text.Append(paragraph, from, to - from);
        }

        return DocumentCount.Of(text.ToString());
    }

    // Saving and exporting

    internal async Task ExportAsync(OutputFormat format)
    {
        if (sourceInfo is not { } info ||
            fontDirectory is not { } fonts ||
            ConversionService.Find(format) is not { } output)
        {
            return;
        }

        await HandInAsync();
        if (sourceBytes is not { } bytes)
        {
            return;
        }

        try
        {
            BeginBusy($"Exporting {output.DisplayName}…");
            await Task.Delay(1, lifetime.Token);
            var payload = await Task.Run(() => ConversionService.BuildDownload(bytes, info.Format, format, new(), fonts, lifetime.Token), lifetime.Token);
            var name = Path.ChangeExtension(fileName ?? info.SampleFileName, payload.Extension);
            await Interop.DownloadAsync(name, payload.ContentType, payload.Bytes);
        }
        catch (OperationCanceledException)
        {
            // Disposed.
        }
        catch (Exception exception)
        {
            ReportError($"Could not export the {output.DisplayName}", exception);
        }
        finally
        {
            EndBusy();
            if (!disposed)
            {
                StateHasChanged();
            }
        }
    }

    // A new document

    internal async Task NewDocumentAsync()
    {
        await HandInAsync();
        try
        {
            BeginBusy("Starting a new document…");
            var bytes = await Http.GetByteArrayAsync(BlankAsset);
            var fonts = await FontStore.EnsureAsync(Http);
            await OpenAsync(bytes, $"Document{++untitled}.docx", fonts);
            if (editOpen &&
                outline.Paragraphs.Count > 0)
            {
                await ResumeAsync(0, 0);
            }
        }
        catch (Exception exception)
        {
            EndBusy();
            ReportError("Could not start a new document", exception);
        }
    }

    // Character formatting: what the Font group of the ribbon sets. It acts on the text selected, or
    // else on the word the caret is in, as Word's does; and the paragraph is open again afterwards
    // with the same text selected.

    // Word's font size list.
    internal static readonly double[] FontSizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

    internal static readonly string[] CommonFonts =
    [
        "Aptos", "Aptos Display", "Arial", "Calibri", "Calibri Light", "Cambria", "Candara", "Consolas", "Constantia",
        "Corbel", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana"
    ];

    // Word's standard colours, the row under its theme colours, and a row of greys.
    internal static readonly (string Hex, string Name)[] TextColors =
    [
        ("C00000", "Dark red"), ("FF0000", "Red"), ("FFC000", "Orange"), ("FFFF00", "Yellow"), ("92D050", "Light green"),
        ("00B050", "Green"), ("00B0F0", "Light blue"), ("0070C0", "Blue"), ("002060", "Dark blue"), ("7030A0", "Purple"),
        ("000000", "Black"), ("404040", "Dark grey"), ("7F7F7F", "Grey"), ("BFBFBF", "Light grey"), ("FFFFFF", "White")
    ];

    // Word's highlight colours, by the names the file writes them under.
    internal static readonly (string Value, string Hex, string Name)[] Highlights =
    [
        ("yellow", "FFFF00", "Yellow"), ("green", "00FF00", "Bright green"), ("cyan", "00FFFF", "Turquoise"),
        ("magenta", "FF00FF", "Pink"), ("blue", "0000FF", "Blue"), ("red", "FF0000", "Red"),
        ("darkBlue", "000080", "Dark blue"), ("darkCyan", "008080", "Teal"), ("darkGreen", "008000", "Green"),
        ("darkMagenta", "800080", "Violet"), ("darkRed", "800000", "Dark red"), ("darkYellow", "808000", "Dark yellow"),
        ("darkGray", "808080", "Grey 50%"), ("lightGray", "C0C0C0", "Grey 25%"), ("black", "000000", "Black")
    ];

    // Where the paragraph was opened, as a place whose character before it is the one the ribbon
    // shows the look of.
    int caretOffset;

    internal string LastColor { get; set; } = "FF0000";

    internal string LastHighlight { get; set; } = "yellow";

    internal IReadOnlyList<string> DocumentFonts => outline.Fonts;

    // The look of the text the caret is in: that of the character before it, or of the first at a
    // paragraph's start.
    RunProperties? CurrentRun
    {
        get
        {
            if (CurrentParagraph is not { } paragraph)
            {
                return null;
            }

            return RunAt(paragraph, caretOffset);
        }
    }

    // The look of the character before a place in a paragraph, or else of its first text.
    RunProperties? RunAt(EditParagraph paragraph, int offset)
    {
        var at = 0;
        RunProperties? found = null;
        foreach (var unit in paragraph.Units)
        {
            var span = unit.Editable ? unit.Text.Length : 1;
            if (unit.Editable &&
                editMap.Format(unit.Run) is { } format)
            {
                found ??= format;
                if (offset > at &&
                    offset <= at + span)
                {
                    return format;
                }
            }

            at += span;
        }

        return found;
    }

    // The look of the first character of the text between two places of a paragraph.
    internal RunProperties? LookOf(int paragraph, int from)
    {
        if (paragraph >= outline.Paragraphs.Count)
        {
            return null;
        }

        return RunAt(outline.Paragraphs[paragraph], from + 1);
    }

    internal string CurrentFont => CurrentRun?.FontFamily ?? DefaultFontSettings.DefaultFont;

    internal double CurrentSize => CurrentRun?.FontSizePoints ?? 11;

    internal bool IsSuperscript => CurrentRun?.VerticalAlignment == VerticalRunAlignment.Superscript;

    internal bool IsSubscript => CurrentRun?.VerticalAlignment == VerticalRunAlignment.Subscript;

    // Word's Grow Font and Shrink Font (Ctrl+Shift+> and <) step along this ladder: a point at a time
    // up to 8, then the gallery's sizes less 10.5, which joins the ladder at 11, and past 72 by tens
    // (WordProbe E-88).
    static readonly double[] sizeLadder = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

    internal static double Step(double size, int steps)
    {
        if (steps > 0)
        {
            foreach (var each in sizeLadder)
            {
                if (each > size + 0.01)
                {
                    return each;
                }
            }

            return Math.Min(1630, Math.Floor(size / 10) * 10 + 10);
        }

        if (size > 72.01)
        {
            return Math.Max(72, Math.Ceiling(size / 10) * 10 - 10);
        }

        for (var index = sizeLadder.Length - 1; index >= 0; index--)
        {
            if (sizeLadder[index] < size - 0.01)
            {
                return sizeLadder[index];
            }
        }

        return 1;
    }

    // Word's Ctrl+] and Ctrl+[: a point up or down from any size, 1 the floor (WordProbe E-87).
    internal Task NudgeSizeAsync(int points) =>
        FormatLookAsync(look => new(SizePoints: Math.Min(1638, Math.Max(1, SizeOf(look) + points))));

    // A look the keys turn on and off, as Word's do: on, unless the text at the caret has it already.
    internal Task ToggleLookAsync(Func<RunProperties, bool> has, Func<bool, RunFormat> format) =>
        FormatLookAsync(look => format(!(look != null && has(look))));

    static double SizeOf(RunProperties? look) =>
        look?.FontSizePoints ?? 11;

    // A format worked out from the look of the text it will change: the first character selected, or
    // of the word the caret is in — where the caret NOW is, not where the paragraph was opened
    // (CurrentRun knows only that).
    async Task FormatLookAsync(Func<RunProperties?, RunFormat> format)
    {
        if (await TextAsync() is not { } text)
        {
            return;
        }

        var look = LookOf(text.Target.StartParagraph, text.From);
        await FormatTextAsync(text, (start, end, options) => _ => DocumentEditor.Format(_, start, end, format(look), options));
    }

    // Word's Ctrl+T and Ctrl+Shift+T: the left indent to the next (or previous) half-inch stop, the first
    // line left where it starts, so the hang grows or shrinks by a stop; never past the first line, and a
    // list's paragraph is left alone (WordProbe E-92, E-92b, E-92c).
    internal async Task HangAsync(int steps)
    {
        if (CurrentParagraph?.ListLevel != null ||
            await RequireAsync() is not { } target)
        {
            return;
        }

        var now = PropertiesOf(target.Paragraph);
        var left = now?.LeftIndentPoints ?? 0;
        var first = left + (now?.FirstLineIndentPoints ?? 0) - (now?.HangingIndentPoints ?? 0);
        var stop = Math.Floor(left / halfInch + 0.001) * halfInch + halfInch;
        if (steps < 0)
        {
            stop = Math.Ceiling(left / halfInch - 0.001) * halfInch - halfInch;
            if (left <= first + 0.05)
            {
                return;
            }

            stop = Math.Max(stop, Math.Max(0, first));
        }

        var format = new ParagraphFormat(LeftPoints: stop, FirstLinePoints: first - stop);
        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.FormatParagraphs(_, target.Paragraphs, format, options));
    }

    const double halfInch = 36;

    // Word's Tab at the start of a paragraph with text (WordProbe E-30, E-30b, A-16, `TabIndentKey` on):
    // a hanging first line goes to the left indent, a first line not yet indented a stop is indented
    // 36pt, and one already indented takes the left indent a stop in.
    internal async Task TabIndentAsync()
    {
        if (CurrentParagraph?.ListLevel != null ||
            await RequireAsync() is not { } target)
        {
            return;
        }

        var now = PropertiesOf(target.Paragraph);
        var left = now?.LeftIndentPoints ?? 0;
        var first = (now?.FirstLineIndentPoints ?? 0) - (now?.HangingIndentPoints ?? 0);
        var format = new ParagraphFormat(FirstLinePoints: halfInch);
        if (first < -0.05)
        {
            format = new(FirstLinePoints: 0);
        }
        else if (first >= halfInch - 0.05)
        {
            format = new(LeftPoints: left + halfInch);
        }

        await EditParagraphsAsync(
            target,
            (_, options) => DocumentEditor.FormatParagraphs(_, target.Paragraphs, format, options));
    }

    // What character formatting acts on: the text selected — in the paragraph open for typing, or
    // across the pages — or the word the caret is in.
    internal async Task<(EditTarget Target, SourcePosition Start, SourcePosition End, int From, int To)?> TextAsync()
    {
        const string note = "Select the text to format, or click in a word.";
        if (await RequireAsync(note) is not { } target)
        {
            return null;
        }

        if (target is {HasSelection: true, Start: { } start, End: { } end})
        {
            return (target, start, end, target.StartOffset, target.Offset);
        }

        if (Word(target) is var (from, to))
        {
            var paragraph = outline.Paragraphs[target.Paragraph];
            if (paragraph.PositionAt(from, ending: false) is { } first &&
                paragraph.PositionAt(to, ending: true) is { } last)
            {
                return (
                    target with
                    {
                        StartParagraph = target.Paragraph
                    },
                    first,
                    last,
                    from,
                    to);
            }
        }

        editNote = note;
        StateHasChanged();
        return null;
    }

    // The word a caret stands inside: letters and digits either side of it.
    (int From, int To)? Word(EditTarget target)
    {
        if (target.Paragraph >= outline.Paragraphs.Count)
        {
            return null;
        }

        var text = new StringBuilder();
        foreach (var unit in outline.Paragraphs[target.Paragraph].Units)
        {
            text.Append(unit.Editable ? unit.Text : "￼");
        }

        var caret = target.Offset;
        if (caret <= 0 ||
            caret >= text.Length ||
            !Letter(text[caret - 1]) ||
            !Letter(text[caret]))
        {
            return null;
        }

        var from = caret;
        while (from > 0 &&
               Letter(text[from - 1]))
        {
            from--;
        }

        var to = caret;
        while (to < text.Length &&
               Letter(text[to]))
        {
            to++;
        }

        return (from, to);

        static bool Letter(char character) =>
            char.IsLetterOrDigit(character) || character is '\'' or '’';
    }

    async Task FormatTextAsync(Func<SourcePosition, SourcePosition, EditOptions, Func<byte[], byte[]>> edit)
    {
        if (await TextAsync() is { } text)
        {
            await FormatTextAsync(text, edit);
        }
    }

    // Formats text taken before, as a dialog takes it when it opens.
    internal async Task FormatTextAsync((EditTarget Target, SourcePosition Start, SourcePosition End, int From, int To) text, Func<SourcePosition, SourcePosition, EditOptions, Func<byte[], byte[]>> edit)
    {
        var (target, start, end, from, to) = text;
        var options = await EditOptionsAsync();
        if (!await ReviseAsync(edit(start, end, options), relayout: true, () => activeKey))
        {
            return;
        }

        if (!target.Typing)
        {
            await ReselectAsync(target);
            return;
        }

        // Formatting changes no text: the paragraph opens again with the same text selected, which is
        // where redo puts the reader back too.
        if (target.StartParagraph == target.Paragraph)
        {
            await ResumeAsync(target.Paragraph, from, to, target.Page);
            return;
        }

        await ResumeAsync(target.Paragraph, target.Offset, page: target.Page);
    }

    // The look of a paragraph and of a run as the pages drew them, which the Paragraph and Font
    // dialogs start from.
    internal ParagraphProperties? PropertiesOf(int paragraph)
    {
        var blocks = editMap.Blocks(paragraph);
        if (blocks.Count == 0)
        {
            return null;
        }

        return blocks[0].Element.Properties;
    }

    internal Task FormatAsync(RunFormat format) =>
        FormatTextAsync((start, end, options) => _ => DocumentEditor.Format(_, start, end, format, options));

    internal Task SetFontAsync(string font) =>
        FormatAsync(new(Font: font));

    internal Task SetSizeAsync(double size) =>
        FormatAsync(new(SizePoints: size));

    internal Task GrowAsync(int steps) =>
        FormatLookAsync(look => new(SizePoints: Step(SizeOf(look), steps)));

    internal Task SetColorAsync(string color)
    {
        if (color != "auto")
        {
            LastColor = color;
        }

        return FormatAsync(new(Color: color));
    }

    internal Task SetHighlightAsync(string highlight)
    {
        if (highlight != "none")
        {
            LastHighlight = highlight;
        }

        return FormatAsync(new(Highlight: highlight));
    }

    // As Word's buttons do: on, unless the text the caret is in is that already.
    internal Task ToggleSuperscriptAsync() =>
        FormatLookAsync(look => new(
            Vertical: look?.VerticalAlignment == VerticalRunAlignment.Superscript
                ? VerticalPositionValues.Baseline
                : VerticalPositionValues.Superscript));

    internal Task ToggleSubscriptAsync() =>
        FormatLookAsync(look => new(
            Vertical: look?.VerticalAlignment == VerticalRunAlignment.Subscript
                ? VerticalPositionValues.Baseline
                : VerticalPositionValues.Subscript));

    internal Task ClearFormattingAsync() =>
        FormatTextAsync((start, end, options) => _ => DocumentEditor.ClearFormatting(_, start, end, options));
}
