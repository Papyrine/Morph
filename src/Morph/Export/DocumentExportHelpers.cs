/// <summary>
/// Model-traversal helpers shared by the text exporters (<see cref="HtmlExporter"/> and
/// <see cref="MarkdownExporter"/>). These map the <see cref="ParsedDocument"/> tree onto the
/// semantic concepts that HTML/Markdown need — headings, ordered/unordered lists, list nesting —
/// independent of any rendering backend.
/// </summary>
static class DocumentExportHelpers
{
    // The schemes a link may use: DOMPurify's default list, and file for the local links Word
    // documents carry. A link's target is the document's own text, so a crafted DOCX can point
    // one at javascript:, vbscript: or a data: page that runs script when the reader clicks it.
    static readonly HashSet<string> linkSchemes =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "http", "https", "ftp", "ftps", "mailto", "tel", "callto", "sms", "file"
    ];

    /// <summary>
    /// Whether a hyperlink target can be written as a link: a fragment, a relative reference, or
    /// an absolute one with a scheme from the list above. The scheme is read as a browser reads
    /// it, after dropping leading spaces and control characters and every tab and line break, so
    /// <c>javascript:</c> with a tab inside it is still <c>javascript:</c>.
    /// </summary>
    public static bool IsSafeLink(string url)
    {
        var start = 0;
        while (start < url.Length && url[start] <= ' ')
        {
            start++;
        }

        var scheme = new StringBuilder();
        for (var index = start; index < url.Length; index++)
        {
            var ch = url[index];
            if (ch is '\t' or '\n' or '\r')
            {
                continue;
            }

            if (ch == ':')
            {
                return scheme.Length == 0 || linkSchemes.Contains(scheme.ToString());
            }

            if (char.IsAsciiLetter(ch) ||
                (scheme.Length > 0 && (char.IsAsciiDigit(ch) || ch is '+' or '-' or '.')))
            {
                scheme.Append(ch);
                continue;
            }

            // A character no scheme can hold ('/', '#', '?') comes before any colon: the target
            // is relative, or a fragment.
            return true;
        }

        return true;
    }

    public static void WarnUnsafeLink(ExportOptions options, string url) =>
        options.OnWarning?.Invoke(
            new(
                WarningKind.UnsafeLink,
                $"A link to '{url}' was written as plain text: the export does not link to its scheme."));

    /// <summary>
    /// Returns the heading level (1-6) to export a paragraph at, or null when it is not a heading.
    /// <c>HeadingN</c> maps to level N (clamped to 6 — HTML has no <c>h7</c>). Word's <c>Title</c>
    /// and <c>Subtitle</c> styles sit above the heading scale visually, so they map to levels 1
    /// and 2 — otherwise the document's own title exports as an ordinary paragraph while
    /// template-styled section labels below it become headings.
    /// </summary>
    /// <summary>
    /// Whether a numbered paragraph is written as an item of a list. A heading numbered by its
    /// style or its own w:numPr (the "1. Introduction" outline) is not: it stays a heading, which
    /// keeps its level, its id and its size, and carries its number as text
    /// (<see cref="HeadingNumber"/>).
    /// </summary>
    public static bool IsListItem(DocumentElement element) =>
        element is ParagraphElement {Properties.Numbering: not null} paragraph &&
        TryGetHeadingLevel(paragraph.Properties) == null;

    /// <summary>
    /// A numbered heading's number as it reads before the heading's text ("1. ", "2.3 "), with
    /// the space its suffix puts after it (a tab reads as a space); null for a heading with no
    /// number and for a paragraph that is not a heading.
    /// </summary>
    public static string? HeadingNumber(ParagraphProperties properties)
    {
        if (properties.Numbering is not {Text.Length: > 0} numbering ||
            TryGetHeadingLevel(properties) == null)
        {
            return null;
        }

        if (numbering.Suffix == ListMarkerSuffix.Nothing)
        {
            return numbering.Text;
        }

        return $"{numbering.Text} ";
    }

    public static int? TryGetHeadingLevel(ParagraphProperties properties)
    {
        // An outline level makes a heading of any style, as Word's navigation pane and table of
        // contents read it; 9 is body text. HTML stops at h6, so levels 6 to 8 share it.
        if (properties.OutlineLevel is >= 0 and <= 8 and var outlineLevel)
        {
            return Math.Min(outlineLevel + 1, 6);
        }

        if (properties.StyleId is not {Length: > 0} styleId)
        {
            return null;
        }

        var compact = styleId.Replace(" ", "");
        if (compact.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(compact.AsSpan("Heading".Length), out var level) &&
            level >= 1)
        {
            return Math.Min(level, 6);
        }

        if (compact.Equals("Title", StringComparison.OrdinalIgnoreCase))
        {
            return 1;
        }

        if (compact.Equals("Subtitle", StringComparison.OrdinalIgnoreCase))
        {
            return 2;
        }

        return null;
    }

    /// <summary>
    /// Whether a paragraph uses Word's built-in <c>Quote</c> or <c>Intense Quote</c> style — the
    /// paragraphs the exporters gather into a block quote. Custom template quote styles
    /// (e.g. "Quotecentred") are deliberately not matched.
    /// </summary>
    // The fixed-width faces code is set in. Word has no notion of code, so a paragraph is taken as
    // code from its style or from being set wholly in one of these.
    static readonly HashSet<string> monospaceFaces =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "Andale Mono", "Cascadia Code", "Cascadia Mono", "Consolas", "Courier", "Courier New",
        "DejaVu Sans Mono", "Fira Code", "Fira Mono", "IBM Plex Mono", "Inconsolata", "JetBrains Mono",
        "Liberation Mono", "Lucida Console", "Lucida Sans Typewriter", "Menlo", "Monaco", "Noto Sans Mono",
        "Roboto Mono", "SF Mono", "Source Code Pro", "Ubuntu Mono"
    ];

    public static bool IsMonospace(string? face) =>
        face != null && monospaceFaces.Contains(face);

    /// <summary>
    /// Whether a paragraph is a line of code: in Word's Code or HTML Preformatted style (or a
    /// <c>CodeLang_</c> style), or holding text set wholly in a fixed-width face, in a document
    /// whose body is not itself set in one (a letter typed in Courier is prose). A paragraph with
    /// anything but text in it — a picture, a note, a link, a field — is not.
    /// </summary>
    public static bool IsCodeParagraph(DocumentElement element, bool monospaceBody)
    {
        if (element is not ParagraphElement paragraph ||
            IsListItem(paragraph) ||
            IsQuote(paragraph.Properties) ||
            TryGetHeadingLevel(paragraph.Properties) != null)
        {
            return false;
        }

        var hasText = false;
        foreach (var run in paragraph.Runs)
        {
            if (run.InlineImageData != null ||
                run.InlineShapeGroup != null ||
                run.InlineChart != null ||
                run.InlineFraction != null ||
                run.InlineMetafile != null ||
                run.FootnoteReferenceId != null ||
                run.EndnoteReferenceId != null ||
                run.HyperlinkUrl != null ||
                run.PositionalTab != null ||
                run.Symbol != null ||
                run.PageField != PageFieldKind.None)
            {
                return false;
            }

            hasText |= run.Text.Trim().Length > 0;
        }

        if (!hasText)
        {
            return false;
        }

        if (IsCodeStyle(paragraph.Properties))
        {
            return true;
        }

        return !monospaceBody &&
               paragraph.Runs.Where(_ => _.Text.Trim().Length > 0).All(_ => IsMonospace(_.Properties.FontFamily));
    }

    /// <summary>Whether a paragraph is in Word's Code or HTML Preformatted style, or a <c>CodeLang_</c> one.</summary>
    public static bool IsCodeStyle(ParagraphProperties properties) =>
        (properties.ResolvedStyleId ?? properties.StyleId) is { } styleId &&
        (styleId.Equals("Code", StringComparison.OrdinalIgnoreCase) ||
         styleId.Equals("HTMLPreformatted", StringComparison.OrdinalIgnoreCase) ||
         styleId.StartsWith("CodeLang_", StringComparison.Ordinal));

    /// <summary>
    /// Whether lines that each pass <see cref="IsCodeParagraph"/> make a code block. A single
    /// fixed-width line is a code block only in a code style: alone, it is as often a face shown
    /// off in a font sample or a typewriter heading.
    /// </summary>
    public static bool IsCodeBlock(IReadOnlyList<ParagraphElement> lines) =>
        lines.Count > 1 || IsCodeStyle(lines[0].Properties);

    /// <summary>
    /// Whether the paragraph is an entry of a table of contents: Word writes each in its TOC 1 to
    /// TOC 9 style, by the level of the heading it lists.
    /// </summary>
    public static bool IsContentsEntry(DocumentElement element) =>
        element is ParagraphElement paragraph &&
        (paragraph.Properties.ResolvedStyleId ?? paragraph.Properties.StyleId) is {Length: 4} styleId &&
        styleId.StartsWith("TOC", StringComparison.OrdinalIgnoreCase) &&
        styleId[3] is >= '1' and <= '9';

    /// <summary>
    /// The heading levels a table of contents lists: its TOC field's <c>\o "1-3"</c>, else Word's
    /// default of 1 to 3.
    /// </summary>
    public static (int First, int Last) ContentsLevels(IReadOnlyList<FieldCode> fieldCodes)
    {
        foreach (var fieldCode in fieldCodes)
        {
            if (fieldCode.Keyword == "TOC" &&
                Regex.Match(fieldCode.Instruction, """\\o\s+"(\d)-(\d)""") is {Success: true} match)
            {
                var first = match.Groups[1].Value[0] - '0';
                var last = match.Groups[2].Value[0] - '0';
                if (first >= 1 &&
                    last >= first)
                {
                    return (first, last);
                }
            }
        }

        return (1, 3);
    }

    /// <summary>The style id the HTML import gives a <c>&lt;dt&gt;</c>'s paragraph.</summary>
    public const string DefinitionTermStyle = "DefinitionTerm";

    /// <summary>The style id the HTML import gives a <c>&lt;dd&gt;</c>'s paragraph.</summary>
    public const string DefinitionDescriptionStyle = "DefinitionDescription";

    /// <summary>
    /// What part of a definition list the paragraph is by its style: true for a description, false
    /// for a term, null for neither. Morph's HTML import writes <see cref="DefinitionTermStyle"/> and
    /// <see cref="DefinitionDescriptionStyle"/>; OfficeIMO's writes the same with an <c>Html</c> prefix.
    /// </summary>
    public static bool? DefinitionRole(DocumentElement element)
    {
        if (element is not ParagraphElement paragraph ||
            IsListItem(paragraph) ||
            paragraph.Properties.StyleId is not { } styleId)
        {
            return null;
        }

        if (styleId.StartsWith("Html", StringComparison.Ordinal))
        {
            styleId = styleId[4..];
        }

        if (styleId.Equals(DefinitionTermStyle, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (styleId.Equals(DefinitionDescriptionStyle, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        return null;
    }

    /// <summary>
    /// Whether the paragraph is a caption: Word's Insert Caption writes it in the built-in
    /// <c>Caption</c> style, above a table or below a figure by default.
    /// </summary>
    public static bool IsCaption(DocumentElement element) =>
        element is ParagraphElement paragraph &&
        !IsListItem(paragraph) &&
        (paragraph.Properties.ResolvedStyleId ?? paragraph.Properties.StyleId) is { } styleId &&
        styleId.Equals("Caption", StringComparison.OrdinalIgnoreCase) &&
        paragraph.Runs.Any(_ => !string.IsNullOrWhiteSpace(_.Text));

    /// <summary>
    /// Whether the paragraph holds a picture, a drawing or a chart in the line and nothing else
    /// but space: what a caption beside it names as a figure.
    /// </summary>
    public static bool IsFigureContent(DocumentElement element)
    {
        if (element is not ParagraphElement paragraph ||
            IsListItem(paragraph))
        {
            return false;
        }

        var hasFigure = false;
        foreach (var run in paragraph.Runs)
        {
            if (run.InlineImageData != null ||
                run.InlineShapeGroup != null ||
                run.InlineChart != null)
            {
                hasFigure = true;
                continue;
            }

            if (run.Properties.Hidden)
            {
                continue;
            }

            if (!string.IsNullOrWhiteSpace(run.Text))
            {
                return false;
            }
        }

        return hasFigure;
    }

    public static bool IsQuote(ParagraphProperties properties)
    {
        if (properties.StyleId is not {Length: > 0} styleId)
        {
            return false;
        }

        var compact = styleId.Replace(" ", "");
        return compact.Equals("Quote", StringComparison.OrdinalIgnoreCase) ||
               compact.Equals("IntenseQuote", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Decides whether a list paragraph belongs to an ordered (numbered) or unordered (bulleted)
    /// list. The model only retains the rendered marker text (e.g. "1.", "a)", "•"), so the kind is
    /// inferred: a marker containing a digit, or a letter followed by a "." / ")" separator, is
    /// ordered; bare glyphs ("•", "-", "o") are bullets.
    /// </summary>
    public static bool IsOrderedList(NumberingInfo numbering)
    {
        var text = numbering.Text;
        var hasDigit = false;
        var hasLetter = false;
        var hasSeparator = false;
        foreach (var character in text)
        {
            if (char.IsDigit(character))
            {
                hasDigit = true;
            }
            else if (char.IsLetter(character))
            {
                hasLetter = true;
            }
            else if (character is '.' or ')')
            {
                hasSeparator = true;
            }
        }

        return hasDigit ||
               (hasLetter &&
                hasSeparator);
    }

    /// <summary>
    /// Groups a flat run of consecutive list paragraphs into a nesting forest. Nesting depth
    /// compares the multilevel-list level (<c>w:ilvl</c>) first when both items carry one — the
    /// document's real list structure, robust against styles that flatten the visual indents
    /// (Word's ListParagraph style sets one indent for every level). Equal or absent levels fall
    /// back to the paragraph's resolved <see cref="ParagraphProperties.LeftIndentPoints"/> (the
    /// full direct &gt; style &gt; numbering cascade) — this nests per-level indents supplied by
    /// direct formatting, and separate one-level list styles (ListBullet / ListBullet2) whose
    /// nesting exists only visually.
    /// </summary>
    public static List<ListNode> BuildListForest(IReadOnlyList<ParagraphElement> items)
    {
        var roots = new List<ListNode>();
        var ancestors = new Stack<ListNode>();
        foreach (var paragraph in items)
        {
            var numbering = paragraph.Properties.Numbering!;
            var node = new ListNode
            {
                Paragraph = paragraph,
                Level = numbering.Level,
                Indent = paragraph.Properties.LeftIndentPoints,
                Ordered = IsOrderedList(numbering)
            };

            while (ancestors.Count > 0 &&
                   !IsShallower(ancestors.Peek(), node))
            {
                ancestors.Pop();
            }

            if (ancestors.Count > 0)
            {
                ancestors.Peek().Children.Add(node);
            }
            else
            {
                roots.Add(node);
            }

            ancestors.Push(node);
        }

        return roots;
    }

    // Whether ancestor sits strictly shallower than node — a valid parent for it. Levels decide
    // when they differ; ties (and level-less items) fall through to the visual indent.
    static bool IsShallower(ListNode ancestor, ListNode node)
    {
        if (ancestor.Level is { } ancestorLevel &&
            node.Level is { } nodeLevel &&
            ancestorLevel != nodeLevel)
        {
            return ancestorLevel < nodeLevel;
        }

        const double tolerance = 1;
        return ancestor.Indent < node.Indent - tolerance;
    }

    /// <summary>
    /// Whether a paragraph carries no rendered content (no runs, or only whitespace and no inline
    /// image). Empty paragraphs are dropped by the exporters to avoid empty blocks.
    /// </summary>
    /// <param name="paragraph">The paragraph to test.</param>
    /// <param name="vectorShapesRender">
    /// Whether an inline shape group counts as content on its own. HTML draws one as an inline
    /// <c>&lt;svg&gt;</c>, so any group is content. Markdown has no vector primitives and emits only
    /// a group's pictures, so a group built purely of shapes — a divider rule, an arrow glyph —
    /// leaves its paragraph blank.
    /// </param>
    /// <param name="lineBreaksRender">
    /// Whether an explicit line break (a <c>"\n"</c> run, from <c>w:br</c>) counts as content.
    /// HTML turns each into a <c>&lt;br /&gt;</c> that occupies a line, so a break-only paragraph
    /// is content there. Markdown renders a lone newline as a soft break — a space — so it is not.
    /// </param>
    public static bool IsBlank(ParagraphElement paragraph, bool vectorShapesRender = true, bool lineBreaksRender = false)
    {
        foreach (var run in paragraph.Runs)
        {
            if (run.Properties.Hidden)
            {
                continue;
            }

            // A <w:br/> reaches the exporters as a "\n" run. That IS whitespace, so without this
            // a paragraph of nothing but breaks reads as blank and is dropped whole — which is how
            // nonstandard_main_part_name's Notes box, a cell whose only content is seven breaks,
            // collapsed to a 4px strip in HTML while Word gives it eight lines. HTML renders each
            // break as a <br />, so they are content there. Markdown has no equivalent (a lone
            // newline is a soft break that renders as a space), so it keeps treating them as blank.
            if (lineBreaksRender &&
                run.Text.Contains('\n'))
            {
                return false;
            }

            if (run.InlineImageData != null)
            {
                return false;
            }

            if (run.InlineShapeGroup is { } shapeGroup &&
                (vectorShapesRender || shapeGroup.Shapes.Any(_ => _.ImageData != null)))
            {
                return false;
            }

            // A chart is drawn as vector shapes, as a shape group is; a fraction is text in either
            // export, though its run's own text is empty.
            if ((vectorShapesRender && run.InlineChart != null) ||
                run.InlineFraction != null)
            {
                return false;
            }

            // A footnote / endnote reference is content even though its marker run has no text.
            if (run.FootnoteReferenceId != null ||
                run.EndnoteReferenceId != null)
            {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(run.Text))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Drops hidden (<c>w:vanish</c>) runs, then merges adjacent runs that share identical
    /// export-relevant formatting (and the same hyperlink target) into a single run with
    /// concatenated text. Word fragments runs at proofing, revision, and rsid boundaries,
    /// producing sequences like <c>"Sep","tember"</c> or three consecutive identically-bold runs.
    /// Left un-merged these bloat the HTML with a redundant tag pair per fragment and — worse —
    /// corrupt Markdown emphasis, where <c>*a*</c> immediately followed by <c>*b*</c> yields
    /// <c>*a**b*</c> (a stray <c>**</c> the parser reads as a bold toggle) instead of <c>*ab*</c>.
    /// Filtering hidden runs here (rather than in the emit loops) also lets two visible runs
    /// separated only by hidden text merge, and keeps hidden text out of hyperlink groups.
    /// Tab, inline-image, inline-shape, chart and fraction runs are never merged — they are atomic
    /// and carry payload beyond <see cref="Run.Text"/>, which the merged run does not keep: a
    /// fraction or a chart beside text of the same formatting was lost whole. With
    /// <paramref name="keepLanguages"/> (HTML, which writes each run's <c>lang</c>), runs in
    /// different languages stay apart too; with <paramref name="keepFormControls"/> (HTML writing
    /// form controls), runs of different controls stay apart, and a merged run keeps its control; and
    /// likewise equations with <paramref name="keepMath"/> (HTML writing MathML).
    /// </summary>
    public static List<Run> CoalesceRuns(IReadOnlyList<Run> runs, bool keepLanguages = false, bool keepFormControls = false, bool keepMath = false)
    {
        var merged = new List<Run>(runs.Count);
        var index = 0;
        while (index < runs.Count)
        {
            var run = runs[index];
            index++;
            if (run.Properties.Hidden)
            {
                continue;
            }

            // Absorb the whole mergeable group in one forward scan, building the combined text
            // once — re-copying the accumulated prefix per fragment made a k-fragment group cost
            // O(k²) in text length. CanMerge only inspects flags/properties/link target, so
            // comparing against the group's first run is equivalent to comparing against the
            // accumulated run.
            StringBuilder? combined = null;
            while (index < runs.Count)
            {
                var next = runs[index];
                if (next.Properties.Hidden)
                {
                    index++;
                    continue;
                }

                if (!CanMerge(run, next, keepLanguages) ||
                    keepFormControls && !ReferenceEquals(run.FormControl, next.FormControl) ||
                    keepMath && !ReferenceEquals(run.Math, next.Math))
                {
                    break;
                }

                combined ??= new(run.Text);
                combined.Append(next.Text);
                index++;
            }

            if (combined == null)
            {
                merged.Add(run);
            }
            else
            {
                merged.Add(
                    new()
                    {
                        Text = combined.ToString(),
                        Properties = run.Properties,
                        HyperlinkUrl = run.HyperlinkUrl,
                        FormControl = keepFormControls ? run.FormControl : null,
                        Math = keepMath ? run.Math : null
                    });
            }
        }

        return merged;
    }

    static bool CanMerge(Run left, Run right, bool keepLanguages)
    {
        if (left.IsTab || right.IsTab ||
            left.PageField != PageFieldKind.None || right.PageField != PageFieldKind.None ||
            left.InlineImageData != null || right.InlineImageData != null ||
            left.InlineShapeGroup != null || right.InlineShapeGroup != null ||
            left.InlineChart != null || right.InlineChart != null ||
            left.InlineFraction != null || right.InlineFraction != null ||
            left.FootnoteReferenceId != null || right.FootnoteReferenceId != null ||
            left.EndnoteReferenceId != null || right.EndnoteReferenceId != null ||
            left.RubyText != null || right.RubyText != null)
        {
            return false;
        }

        return left.HyperlinkUrl == right.HyperlinkUrl &&
               (!keepLanguages || Equals(left.Properties.Languages, right.Properties.Languages)) &&
               SameFormatting(left.Properties, right.Properties);
    }

    // Compares only the run properties the text exporters actually emit (hidden runs are dropped
    // before merging, so Hidden needs no comparison). Two runs differing solely in an unexported
    // field (kerning, rsid-style metadata) render identically, so merging them is safe and keeps
    // the merged run's properties for the survivor.
    static bool SameFormatting(RunProperties left, RunProperties right) =>
        left.Bold == right.Bold &&
        left.Italic == right.Italic &&
        left.Underline == right.Underline &&
        left.UnderlineColorHex == right.UnderlineColorHex &&
        left.DoubleUnderline == right.DoubleUnderline &&
        left.Strikethrough == right.Strikethrough &&
        left.AllCaps == right.AllCaps &&
        left.SmallCaps == right.SmallCaps &&
        left.VerticalAlignment == right.VerticalAlignment &&
        left.BaselineOffset == right.BaselineOffset &&
        left.ColorHex == right.ColorHex &&
        left.BackgroundColorHex == right.BackgroundColorHex &&
        left.FontFamily == right.FontFamily &&
        Math.Abs(left.FontSizePoints - right.FontSizePoints) < 0.01 &&
        Math.Abs(left.CharacterSpacingPoints - right.CharacterSpacingPoints) < 0.01 &&
        left.CommentId == right.CommentId &&
        left.Shadow == right.Shadow &&
        left.Outline == right.Outline &&
        left.Emboss == right.Emboss &&
        left.Imprint == right.Imprint &&
        left.DoubleStrikethrough == right.DoubleStrikethrough &&
        (!left.Underline || left.UnderlineStyle == right.UnderlineStyle) &&
        Math.Abs(left.BaselineShiftPoints - right.BaselineShiftPoints) < 0.01 &&
        Math.Abs(left.CharacterScalePercent - right.CharacterScalePercent) < 0.01 &&
        left.Border == right.Border &&
        left.Glow == right.Glow &&
        left.OutlineOnly == right.OutlineOnly &&
        left.IsRightToLeft == right.IsRightToLeft &&
        left.Revision == right.Revision &&
        left.Unmarked?.ColorHex == right.Unmarked?.ColorHex &&
        left.Unmarked?.Underline == right.Unmarked?.Underline &&
        left.Unmarked?.Strikethrough == right.Unmarked?.Strikethrough;

    /// <summary>
    /// The ordinal an ordered list starts at, recovered from the first item's rendered counter
    /// (<see cref="NumberingInfo.LevelNumber"/>, or the whole marker where the source has none apart)
    /// — "10." → 10, "(3)" → 3, "2.4." (multilevel) → 4, and, reading the level's
    /// <see cref="NumberingInfo.Format"/>, "IV." → 4, "d)" → 4 and "bb." → 28. The model keeps only
    /// what is rendered, so this is how a <c>w:startOverride</c>, a list continuing an earlier one,
    /// or a list resuming after intervening body text (Word keeps one running counter; the exporter
    /// re-opens a fresh <c>&lt;ol&gt;</c> each time) survives into <c>&lt;ol start&gt;</c> / a
    /// Markdown ordinal instead of restarting at 1. Null when the marker carries no parseable
    /// ordinal — those fall back to 1.
    /// </summary>
    public static int? ListStartNumber(NumberingInfo numbering)
    {
        var marker = numbering.LevelNumber ?? numbering.Text;
        return numbering.Format switch
        {
            ListNumberFormat.UpperRoman or ListNumberFormat.LowerRoman => RomanMarkerValue(marker),
            ListNumberFormat.UpperLetter or ListNumberFormat.LowerLetter => LetterMarkerValue(marker),
            _ => DecimalMarkerValue(marker)
        };
    }

    // The last integer in the marker wins because multilevel markers put the item's own counter
    // last ("2.4." → 4). A digit run over six places is treated as noise, not an ordinal.
    static int? DecimalMarkerValue(string text)
    {
        int? result = null;
        for (var index = 0; index < text.Length; index++)
        {
            if (!char.IsAsciiDigit(text[index]))
            {
                continue;
            }

            var start = index;
            while (index < text.Length &&
                   char.IsAsciiDigit(text[index]))
            {
                index++;
            }

            if (index - start <= 6)
            {
                result = int.Parse(text.AsSpan(start, index - start), CultureInfo.InvariantCulture);
            }
        }

        return result;
    }

    // Converts the leading run of roman-numeral letters ("IV." → 4), case-insensitive, using the
    // standard subtractive rule. Null when the marker opens with no roman letter.
    static int? RomanMarkerValue(string text)
    {
        var value = 0;
        var previous = 0;
        var matched = 0;
        foreach (var character in text)
        {
            var digit = char.ToUpperInvariant(character) switch
            {
                'I' => 1,
                'V' => 5,
                'X' => 10,
                'L' => 50,
                'C' => 100,
                'D' => 500,
                'M' => 1000,
                _ => 0
            };
            if (digit == 0)
            {
                // Stop at the first non-roman character once the numeral has begun (the "." / ")"
                // separator); tolerate any leading noise before it.
                if (matched > 0)
                {
                    break;
                }

                continue;
            }

            value += previous != 0 &&
                     previous < digit
                ? digit - 2 * previous
                : digit;
            previous = digit;
            matched++;
        }

        if (matched > 0)
        {
            return value;
        }

        return null;
    }

    // The first run of letters that is one letter repeated, as Word counts: "a" is 1, "z" 26, "bb" 28. A word before
    // the counter ("Appendix A.") is passed over. Null when there is none.
    static int? LetterMarkerValue(string text)
    {
        var index = 0;
        while (index < text.Length)
        {
            var start = index;
            while (index < text.Length &&
                   char.IsAsciiLetter(text[index]))
            {
                index++;
            }

            if (Numerals.LettersValue(text.AsSpan(start, index - start)) is { } value)
            {
                return value;
            }

            index++;
        }

        return null;
    }

    /// <summary>
    /// Normalizes a model colour (a 6-digit hex string without "#", or "auto") to a CSS colour, or
    /// null when the value is absent / automatic.
    /// </summary>
    public static string? NormalizeColor(string? hex)
    {
        // A colour with its opacity (AARRGGBB: a slide's translucent text) as CSS's rgba()
        if (hex is {Length: 8} &&
            hex.TryParseArgb(out var alpha, out var red, out var green, out var blue))
        {
            return string.Create(CultureInfo.InvariantCulture, $"rgba({red}, {green}, {blue}, {Math.Round(alpha / 255.0, 3)})");
        }

        if (hex is not {Length: 6})
        {
            return null;
        }

        foreach (var character in hex)
        {
            if (!Uri.IsHexDigit(character))
            {
                return null;
            }
        }

        return $"#{hex.ToLowerInvariant()}";
    }

    /// <summary>
    /// A spreadsheet icon set's icon as a character in its colour: the flags, the checks and the
    /// arrows the page renderers draw (Fragmenter.IconParts); null for an icon they do not draw.
    /// </summary>
    public static (string Glyph, string Color)? IconGlyph(CellIcon icon)
    {
        var color = icon.Id switch
        {
            0 => "D45431",
            1 => "FFC000",
            _ => "4F9A43"
        };
        var arrow = icon.Id switch
        {
            0 => "↓",
            1 => "→",
            _ => "↑"
        };
        return icon.Set switch
        {
            "3Flags" or "4Flags" => ("⚑", color),
            "3Arrows" => (arrow, color),
            "3ArrowsGray" => (arrow, "808080"),
            "3Symbols2" when icon.Id == 2 => ("✔", "447E6B"),
            _ => null
        };
    }
}
