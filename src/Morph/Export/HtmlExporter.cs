/// <summary>
/// Serializes a <see cref="ParsedDocument"/> to HTML. By default emits a full self-contained
/// <c>&lt;!doctype html&gt;</c> document with an embedded stylesheet of Word-like defaults
/// (Calibri 11pt body, sized headings, paragraph margins, table padding) so the output renders
/// close to Word in any browser without inline CSS on every element. The document's page geometry
/// carries onto the <c>&lt;body&gt;</c> — page margins become the body padding and the content
/// width becomes a <c>max-width</c> — so text wraps at Word's measure instead of the viewport's.
/// Set <see cref="HtmlExportOptions.EmitDocument"/> to <c>false</c> to get just the body-level
/// fragment.
///
/// Inline content uses semantic tags — <c>&lt;strong&gt;</c>, <c>&lt;em&gt;</c>,
/// <c>&lt;u&gt;</c>, <c>&lt;s&gt;</c>, <c>&lt;sup&gt;</c>, <c>&lt;sub&gt;</c>,
/// <c>&lt;h1&gt;</c>-<c>&lt;h6&gt;</c>, <c>&lt;a&gt;</c>, <c>&lt;th&gt;</c>; <c>&lt;span
/// style="…"&gt;</c> appears only for ad-hoc per-run overrides (custom colour, small-caps,
/// all-caps text-transform, etc.).
/// </summary>
static class HtmlExporter
{
    /// <summary>
    /// Embedded stylesheet of Word-like defaults. Body picks up Calibri 11pt with 1.08 line-height
    /// (Word's "Normal" style) — its padding comes inline from the document's page margins;
    /// headings get the sizes Word's stock Heading styles resolve to (h1=16pt, h2=13pt, h3=12pt,
    /// h4=11pt-italic, h5=11pt, h6=11pt-italic) and clear floats — a heading typically opens a
    /// section below any wrapped image, matching Word's layout in the common case — so a stock
    /// document needs no per-heading override; paragraphs and lists get 8pt bottom margin; tables collapse
    /// borders with light grey 0.5pt cells; horizontal rules get a thin grey line. Applying these
    /// once via the <c>&lt;style&gt;</c> block — rather than repeating them as inline styles on every
    /// element — keeps the individual elements clean.
    /// </summary>
    const string defaultStylesheet = """
                                     body { font-family: Calibri, sans-serif; font-size: 11pt; line-height: 1.08; margin: 0; color: #000; font-kerning: none; }
                                     p { margin: 0 0 8pt; }
                                     /* A code block's runs carry the face Word set them in; the block keeps a paragraph's margin
                                        and wraps as one does, rather than the browser's monospace and 1em margins. */
                                     pre.code { margin: 0 0 8pt; font: inherit; white-space: pre-wrap; }
                                     pre.code code { font: inherit; }
                                     /* Sizes only. Word's BUILT-IN Heading 4/6 are italic, but the document's own style decides:
                                        an italic one reaches us as italic runs, which emit <em>. Asserting it here instead
                                        forced italic onto every h4/h6 whose style is upright — of the 12 corpus scenarios using
                                        Heading 4, not one declares italic. Bold is different: it IS asserted here, and the run
                                        writer suppresses <strong> in a heading to match (an explicitly non-bold run still emits
                                        font-weight: normal). */
                                     h1, h2, h3, h4, h5, h6 { margin: 12pt 0 0; font-weight: bold; clear: both; }
                                     h1 { font-size: 16pt; }
                                     h2 { font-size: 13pt; }
                                     h3 { font-size: 12pt; }
                                     h4 { font-size: 11pt; }
                                     h5 { font-size: 11pt; }
                                     h6 { font-size: 11pt; }
                                     ul, ol { margin: 0 0 8pt; padding-left: 24pt; }
                                     li { margin: 0; }
                                     table { border-collapse: collapse; margin: 0 0 8pt; }
                                     /* border-box because w:tcW is the whole cell, its side margins included. Read as the
                                        content box, every column with a declared width came out wider than Word's by its
                                        padding: html_table_styled's 75pt column measured 91pt. */
                                     td, th { padding: 4pt 7pt; vertical-align: top; box-sizing: border-box; }
                                     /* w:tblHeader marks a row for repetition, not styling — any real bold/centring arrives on
                                        the runs and cells. Without this, the browser's th defaults bolded and centred header
                                        cells Word renders regular and left-aligned. */
                                     th { font-weight: inherit; text-align: inherit; }
                                     hr { border: 0; border-top: 0.75pt solid #a0a0a0; margin: 6pt 0; }
                                     header.doc-header { border-bottom: 0.75pt solid #a0a0a0; margin: 0 0 12pt; padding: 0 0 6pt; }
                                     footer.doc-footer { border-top: 0.75pt solid #a0a0a0; margin: 12pt 0 0; padding: 6pt 0 0; }
                                     """;

    // The page's title: the document's own (File › Info › Title), else the text of its first
    // paragraph in Word's Title style; null when it has neither. The first heading is no stand-in:
    // across the corpus it was as often a section of the document ("Call to order") as its name.
    static void AppendMeta(StringBuilder head, string name, string? content)
    {
        if (string.IsNullOrWhiteSpace(content))
        {
            return;
        }

        head.Append("<meta name=\"").Append(WebUtility.HtmlEncode(name))
            .Append("\" content=\"").Append(WebUtility.HtmlEncode(content)).Append("\">\n");
    }

    static string? DocumentTitle(ParsedDocument document)
    {
        if (document.Metadata.Title is { } title)
        {
            return title;
        }

        foreach (var element in document.Elements)
        {
            if (element is ParagraphElement {Properties.StyleId: "Title"} paragraph)
            {
                var text = Regex.Replace(string.Concat(paragraph.Runs.Where(_ => !_.Properties.Hidden).Select(_ => _.Text)), @"\s+", " ").Trim();
                if (text.Length > 0)
                {
                    return text;
                }
            }
        }

        return null;
    }

    public static string Export(ParsedDocument document, HtmlExportOptions? options, Cancel cancel) =>
        Export(
            document,
            (options ?? new()) with
            {
                Cancellation = cancel
            });

    public static string Export(ParsedDocument document, HtmlExportOptions? options = null) =>
        Write(document, options ?? new(), null).ToString();

    // Writes the export to output as it goes (TextOutput), so the document is never held whole.
    public static void Export(ParsedDocument document, HtmlExportOptions? options, TextWriter output, Cancel cancel)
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
    static StringBuilder Write(ParsedDocument document, HtmlExportOptions options, TextWriter? output)
    {
        options.Cancellation.ThrowIfCancellationRequested();

        // Under Pages, the export is of what the layout puts on those pages, in the section the first
        // of them is in.
        var elements = document.Elements;
        var pageSettings = document.PageSettings;
        if (options.Pages is { } pages)
        {
            (elements, pageSettings) = HtmlPageCut.Select(document, pages, options);
        }

        // The document's dominant font (by character count) anchors the <body>; individual runs
        // only carry a font-family when they deviate from it. This mirrors how Word's own HTML
        // export structures fonts — one body default plus sparse per-run overrides — instead of
        // tagging every run with the same family.
        var bodyFont = DominantFont(elements);

        HeaderFooterContent? headerContent = null;
        HeaderFooterContent? footerContent = null;
        if (options.WriteHeadersAndFooters)
        {
            var firstPageOnly = pageSettings.DifferentFirstPage;
            headerContent = PickHeaderFooter(document.Header, document.FirstPageHeader, firstPageOnly);
            footerContent = PickHeaderFooter(document.Footer, document.FirstPageFooter, firstPageOnly);
        }

        HashSet<HeaderFooterContent> shown = [];

        // Section by section, the first section's header opens the export and the last's footer
        // closes it; the writer writes the rest where the sections change.
        if (options.WritesSectionHeadersAndFooters &&
            pageSettings.Bands != null)
        {
            var sections = SectionSettings(pageSettings, elements);
            headerContent = SectionBand(sections[0], footer: false);
            footerContent = SectionBand(sections[^1], footer: true);
            foreach (var settings in sections)
            {
                if (SectionBand(settings, footer: false) is { } sectionHeader)
                {
                    shown.Add(sectionHeader);
                }

                if (SectionBand(settings, footer: true) is { } sectionFooter)
                {
                    shown.Add(sectionFooter);
                }
            }
        }

        if (headerContent != null)
        {
            shown.Add(headerContent);
        }

        if (footerContent != null)
        {
            shown.Add(footerContent);
        }

        ReportLosses(document, options, shown);

        if (!options.EmitDocument)
        {
            var fragment = new StringBuilder();
            using var fragmentWriter = new HtmlWriter(options, bodyFont, pageSettings, document.Footnotes, document.Endnotes, fragment, document.PageFieldsPreEvaluated, document.Comments, document, output);
            WriteHeaderFooter(fragmentWriter, headerContent, "header", "doc-header");
            fragmentWriter.WriteBody(elements);
            fragmentWriter.WriteNoteDefinitions();
            fragmentWriter.WriteCommentDefinitions();
            WriteHeaderFooter(fragmentWriter, footerContent, "footer", "doc-footer");
            fragmentWriter.WriteRecolorFilters();
            return fragment;
        }

        // Everything the prelude needs is known before the body is written, so the writer
        // streams the body straight into the document builder.
        // The head says what the page is: its language, for screen readers, hyphenation and the
        // choice of CJK faces; its title, for the tab and for bookmarks; and that it is laid out
        // for the device's own width, which a phone otherwise zooms out to a desktop's.
        var doc = new StringBuilder();
        doc.Append("<!doctype html>\n<html");
        if (document.Metadata.Language is { } language)
        {
            doc.Append(" lang=\"").Append(WebUtility.HtmlEncode(language)).Append('"');
        }

        doc.Append(
            """
            >
            <head>
            <meta charset="utf-8">
            <meta name="viewport" content="width=device-width, initial-scale=1">

            """);
        if (DocumentTitle(document) is { } title)
        {
            doc.Append("<title>").Append(WebUtility.HtmlEncode(title)).Append("</title>\n");
        }

        // The document's properties (File › Info), as OfficeIMO names them: the core properties
        // under the names search engines read, and, when asked for, each custom property as
        // word:custom:<name>. Those are left out unless asked for: in the corpus they are SharePoint's
        // content type and sensitivity labels, whose _Owner is a person's email address.
        if (options.WriteDocumentProperties)
        {
            var metadata = document.Metadata;
            AppendMeta(doc, "author", metadata.Author);
            AppendMeta(doc, "description", metadata.Description);
            AppendMeta(doc, "keywords", metadata.Keywords);
            AppendMeta(doc, "subject", metadata.Subject);
        }

        if (options.WriteCustomProperties)
        {
            foreach (var (name, value) in document.Metadata.CustomProperties)
            {
                AppendMeta(doc, "word:custom:" + name, value);
            }
        }

        doc.Append("<style>\n");
        doc.Append(defaultStylesheet);
        doc.Append("\n</style>\n</head>\n<body");

        var bodyStyle = new List<string>();
        if (bodyFont != null)
        {
            bodyStyle.Add($"font-family: {CssFontStack(bodyFont)}");
            if (FontHelpers.InferWeightFromName(bodyFont) is { } bodyWeight and not 400)
            {
                bodyStyle.Add($"font-weight: {CssWeight(bodyWeight)}");
            }
        }

        // The page geometry travels onto the body: the content width becomes a max-width so text
        // wraps at Word's measure rather than the viewport's, and the page margins become the body
        // padding. Both use the real w:sectPr values, so a narrow-margin template stays dense while
        // a default letter page keeps its inch of whitespace.
        var page = pageSettings;
        bodyStyle.Add($"max-width: {Length(page.ContentWidth)}");
        bodyStyle.Add($"padding: {BoxShorthand(page.MarginTop, page.MarginRight, page.MarginBottom, page.MarginLeft)}");

        // Background shapes and wrap-NONE floating images are emitted as absolutely-positioned
        // children; they resolve their top/left against the body, so the body must be a positioning
        // context. Header and footer content counts too — a template whose only floating art lives
        // in its header (a full-page banner band) would otherwise resolve it against the viewport.
        if (HasAbsoluteFloat(elements) ||
            HasAbsoluteFloat(headerContent?.Elements) ||
            HasAbsoluteFloat(footerContent?.Elements))
        {
            bodyStyle.Add("position: relative");
        }

        // A document-level page background (w:background) becomes the body background so the page
        // colour survives — many template documents (resumes, brochures) rely on it.
        var pageBackground = DocumentExportHelpers.NormalizeColor(pageSettings.BackgroundColorHex);

        // A solid rectangle behind the text that covers the whole page is the page's colour too,
        // and as a shape it covers one page's height of a flow that runs longer: labels/15's cream
        // backdrop stopped two-thirds down the export. It goes on the body instead, and the writer
        // leaves it out.
        var backdrop = pageBackground == null ? PageBackdrop(elements, pageSettings) : null;
        pageBackground ??= backdrop;
        if (pageBackground != null)
        {
            bodyStyle.Add($"background-color: {pageBackground}");
        }

        // Decorative page borders (w:pgBorders) ride on the body box — the export has no pages,
        // so one frame around the whole flow stands in for Word's per-page frame. The space
        // offsets are not modelled here; the body edge is close enough for a reflowing export.
        if (pageSettings.PageBorders is {HasAnyBorder: true} pageBorders)
        {
            AddBodyBorder(bodyStyle, "border-top", pageBorders.Top);
            AddBodyBorder(bodyStyle, "border-right", pageBorders.Right);
            AddBodyBorder(bodyStyle, "border-bottom", pageBorders.Bottom);
            AddBodyBorder(bodyStyle, "border-left", pageBorders.Left);
        }

        if (bodyStyle.Count > 0)
        {
            doc.Append(" style=\"").Append(string.Join("; ", bodyStyle)).Append('"');
        }

        doc.Append(">\n");
        using var writer = new HtmlWriter(options, bodyFont, pageSettings, document.Footnotes, document.Endnotes, doc, document.PageFieldsPreEvaluated, document.Comments, document, output)
        {
            BackdropOnBody = backdrop != null
        };
        WriteHeaderFooter(writer, headerContent, "header", "doc-header");
        writer.WriteBody(elements);
        writer.WriteNoteDefinitions();
        writer.WriteCommentDefinitions();
        WriteHeaderFooter(writer, footerContent, "footer", "doc-footer");
        writer.WriteRecolorFilters();
        doc.Append("</body>\n</html>");
        return doc;
    }

    /// <summary>
    /// Emits a header or footer once, wrapped in its semantic element. HTML has no pagination, so
    /// per-page repetition is meaningless — but dropping the content entirely loses whatever the
    /// template put there, which for a marked-up document is the classification banner every
    /// rendered page carries.
    /// </summary>
    static void WriteHeaderFooter(HtmlWriter writer, HeaderFooterContent? content, string tag, string className)
    {
        if (content == null)
        {
            return;
        }

        // What floats in a header ends with it, or the body's text would stand beside it.
        var holdsFloats = content.Elements.Any(_ => _ is PositionedFrameElement) ? " style=\"display: flow-root\"" : "";
        writer.WriteRaw($"<{tag} class=\"{className}\"{holdsFloats}>\n");
        if (tag == "footer")
        {
            writer.WriteFooter(content.Elements);
        }
        else
        {
            writer.WriteElements(content.Elements, 0);
        }

        writer.WriteRaw($"</{tag}>\n");
    }

    /// <summary>
    /// Chooses which of a header/footer pair to export. The DEFAULT one wins because it is what
    /// most of the document carries; the first-page variant is the fallback, for a document whose
    /// only header is a cover treatment. A first-page variant is often deliberately blank (Word's
    /// way of suppressing the header on page 1), so an empty one must not mask the default —
    /// hence the content test rather than a plain null check.
    /// </summary>
    // The colour of the page-covering backdrop rectangles among the body's elements
    // (HtmlWriter.IsPageBackdrop), when there are any and they all share one.
    static string? PageBackdrop(IReadOnlyList<DocumentElement> elements, PageSettings page)
    {
        var colors = elements
            .OfType<FloatingShapeElement>()
            .Where(_ => HtmlWriter.IsPageBackdrop(_, page))
            .Select(_ => DocumentExportHelpers.NormalizeColor(_.FillColorHex))
            .Distinct()
            .ToList();
        if (colors.Count == 1)
        {
            return colors[0];
        }

        return null;
    }

    // The export is one page, and under w:titlePg its one page is a first page: it shows the
    // first-page header or footer, or none. letters/11 drew its default header's 7.5pt navy rule
    // at the head of the export, a rule Word never reaches on that one-page letter.
    internal static HeaderFooterContent? PickHeaderFooter(HeaderFooterContent? standard, HeaderFooterContent? firstPage, bool firstPageOnly)
    {
        if (firstPageOnly)
        {
            if (HasContent(firstPage))
            {
                return firstPage;
            }

            return null;
        }

        if (HasContent(standard))
        {
            return standard;
        }

        if (HasContent(firstPage))
        {
            return firstPage;
        }

        return null;
    }

    // The header or footer a section shows in the export (HtmlExportOptions.SectionHeadersAndFooters):
    // the one its first page shows, as the export is one page of each section.
    internal static HeaderFooterContent? SectionBand(PageSettings settings, bool footer)
    {
        if (settings.Bands is not { } bands)
        {
            return null;
        }

        if (footer)
        {
            return PickHeaderFooter(bands.Footer, bands.FirstPageFooter, settings.DifferentFirstPage);
        }

        return PickHeaderFooter(bands.Header, bands.FirstPageHeader, settings.DifferentFirstPage);
    }

    // Each section's settings, in order: the first's, then each break's next.
    static List<PageSettings> SectionSettings(PageSettings first, IReadOnlyList<DocumentElement> elements)
    {
        var settings = new List<PageSettings> {first};
        foreach (var element in elements)
        {
            if (element is SectionBreakElement {NewSectionSettings: { } next})
            {
                settings.Add(next);
            }
        }

        return settings;
    }

    // What the export leaves out of a whole document, said once each through OnWarning: what it
    // cannot show in a reflowed page, and what it shows otherwise than Word does.
    static void ReportLosses(ParsedDocument document, HtmlExportOptions options, IReadOnlySet<HeaderFooterContent> shown)
    {
        if (options.OnWarning is not { } warn)
        {
            return;
        }

        // A text watermark is a VML WordArt of its header, written with the header; a picture watermark
        // is never written.
        var textWatermarkShown = shown.Any(_ => _.Elements.Any(element => element is FloatingWordArtElement {IsWatermark: true}));
        if (document.Watermarks.Any(_ => _.Text == null || !textWatermarkShown))
        {
            warn(new(WarningKind.UnsupportedElement, "The document's watermark is not exported."));
        }

        // One header and one footer stand for the whole document, or for each section under
        // SectionHeadersAndFooters: Word's first-page, even-page and default variants are pages
        // apart, and the export has no pages. Without WriteHeadersAndFooters none was asked for, so
        // none is lost.
        HeaderFooterContent?[] variants =
        [
            document.Header, document.FirstPageHeader, document.EvenPageHeader,
            document.Footer, document.FirstPageFooter, document.EvenPageFooter
        ];
        var dropped = variants.Count(_ => HasContent(_) && !shown.Contains(_!));
        if (dropped > 0 &&
            options.WriteHeadersAndFooters)
        {
            warn(new(WarningKind.UnsupportedElement, options.SectionHeadersAndFooters
                ? $"{dropped} of the document's header and footer variants (first page, even page) are not exported: each section shows the header and footer of its first page."
                : $"{dropped} of the document's header and footer variants (first page, even page) are not exported: one header and one footer stand for the whole document."));
        }

        if (document.Features.HasMath &&
            !options.WriteMathMl)
        {
            warn(new(WarningKind.UnsupportedElement, "Equations are written as text, with only fractions stacked; no MathML is produced (HtmlExportOptions.WriteMathMl)."));
        }

        if (document.PageSettings.LineNumbers != null ||
            document.Elements.Any(_ => _ is SectionBreakElement {NewSectionSettings.LineNumbers: not null}))
        {
            warn(new(WarningKind.UnsupportedElement, "Line numbering is not exported: the export reflows its text, so Word's numbered lines are not its lines."));
        }

        if (document.TrackedChanges.Count > 0 &&
            options.TrackedChanges == HtmlTrackedChanges.Printed)
        {
            warn(new(WarningKind.UnsupportedElement, $"{document.TrackedChanges.Count} tracked changes are shown as Word prints them, coloured and struck through, rather than marked as insertions and deletions."));
        }
    }

    /// <summary>
    /// Blankness as HTML sees it: an explicit line break renders as a &lt;br /&gt; and occupies a
    /// line, so a paragraph of nothing but breaks is content here even though it is all whitespace.
    /// </summary>
    static bool IsBlankForHtml(ParagraphElement paragraph) =>
        DocumentExportHelpers.IsBlank(paragraph, lineBreaksRender: true);

    // Whether a flow holds anything the writer places absolutely: a floating shape, or a floating
    // image or text box that neither wraps nor displaces (see WriteFloatingImage).
    static bool HasAbsoluteFloat(IReadOnlyList<DocumentElement>? elements)
    {
        if (elements == null)
        {
            return false;
        }

        foreach (var element in elements)
        {
            if (element is
                FloatingShapeElement or
                FloatingImageElement
                {
                    WrapType: WrapType.None
                } or
                FloatingTextBoxElement
                {
                    WrapType: WrapType.None
                })
            {
                return true;
            }
        }

        return false;
    }

    static void AddBodyBorder(List<string> bodyStyle, string property, BorderEdge edge)
    {
        if (edge.IsVisible)
        {
            bodyStyle.Add($"{property}: {HtmlWriter.BorderCss(edge)}");
        }
    }

    static bool HasContent(HeaderFooterContent? content) =>
        content != null &&
        content.Elements.Any(_ => _ is not ParagraphElement paragraph || !IsBlankForHtml(paragraph));

    /// <summary>
    /// The most-used run font in the document, weighted by text length so a long body in one font
    /// wins over a few short headings in another. Returns null for a document with no text runs.
    /// </summary>
    internal static string? DominantFont(IReadOnlyList<DocumentElement> elements)
    {
        var weights = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        AccumulateFontWeights(elements, weights);
        if (weights.Count == 0)
        {
            return null;
        }

        return weights.OrderByDescending(_ => _.Value)
            .ThenBy(_ => _.Key, StringComparer.Ordinal)
            .First()
            .Key;
    }

    static void AccumulateFontWeights(IReadOnlyList<DocumentElement> elements, Dictionary<string, long> weights)
    {
        foreach (var element in elements)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    foreach (var run in paragraph.Runs)
                    {
                        if (run.Properties.Hidden ||
                            run.IsTab ||
                            string.IsNullOrEmpty(run.Text) ||
                            string.IsNullOrEmpty(run.Properties.FontFamily))
                        {
                            continue;
                        }

                        weights.TryGetValue(run.Properties.FontFamily, out var current);
                        weights[run.Properties.FontFamily] = current + run.Text.Length;
                    }

                    foreach (var textBox in paragraph.Runs.SelectMany(_ => _.TextBoxes))
                    {
                        AccumulateFontWeights(textBox.Content, weights);
                    }

                    break;
                case TableElement table:
                    foreach (var row in table.Rows)
                    {
                        foreach (var cell in row.Cells)
                        {
                            AccumulateFontWeights(cell.Content, weights);
                        }
                    }

                    break;
                case FloatingTextBoxElement textBox:
                    AccumulateFontWeights(textBox.Content, weights);
                    break;
                case PositionedFrameElement frame:
                    AccumulateFontWeights(frame.Content, weights);
                    break;
            }
        }
    }

    // A CSS font-family value for a face: its name, bare or quoted (CssFamilyName), and the family
    // it is a weight of when it names one.
    static string CssFontFamily(string font)
    {
        var family = CssFamilyName(font);

        // A family that names its weight ("Calibri Light") falls back to the family it is a
        // weight of, which the weight (CssWeight) then picks the nearest face of — the reader
        // with Avenir Next LT Pro but not its Light face gets Avenir rather than the generic.
        if (FamilyOfWeight(font) is { } weightOf)
        {
            family += $", {CssFamilyName(weightOf)}";
        }

        return family;
    }

    // The family a face that names its weight is a weight of: Calibri for "Calibri Light". Null
    // for a face that names none.
    static string? FamilyOfWeight(string font)
    {
        if (FontHelpers.InferWeightFromName(font) == null)
        {
            return null;
        }

        var weightWord = font.LastIndexOf(' ');
        if (weightWord > 0)
        {
            return font[..weightWord];
        }

        return null;
    }

    // A face with its generic fallback, for a reader who has not got it.
    static string CssFontStack(string font) => $"{CssFontFamily(font)}, {GenericFamily(font)}";

    // The generic a missing face degrades to: sans-serif, as Office's own faces (Calibri, Aptos,
    // Arial) and so most documents are, rather than the browser's default serif; but serif for a
    // face that is one, which sans-serif turned into Arial — Basic.pptx's Sabon Next LT body.
    // Known by name only: a face that names itself "Serif" (not "Sans Serif"), or one of the
    // common serif families, matched on the start of the name so "Garamond Premier Pro" counts.
    static string GenericFamily(string font)
    {
        if (font.Contains("Serif", StringComparison.OrdinalIgnoreCase) &&
            !font.Contains("Sans", StringComparison.OrdinalIgnoreCase))
        {
            return "serif";
        }

        foreach (var serif in serifFamilies)
        {
            if (font.StartsWith(serif, StringComparison.OrdinalIgnoreCase))
            {
                return "serif";
            }
        }

        return "sans-serif";
    }

    static readonly string[] serifFamilies =
    [
        "Baskerville", "Bell MT", "Bembo", "Bodoni", "Book Antiqua", "Bookman", "Calisto MT", "Californian FB",
        "Cambria", "Caslon", "Centaur", "Century Schoolbook", "Charter", "Constantia", "Cormorant", "Didot",
        "EB Garamond", "Garamond", "Georgia", "Goudy", "High Tower Text", "Libre Baskerville", "Lora",
        "Lucida Bright", "Merriweather", "Minion", "Palatino", "Perpetua", "Playfair", "Sabon", "Sitka",
        "Times", "Tinos"
    ];

    // A family that is one CSS identifier (Calibri, Aptos, a CJK name) is left bare; anything else
    // ('Calibri Light', a name starting with a digit or holding punctuation) is a quoted string.
    // The name is the document's own text, so it is escaped rather than trusted: a w:rFonts of
    // x" onmouseover="... must not close the style attribute it is written into.
    static string CssFamilyName(string font)
    {
        if (IsCssIdentifier(font))
        {
            return font;
        }

        return CssString(font);
    }

    static bool IsCssIdentifier(string value)
    {
        if (value.Length == 0 ||
            char.IsDigit(value[0]) ||
            value.StartsWith("--", StringComparison.Ordinal) ||
            (value[0] == '-' && (value.Length == 1 || char.IsDigit(value[1]))))
        {
            return false;
        }

        foreach (var ch in value)
        {
            if (!char.IsLetterOrDigit(ch) && ch != '-' && ch != '_')
            {
                return false;
            }
        }

        return true;
    }

    // A single-quoted CSS string that is safe wherever the exporter writes CSS: inside a
    // double-quoted style attribute and inside the <style> element. Quotes and backslashes are
    // escaped as CSS reads them, and the characters HTML would act on (" < > &) and control
    // characters as hex escapes, so the result holds none of them.
    static string CssString(string value)
    {
        var builder = new StringBuilder(value.Length + 2);
        builder.Append('\'');
        foreach (var ch in value)
        {
            switch (ch)
            {
                case '\\':
                    builder.Append(@"\\");
                    break;
                case '\'':
                    builder.Append(@"\'");
                    break;
                case '"' or '<' or '>' or '&':
                case < ' ' or '\u007F':
                    builder.Append('\\').Append(((int) ch).ToString("X", CultureInfo.InvariantCulture)).Append(' ');
                    break;
                default:
                    builder.Append(ch);
                    break;
            }
        }

        return builder.Append('\'').ToString();
    }

    static string CssWeight(int weight) =>
        weight switch
        {
            400 => "normal",
            FontHelpers.BoldWeight => "bold",
            _ => weight.ToString(CultureInfo.InvariantCulture)
        };

    static string Number(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);

    static string Length(double points) => $"{Number(points)}pt";

    // A colour at an alpha percent: itself when opaque, else mixed with transparent.
    static string Translucent(string color, int alphaPercent)
    {
        if (alphaPercent >= 100)
        {
            return color;
        }

        return $"color-mix(in srgb, {color} {Number(alphaPercent)}%, transparent)";
    }

    // A note cited in the text: its place in its kind's sequence, the mark Word shows for it, and its body.
    sealed record CitedNote(int Number, string Mark, string Text, IReadOnlyList<DocumentElement> Elements);

    // EMU = English Metric Units. 1 point = 12700 EMU. Inline shape groups keep their geometry in

    // Shortest CSS box shorthand for top/right/bottom/left: one value when all four match,
    // "vertical horizontal" when opposite edges match, "top horizontal bottom" when only the
    // sides match, else all four.
    static string BoxShorthand(double top, double right, double bottom, double left)
    {
        if (Math.Abs(left - right) > 0.01)
        {
            return $"{Length(top)} {Length(right)} {Length(bottom)} {Length(left)}";
        }

        if (Math.Abs(top - bottom) > 0.01)
        {
            return $"{Length(top)} {Length(right)} {Length(bottom)}";
        }

        if (Math.Abs(top - right) > 0.01)
        {
            return $"{Length(top)} {Length(right)}";
        }

        return Length(top);
    }

    sealed class HtmlWriter(HtmlExportOptions options, string? bodyFont, PageSettings pageSettings, IReadOnlyList<Footnote> footnotes, IReadOnlyList<Endnote> endnotes, StringBuilder? output = null, bool pageFieldsPreEvaluated = false, IReadOnlyList<Comment>? comments = null, ParsedDocument? source = null, TextWriter? spillTo = null) : IDisposable
    {
        // Mirrors the body font-size in DefaultStylesheet — runs at this size inherit it and need no
        // inline override.
        const double defaultBodyFontSizePoints = 11;

        // Mirror the stylesheet's paragraph spacing (p { margin: 0 0 8pt }) and line height
        // (body { line-height: 1.08 }), so only paragraphs that deviate carry an inline override.
        const double defaultSpacingAfterPoints = 8;
        const double defaultLineHeightMultiplier = 1.08;

        // Mirror the stylesheet's heading spacing (h1-h6 { margin: 12pt 0 0 }) — the values Word's
        // stock Heading styles resolve to — so only template headings that deviate carry an inline
        // override.
        const double defaultHeadingSpacingBeforePoints = 12;
        const double defaultHeadingSpacingAfterPoints = 0;

        // Mirrors the stylesheet's heading sizes (h1=16pt … h6=11pt); index = level - 1.
        static double[] headingFontSizePoints = [16, 13, 12, 11, 11, 11];

        // What the element a run is written into already sets for its text, so that the run
        // carries only what differs: a heading is bold and has its own size, and a list item
        // takes the weight, slant, size, colour and face of its marker. Colour and family are null where
        // the element sets none of its own — black, and the body's font.
        record struct TextContext(bool Bold, double FontSizePoints, string? Color = null, string? FontFamily = null, bool Italic = false)
        {
            public static TextContext Body { get; } = new(false, defaultBodyFontSizePoints);
        }

        // Full-document exports pass their prelude-seeded builder so the body streams straight
        // into the final output instead of being materialized and copied once more at the end.
        StringBuilder builder = output ?? new();

        // An export to a TextWriter hands its text on as it goes (Spill), and counts what it has
        // handed on, so MaxOutputCharacters measures the whole output. Footnotes hold it back while
        // each note is written, as its back-link goes into the note's last paragraph afterwards.
        long spilled;
        bool holdSpill;

        HashSet<string> usedHeadingIds = [];

        // The bookmarks a link in the document points at (an internal w:hyperlink's w:anchor, as
        // every TOC entry is). Each is written as an empty <span id> at the start of its
        // paragraph, so the link has somewhere to go. A bookmark no link names (_GoBack, a _Toc no
        // TOC lists) is left out.
        LinkedAnchors? linkedAnchors = LinkedBookmarks(source);

        // The anchors of the paragraph being written, until its first inline content is: a
        // paragraph set against tab stops writes its runs in segments, not as the list they are
        // keyed by, and the anchors go in its first.
        List<string>? pendingAnchors;

        // A PowerPoint deck (ParsedDocument.IsSlideDeck): its paragraphs take their face's own line
        // (SlideLineEms), its list items their paragraph spacing, and each slide is clipped to its box.
        bool slideDeck = source?.IsSlideDeck == true;

        // Distinct picture recolours used so far, in first-use order — the index is the filter's
        // id. CSS has no duotone, so each becomes an SVG feColorMatrix the images reference and
        // WriteRecolorFilters emits once at the end. A recolour that is no matrix is done to the
        // picture itself (Recolored).
        List<ImageRecolor> recolorFilters = [];
        HandledImages? handledImages = options.ImageHandler is { } imageHandler ? new(imageHandler) : null;
        int shapeIndex;

        // DeclaredTops of the table last asked about
        (TableElement Table, double[] Tops)? declaredTops;

        // Whether the document's body is itself set in a fixed-width face, where a fixed-width
        // paragraph says nothing about being code (DocumentExportHelpers.IsCodeParagraph).
        bool monospaceBody => DocumentExportHelpers.IsMonospace(bodyFont);

        // The export's resource limits (HtmlExportOptions.MaxTableNesting, MaxOutputCharacters): how
        // deep the table being written is nested, and whether the output has already run over, so
        // the warning is raised once.
        int tableNesting;
        bool outputExceeded;

        // The caption paragraph WriteElements found beside the table it is writing next, and whether
        // it stands below the table.
        (ParagraphElement Paragraph, bool Below)? tableCaption;

        // The form control the run before wrote (AppendRun), and how many choice lists have been
        // written, for each its own id.
        FormControl? writtenFormControl;

        // The equation the run before wrote (AppendRunContent).
        MathEquation? writtenEquation;
        int formControlLists;

        // A regenerated table of contents (GatherContents): its entries, the ids it gave the body's
        // headings, and whether Word's own entries are being written inside its <nav>.
        List<ContentsEntry>? contents;
        Dictionary<IReadOnlyList<Run>, string>? givenHeadingIds;
        bool writingContents;

        bool imagesLeftOutReported;

        // The paragraph siblings either side of the one currently being written, where the caller
        // knows them (the body walk and cell content). Word draws ONE box around a run of
        // consecutive paragraphs sharing the same w:pBdr (SharesBorderGroupWith), so the border
        // emission needs to know whether its neighbours continue the group: a non-first member
        // trades its top edge for the w:between rule and a non-last member drops its bottom edge —
        // without this, cover-letters/10's three Heading2 address lines each drew the style's top
        // rule where Word rules once, above the group.
        ParagraphProperties? borderGroupPrevious;
        ParagraphProperties? borderGroupNext;

        Dictionary<string, (string Text, IReadOnlyList<DocumentElement> Elements, bool CustomMark)> footnoteBodies = footnotes
            .GroupBy(_ => _.Id)
            .ToDictionary(_ => _.Key, _ => (_.First().Text, _.First().Elements, _.First().CustomMark));

        Dictionary<string, (string Text, IReadOnlyList<DocumentElement> Elements, bool CustomMark)> endnoteBodies = endnotes
            .GroupBy(_ => _.Id)
            .ToDictionary(_ => _.Key, _ => (_.First().Text, _.First().Elements, _.First().CustomMark));

        // The notes cited, each kind in its own sequence (fn-1, fn-2 ... and en-1, en-2 ...), in
        // first-citation order, with the mark Word shows for each.
        List<CitedNote> citedFootnotes = [];
        List<CitedNote> citedEndnotes = [];
        Dictionary<string, CitedNote> citedNotes = [];

        // The comments shown (ExportOptions.ShowComments), by id, and those whose range has been
        // written, in the order their ranges ended.
        Dictionary<string, Comment> commentsById = options.ShowComments
            ? (comments ?? []).Where(_ => _.Number != null).GroupBy(_ => _.Id).ToDictionary(_ => _.Key, _ => _.First())
            : [];

        List<Comment> commentsWritten = [];

        // How far down the page the flow being written starts, where that is not the top margin:
        // set while the footer is written (see WriteFooter).
        double? flowPageTop;

        // The page-relative pictures and shapes placed against the block of the page being written
        // rather than at their own place in the flow (see WriteBody), and how far above the page's
        // content that block's padding starts.
        readonly HashSet<DocumentElement> pagePlaced = [];
        double pagePadding;

        // The paragraph-anchored art of the page being written that Word's page leaves off the
        // paper (see MarkOffPaper): neither written nor reserved room for.
        readonly HashSet<DocumentElement> offPaper = [];

        /// <summary>Appends already-escaped markup (the header/footer wrapper elements).</summary>
        public void WriteRaw(string markup) => builder.Append(markup);

        // How much the export has written, handed on or not.
        long Written => spilled + builder.Length;

        // Hands what has been written on to the TextWriter the export streams to, once there is
        // TextOutput.SpillAt of it. Nothing written reads back what came before it, but a note's
        // back-link (WriteNotes).
        void Spill()
        {
            if (spillTo == null ||
                holdSpill ||
                builder.Length < TextOutput.SpillAt)
            {
                return;
            }

            spilled += builder.Length;
            TextOutput.Spill(builder, builder.Length, spillTo);
        }

        /// <summary>
        /// Writes the footer's content. The footer follows the body, so its place in the flow
        /// stands for where the page's content ENDS, and a page-relative drawing in it is
        /// measured from there rather than from the top margin. Measured from the top, letters/11's
        /// footer rule — declared 720pt down the page, at the foot — was placed 655pt below the
        /// footer, under a page of blank paper.
        /// </summary>
        public void WriteFooter(IReadOnlyList<DocumentElement> elements)
        {
            flowPageTop = pageSettings.HeightPoints - pageSettings.MarginBottom;
            WriteElements(elements, 0);
            flowPageTop = null;
        }

        /// <summary>
        /// Writes the document body, one page at a time where the author ended a page: at a page
        /// break, a section break that starts a new page, or a paragraph that breaks before
        /// itself. The export still reflows and never paginates — nothing is known of where a
        /// page fills up — but an authored break is content, and two things hang off it that a
        /// flat walk loses:
        ///
        /// <list type="bullet">
        /// <item>A page's floating art is placed from where its page starts, and reaches as far
        /// down the page as it was drawn however little text the page holds. With nothing holding
        /// the room open, the next page's content started under it: agendas-minutes/08's footer
        /// band ran across NEW BUSINESS, business-plans/09's cover wash cut through the first
        /// table, cover-letters/05's corner art sat on the next copy's phone line. So a page is
        /// at least as tall as its art reaches (<see cref="PageReserve"/>), and one that opens
        /// with art reaching up into the top margin gets that margin back.</item>
        /// <item>A picture the text wraps round stops wrapping at the end of its page;
        /// image_wrap_square's second paragraph of the next page ran on beside the first page's
        /// picture.</item>
        /// </list>
        ///
        /// A page that needs neither is written bare, so a document with no floating art reads
        /// exactly as it would without this.
        /// </summary>
        public void WriteBody(IReadOnlyList<DocumentElement> elements)
        {
            section = pageSettings;
            if (options.RegenerateTableOfContents &&
                HasContentsEntry(elements))
            {
                GatherContents(elements);
            }

            var start = 0;
            var wrapOpen = false;
            while (start < elements.Count)
            {
                var end = PageEnd(elements, start);
                MarkOffPaper(elements, start, end);
                var (above, below) = PageReserve(elements, start, end, first: start == 0, last: end == elements.Count);
                var styles = new List<string>();
                if (wrapOpen)
                {
                    styles.Add("clear: both");
                }

                if (above > 0.01)
                {
                    styles.Add($"padding-top: {Length(above)}");
                }

                if (slideDeck)
                {
                    // A slide is a fixed canvas: PowerPoint shows nothing past its edge. Held open to
                    // its art instead, a shape hanging off a slide pushed the next one down — and
                    // measured by its UNROTATED box, so Basic.pptx's turned triangle, which stays on
                    // its slide, left a 23pt gap under it — and art reaching up off a slide drew over
                    // the one before.
                    styles.Add($"height: {Length(pageSettings.HeightPoints)}");
                    styles.Add("overflow: hidden");
                }
                else if (below > 0.01)
                {
                    styles.Add($"min-height: {Length(below)}");
                }

                // A page-relative picture or shape the page does not open with — hung off a paragraph
                // further down — is placed against the page's own block, so it stands where it does
                // on its page whatever text comes before its anchor; placed at its anchor it stands
                // as far below its page's start as the anchor is (business/02's beige panel, hung off
                // the paragraph under the MEMO title, under the COMPANY NAME heading it backs).
                // Only while what comes before it is paragraphs that still fit one page: the
                // export does not paginate, and past a table, or a page of text, the anchor may be on
                // Word's NEXT page — brochures/01's and newsletters/12's second-page art, placed
                // against the block, piled onto the first page.
                pagePlaced.Clear();
                pagePadding = above;
                var opening = true;
                var flowHeight = 0.0;
                for (var index = start; index < end; index++)
                {
                    var element = elements[index];
                    if (AbsoluteExtent(element) == null)
                    {
                        opening = false;
                        flowHeight += element is ParagraphElement paragraph
                            ? RoughHeight(paragraph)
                            : double.PositiveInfinity;
                    }
                    else if (!opening &&
                             flowHeight < pageSettings.HeightPoints - pageSettings.MarginTop - pageSettings.MarginBottom &&
                             element is FloatingShapeElement {VerticalAnchor: VerticalAnchor.Page or VerticalAnchor.Margin} or
                                 FloatingImageElement {VerticalAnchor: VerticalAnchor.Page or VerticalAnchor.Margin} or
                                 FloatingChartElement {VerticalAnchor: VerticalAnchor.Page or VerticalAnchor.Margin})
                    {
                        pagePlaced.Add(element);
                    }
                }

                if (pagePlaced.Count > 0)
                {
                    styles.Add("position: relative");
                }

                if (styles.Count == 0)
                {
                    WriteSections(elements, 0, start, end);
                }
                else
                {
                    Indent(0).Append("<div style=\"").Append(string.Join("; ", styles)).Append("\">\n");
                    WriteSections(elements, 1, start, end);
                    Indent(0).Append("</div>\n");
                }

                wrapOpen = false;
                for (var index = start; index < end; index++)
                {
                    if (elements[index] is FloatingImageElement {WrapType: WrapType.Square or WrapType.Tight or WrapType.Through})
                    {
                        wrapOpen = true;
                        break;
                    }
                }

                start = end;
            }

            pagePlaced.Clear();
            offPaper.Clear();
        }

        // The section the body is in as it is written: the document's first, then each break's next.
        PageSettings? section;

        // A page's elements, section by section: the stretch of a section set in columns (w:cols) is
        // one block the browser sets in as many columns, as far apart, so a newsletter reads across
        // its columns rather than down one. The columns balance within the block, as Word balances
        // the columns before a continuous break; a page's are split where it ends.
        void WriteSections(IReadOnlyList<DocumentElement> elements, int depth, int start, int end)
        {
            var segmentStart = start;
            for (var index = start; index < end; index++)
            {
                if (elements[index] is SectionBreakElement {NewSectionSettings: { } next})
                {
                    if (options.WritesSectionHeadersAndFooters &&
                        section != null)
                    {
                        // The section's footer before its break, the next one's header after.
                        WriteColumns(elements, depth, segmentStart, index);
                        WriteSectionFooter(section, next, depth);
                        WriteColumns(elements, depth, index, index + 1);
                        WriteSectionHeader(section, next, depth);
                    }
                    else
                    {
                        WriteColumns(elements, depth, segmentStart, index + 1);
                    }

                    section = next;
                    segmentStart = index + 1;
                }
            }

            WriteColumns(elements, depth, segmentStart, end);
        }

        // Where one section ends (HtmlExportOptions.SectionHeadersAndFooters): its footer, when the
        // next section shows another, else the same footer is still to come.
        void WriteSectionFooter(PageSettings ending, PageSettings next, int depth)
        {
            if (SectionBand(ending, footer: true) is not { } footer ||
                ReferenceEquals(footer, SectionBand(next, footer: true)))
            {
                return;
            }

            Indent(depth).Append("<footer class=\"doc-footer\">\n");
            flowPageTop = ending.HeightPoints - ending.MarginBottom;
            WriteElements(footer.Elements, depth + 1);
            flowPageTop = null;
            Indent(depth).Append("</footer>\n");
        }

        // Where the next section starts: its header, when the section before showed another.
        void WriteSectionHeader(PageSettings ending, PageSettings next, int depth)
        {
            if (SectionBand(next, footer: false) is not { } header ||
                ReferenceEquals(header, SectionBand(ending, footer: false)))
            {
                return;
            }

            Indent(depth).Append("<header class=\"doc-header\">\n");
            WriteElements(header.Elements, depth + 1);
            Indent(depth).Append("</header>\n");
        }

        void WriteColumns(IReadOnlyList<DocumentElement> elements, int depth, int start, int end)
        {
            if (start >= end)
            {
                return;
            }

            if (section is not {ColumnCount: > 1} columns || slideDeck)
            {
                WriteElements(elements, depth, start, end);
                return;
            }

            Indent(depth).Append($"<div style=\"column-count: {columns.ColumnCount}; column-gap: {Length(columns.ColumnSpacing)}\">\n");
            WriteElements(elements, depth + 1, start, end);
            Indent(depth).Append("</div>\n");
        }

        // A drawing hung off a paragraph so far below it that it starts past the foot of the
        // anchor's page is not on the paper: Word's page leaves it off, where the export, which
        // places it from its anchor's place in the flow, drew it and held the page open to it.
        // wedding/02's and wedding/08's near-white fold rules hang 700pt and 341pt under their
        // last paragraphs, and each export ran a third longer than its text. Judged on a FLOOR of
        // the flow — a line a paragraph, a table row's margins and declared height — and only on
        // a page whose floor fits one page of the document, so the anchor is known to be on it.
        void MarkOffPaper(IReadOnlyList<DocumentElement> elements, int start, int end)
        {
            offPaper.Clear();
            var room = pageSettings.HeightPoints - pageSettings.MarginTop - pageSettings.MarginBottom;
            var floor = 0.0;
            List<DocumentElement> below = [];
            for (var index = start; index < end; index++)
            {
                var element = elements[index];
                switch (element)
                {
                    case ParagraphElement or TableElement:
                        floor += FlowFloor(element);
                        break;
                    case FloatingShapeElement {VerticalAnchor: VerticalAnchor.Paragraph or VerticalAnchor.Line} or
                        FloatingImageElement {VerticalAnchor: VerticalAnchor.Paragraph or VerticalAnchor.Line}:
                        if (AbsoluteExtent(element) is { } extent &&
                            pageSettings.MarginTop + floor + extent.Top >= pageSettings.HeightPoints)
                        {
                            below.Add(element);
                        }

                        break;
                }
            }

            if (floor <= room)
            {
                offPaper.UnionWith(below);
                return;
            }

            // Past a page of content the floor cannot say which page the anchor is on, so the
            // layout is asked where each drawing that could fall off the paper stands: wedding/02's
            // rule hangs off the paragraph after two pages of cards with no break between them.
            // Only a drawing hung further below its paragraph than the bottom margin can fall off
            // from any place on its page, so most documents never lay out.
            foreach (var element in below)
            {
                if (AbsoluteExtent(element) is { } extent &&
                    extent.Top >= pageSettings.MarginBottom &&
                    LaidOutTop(element) is { } top &&
                    top >= pageSettings.HeightPoints)
                {
                    offPaper.Add(element);
                }
            }
        }

        // Where the layout placed each floating shape and picture, from its page's top, by the
        // element itself (a picture by its image's bytes, as PagedDocument.Pictures finds one).
        // Laid out on first use, once per export.
        Dictionary<object, float>? laidOutTops;

        float? LaidOutTop(DocumentElement element)
        {
            if (source == null)
            {
                return null;
            }

            if (laidOutTops == null)
            {
                laidOutTops = new(ReferenceEqualityComparer.Instance);
                var measurer = LayoutFonts.Measurer(LineFonts, DefaultFontSettings.FontWidthScale, source.Compatibility);
                var laidOut = new Fragmenter(measurer, source.Compatibility).Layout(
                    source.Elements,
                    source.PageSettings,
                    source.Header,
                    source.Footer,
                    source.FirstPageHeader,
                    source.FirstPageFooter,
                    source.EvenPageHeader,
                    source.EvenPageFooter,
                    bookmarks: source.Bookmarks,
                    cancel: options.Cancellation);
                foreach (var page in laidOut.Pages)
                {
                    foreach (var item in page.Items)
                    {
                        object? key = item switch
                        {
                            PlacedShape shape => shape.Shape,
                            PlacedImage {Shape: { } shape} => shape,
                            PlacedImage {Data: { } data} => data,
                            _ => null
                        };
                        if (key != null)
                        {
                            laidOutTops.TryAdd(key, item.Y);
                        }
                    }
                }
            }

            object lookup = element switch
            {
                FloatingImageElement image => image.ImageData,
                _ => element
            };
            if (laidOutTops.TryGetValue(lookup, out var top))
            {
                return top;
            }

            return null;
        }

        // The least a paragraph or table can stand. A paragraph is its spacing and a line of its
        // mark's size, which any line of text is at least; a table row is its declared height, or
        // its cells' margins round the tallest cell's floor, whichever is more.
        static double FlowFloor(DocumentElement element)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    return paragraph.Properties.SpacingBeforePoints + paragraph.Properties.SpacingAfterPoints +
                           (paragraph.Properties.ParagraphMarkFontSizePoints ?? defaultBodyFontSizePoints);
                case TableElement table:
                    var height = 0.0;
                    foreach (var row in table.Rows)
                    {
                        var (rowTop, rowBottom) = TableLayout.RowVerticalPadding(row, table.Properties);
                        var declared = row.HeightPoints is { } declaredHeight and > 0
                            ? declaredHeight + (row.IsExactHeight ? rowBottom : rowTop + rowBottom)
                            : 0;
                        var content = row.IsExactHeight
                            ? 0
                            : row.Cells
                                .Where(_ => _.Properties.VerticalMerge == VerticalMergeType.None)
                                .Select(_ => _.Content.Sum(FlowFloor))
                                .DefaultIfEmpty(0)
                                .Max();
                        height += Math.Max(declared, rowTop + content + rowBottom);
                    }

                    return height;
                default:
                    return 0;
            }
        }

        // An overestimate of how tall a paragraph sets, to tell whether the text before a float
        // still fits on one page: its spacing, and a line of 1.2 ems for every half-em of
        // characters across the measure.
        double RoughHeight(ParagraphElement paragraph)
        {
            var size = paragraph.Runs.Count > 0 ? paragraph.Runs.Max(_ => _.Properties.FontSizePoints) : 11;
            var characters = paragraph.Runs.Sum(_ => _.Text.Length);
            var lines = Math.Max(1, Math.Ceiling(characters * size / 2 / Math.Max(1, pageSettings.ContentWidth)));
            return paragraph.Properties.SpacingBeforePoints + paragraph.Properties.SpacingAfterPoints + lines * size * 1.2;
        }

        // The index one past the page that starts at `start`: just after the break that ends it,
        // or at the paragraph that breaks before itself — less the floating art declared directly
        // ahead of that paragraph, which is its own (the parser writes a drawing just before the
        // paragraph it is anchored to) and so belongs to the page it starts. A continuous section
        // break and a column break end no page.
        static int PageEnd(IReadOnlyList<DocumentElement> elements, int start)
        {
            for (var index = start; index < elements.Count; index++)
            {
                switch (elements[index])
                {
                    case PageBreakElement:
                    case SectionBreakElement
                    {
                        BreakType:
                        SectionBreakType.NextPage or
                        SectionBreakType.EvenPage or
                        SectionBreakType.OddPage
                    }:
                        return index + 1;
                    case ParagraphElement {Properties.PageBreakBefore: true}:
                        var boundary = index;
                        while (boundary > start &&
                               elements[boundary - 1] is FloatingShapeElement or FloatingImageElement or FloatingTextBoxElement or FloatingWordArtElement)
                        {
                            boundary--;
                        }

                        if (boundary > start)
                        {
                            return boundary;
                        }

                        break;
                }
            }

            return elements.Count;
        }

        /// <summary>
        /// The room a page's floating art needs beyond what its text takes: how far above the
        /// page's first content it reaches, and how far below. Both are measured from the art's
        /// own place in the flow, which is where its page's content starts for the art a page
        /// opens with — the template shape, every drawing hung off the first paragraph — and
        /// further down for the rest, so the reach below is a lower bound: the page is never held
        /// open further than its art goes. Only the art a page opens with counts upward, since
        /// anything anchored lower reaches up into its own page.
        ///
        /// The first page has the body's top padding for what reaches up, and the last has its
        /// bottom padding for what reaches into the bottom margin, so neither is reserved twice.
        /// </summary>
        (double Above, double Below) PageReserve(IReadOnlyList<DocumentElement> elements, int start, int end, bool first, bool last)
        {
            var above = 0.0;
            var below = 0.0;
            var opening = true;
            for (var index = start; index < end; index++)
            {
                if (offPaper.Contains(elements[index]))
                {
                    continue;
                }

                if (AbsoluteExtent(elements[index]) is not { } extent)
                {
                    opening = false;
                    continue;
                }

                below = Math.Max(below, extent.Bottom);
                if (opening)
                {
                    above = Math.Max(above, -extent.Top);
                }
            }

            if (last)
            {
                below = Math.Min(below, pageSettings.HeightPoints - pageSettings.MarginTop - pageSettings.MarginBottom);
            }

            return (first ? 0 : Math.Min(above, pageSettings.MarginTop), below);
        }

        // Where a body-level element placed absolutely starts and ends, from its place in the
        // flow, or null for anything that takes part in the flow. Mirrors the boxes WriteShape,
        // WriteAbsoluteImage and WriteAbsoluteTextBox position.
        (double Top, double Bottom)? AbsoluteExtent(DocumentElement element)
        {
            while (true)
            {
                switch (element)
                {
                    case FloatingShapeElement shape:
                    {
                        var (pageLeft, pageTop, _, height) = ShapeBox(shape, pageSettings);
                        var top = FloatOrigin(pageLeft, pageTop, shape.VerticalAnchor).Top;
                        return (top, top + height);
                    }
                    case FloatingImageElement
                    {
                        WrapType: WrapType.None
                    } image:
                    {
                        var top = FloatOrigin(0, PageTop(image.VerticalAnchor, image.VerticalPositionPoints), image.VerticalAnchor).Top;
                        return (top, top + image.HeightPoints);
                    }
                    case FloatingTextBoxElement {WrapType: WrapType.None} textBox:
                        element = TextBoxShape(textBox);
                        continue;
                    default:
                        return null;
                }
            }
        }

        public void WriteElements(IReadOnlyList<DocumentElement> elements, int depth) =>
            WriteElements(elements, depth, 0, elements.Count);

        // Not written: what is off the paper, and a paragraph accepting or rejecting its tracked
        // changes takes away whole (HtmlExportOptions.TrackedChanges).
        bool Skipped(DocumentElement element) =>
            offPaper.Contains(element) ||
            element is ParagraphElement paragraph && Withdrawn(paragraph);

        // A paragraph whose mark and every run the same tracked change made: deleted, when accepted;
        // inserted, when rejected. Word takes the paragraph away whole, where writing what is left of
        // it would leave an empty one.
        bool Withdrawn(ParagraphElement paragraph)
        {
            var removed = Removed();
            return removed != TrackedRevision.None &&
                   paragraph.MarkRevision == removed &&
                   paragraph.Runs.All(_ => _.Properties.Revision == removed || _.Text.Length == 0 && _.InlineImageData == null);
        }

        // The tracked change HtmlExportOptions.TrackedChanges takes away: deleted text when accepted,
        // inserted text when rejected, and nothing for markup or Word's printed look.
        TrackedRevision Removed() =>
            options.TrackedChanges switch
            {
                HtmlTrackedChanges.Accepted => TrackedRevision.Deleted,
                HtmlTrackedChanges.Rejected => TrackedRevision.Inserted,
                _ => TrackedRevision.None
            };

        // Whether the paragraph at index loses its mark to the change taken away and has a paragraph after
        // it to join: what is left of it is written whole (Withdrawn), and a mark before a table or at the
        // end of the elements has nothing to join (Word records no deletion of a mark before a table).
        bool JoinsNext(IReadOnlyList<DocumentElement> elements, int index, int end) =>
            elements[index] is ParagraphElement paragraph &&
            Removed() is var removed and not TrackedRevision.None &&
            paragraph.MarkRevision == removed &&
            !Withdrawn(paragraph) &&
            index + 1 < end &&
            elements[index + 1] is ParagraphElement;

        // The elements from start to end with each paragraph whose mark the change took away joined to the
        // paragraph after it, as Word joins them when the change is accepted or rejected. The joined
        // paragraph keeps the FIRST one's properties, its style and alignment and indents, and ends with the
        // second's mark (which may join on in turn). Word-probed over COM (Word 16, 2026-12-15): with the
        // first paragraph's mark deleted under tracking, accepting left one paragraph in the first's
        // Heading 1, centred and indented 36pt, whichever of Heading 1 or Normal the second was in, as
        // deleting the mark untracked does; Word had already set the second in the first's properties, under
        // a w:pPrChange. An Enter typed under tracking and rejected joined the two the same way. A paragraph
        // deleted whole, its text and its mark, leaves the next as it was (Withdrawn, Skipped).
        List<DocumentElement> Joined(IReadOnlyList<DocumentElement> elements, int start, int end)
        {
            var joined = new List<DocumentElement>(end - start);
            for (var index = start; index < end; index++)
            {
                if (!JoinsNext(elements, index, end))
                {
                    joined.Add(elements[index]);
                    continue;
                }

                var first = (ParagraphElement) elements[index];
                var runs = new List<Run>(first.Runs);
                var last = first;
                while (JoinsNext(elements, index, end))
                {
                    index++;
                    last = (ParagraphElement) elements[index];
                    runs.AddRange(last.Runs);
                }

                // A heading's id, given ahead for the contents that link to it (GatherContents), is the
                // first paragraph's, as its properties are.
                if (givenHeadingIds != null &&
                    givenHeadingIds.TryGetValue(first.Runs, out var headingId))
                {
                    givenHeadingIds[runs] = headingId;
                }

                joined.Add(
                    new ParagraphElement
                    {
                        Runs = runs,
                        Properties = first.Properties,
                        IsAnchorOnlyMark = first.IsAnchorOnlyMark && last.IsAnchorOnlyMark,
                        PropertiesRevised = first.PropertiesRevised,
                        MarkRevised = last.MarkRevised,
                        MarkRevision = last.MarkRevision,
                        Source = first.Source
                    });
            }

            return joined;
        }

        bool JoinsAny(IReadOnlyList<DocumentElement> elements, int start, int end)
        {
            for (var index = start; index < end; index++)
            {
                if (JoinsNext(elements, index, end))
                {
                    return true;
                }
            }

            return false;
        }

        void WriteElements(IReadOnlyList<DocumentElement> elements, int depth, int start, int end)
        {
            if (JoinsAny(elements, start, end))
            {
                var joined = Joined(elements, start, end);
                WriteElements(joined, depth, 0, joined.Count);
                return;
            }

            for (var index = start; index < end; index++)
            {
                var element = elements[index];
                if (Skipped(element))
                {
                    continue;
                }

                if (OutputExceeded())
                {
                    return;
                }

                // A table of contents' entries are a <nav>: Word's own, or written afresh from the
                // headings (HtmlExportOptions.RegenerateTableOfContents).
                if (!writingContents &&
                    IsContentsGroup(elements, index))
                {
                    var contentsEnd = index;
                    while (contentsEnd < end &&
                           !Skipped(elements[contentsEnd]) &&
                           DocumentExportHelpers.IsContentsEntry(elements[contentsEnd]))
                    {
                        contentsEnd++;
                    }

                    Indent(depth).Append("<nav aria-label=\"Table of contents\">\n");
                    if (contents is {Count: > 0})
                    {
                        WriteContents(contents, depth + 1, nested: false);
                    }
                    else
                    {
                        writingContents = true;
                        WriteElements(elements, depth + 1, index, contentsEnd);
                        writingContents = false;
                    }

                    Indent(depth).Append("</nav>\n");
                    index = contentsEnd - 1;
                    continue;
                }

                if (DocumentExportHelpers.IsListItem(element))
                {
                    var items = new List<ParagraphElement>();
                    while (index < end &&
                           DocumentExportHelpers.IsListItem(elements[index]))
                    {
                        items.Add((ParagraphElement) elements[index]);
                        index++;
                    }

                    index--;
                    WriteList(DocumentExportHelpers.BuildListForest(SpacedItems(items)), depth);
                    continue;
                }

                // A caption beside what it names: a figure's (below it by Word's default, else
                // above) makes the two a <figure>, and a table's (above it by default, else below)
                // becomes the table's <caption>.
                var following = index + 1 < end && !Skipped(elements[index + 1]) ? elements[index + 1] : null;
                if (following != null &&
                    DocumentExportHelpers.IsFigureContent(element) &&
                    DocumentExportHelpers.IsCaption(following))
                {
                    WriteFigure((ParagraphElement) element, (ParagraphElement) following, captionFirst: false, depth);
                    index++;
                    continue;
                }

                if (following != null &&
                    DocumentExportHelpers.IsCaption(element))
                {
                    if (DocumentExportHelpers.IsFigureContent(following))
                    {
                        WriteFigure((ParagraphElement) following, (ParagraphElement) element, captionFirst: true, depth);
                        index++;
                        continue;
                    }

                    if (following is TableElement captionedTable)
                    {
                        tableCaption = ((ParagraphElement) element, false);
                        WriteBlock(captionedTable, depth);
                        tableCaption = null;
                        index++;
                        continue;
                    }
                }

                if (element is TableElement tableAbove &&
                    following != null &&
                    DocumentExportHelpers.IsCaption(following) &&
                    !(index + 2 < end && elements[index + 2] is TableElement))
                {
                    tableCaption = ((ParagraphElement) following, true);
                    WriteBlock(tableAbove, depth);
                    tableCaption = null;
                    index++;
                    continue;
                }

                // Terms and descriptions in a row (DocumentExportHelpers.DefinitionRole) are a <dl>,
                // when there is at least one of each.
                if (DocumentExportHelpers.DefinitionRole(element) != null)
                {
                    var definitions = new List<ParagraphElement>();
                    var groupEnd = index;
                    while (groupEnd < end &&
                           !Skipped(elements[groupEnd]) &&
                           DocumentExportHelpers.DefinitionRole(elements[groupEnd]) != null)
                    {
                        definitions.Add((ParagraphElement) elements[groupEnd]);
                        groupEnd++;
                    }

                    if (definitions.Any(_ => DocumentExportHelpers.DefinitionRole(_) == false) &&
                        definitions.Any(_ => DocumentExportHelpers.DefinitionRole(_) == true))
                    {
                        WriteDefinitionList(definitions, depth);
                        index = groupEnd - 1;
                        continue;
                    }
                }

                if (DocumentExportHelpers.IsCodeParagraph(element, monospaceBody))
                {
                    var lines = new List<ParagraphElement>();
                    while (index < end &&
                           !Skipped(elements[index]) &&
                           DocumentExportHelpers.IsCodeParagraph(elements[index], monospaceBody))
                    {
                        lines.Add((ParagraphElement) elements[index]);
                        index++;
                    }

                    index--;
                    if (DocumentExportHelpers.IsCodeBlock(lines))
                    {
                        WriteCodeBlock(lines, depth);
                        continue;
                    }
                }

                if (element is ParagraphElement quoteParagraph &&
                    DocumentExportHelpers.IsQuote(quoteParagraph.Properties))
                {
                    var quoteItems = new List<ParagraphElement>();
                    while (index < end &&
                           elements[index] is ParagraphElement candidate &&
                           DocumentExportHelpers.IsQuote(candidate.Properties))
                    {
                        quoteItems.Add(candidate);
                        index++;
                    }

                    index--;
                    WriteBlockQuote(quoteItems, depth);
                    continue;
                }

                var previous = index > start ? elements[index - 1] as ParagraphElement : null;
                var next = index + 1 < end ? elements[index + 1] as ParagraphElement : null;
                borderGroupPrevious = previous?.Properties;
                borderGroupNext = next?.Properties;
                WriteBlock(element is ParagraphElement paragraph ? WithContextualSpacing(paragraph, previous, next) : element, depth);
                borderGroupPrevious = null;
                borderGroupNext = null;
            }
        }

        /// <summary>
        /// The paragraph with what <c>w:contextualSpacing</c> leaves of its spacing against its
        /// neighbours, by the rule the layout engine was probed to (<see cref="ParagraphGap"/>):
        /// a paragraph that opts in drops its space-after against a following paragraph of its
        /// own style and its space-before against a preceding one, whether or not the neighbour
        /// opts in. Both halves matter: business-plans/10's two cover lines each carry 342pt
        /// before, and kept between them it drops the second off the cover art, white on white.
        ///
        /// A browser collapses the margins that are left to the larger of the two, which is
        /// Word's <c>max(after, before)</c>. Word takes that maximum over the first paragraph's
        /// DECLARED after even where it was dropped, so the second paragraph's before is cut
        /// down by it.
        /// </summary>
        // A list's items with the spacing Word leaves between them (WithContextualSpacing), each
        // against the items either side. What is before the first and after the last is the
        // list's own margin.
        static List<ParagraphElement> SpacedItems(List<ParagraphElement> items)
        {
            var spaced = new List<ParagraphElement>(items.Count);
            for (var index = 0; index < items.Count; index++)
            {
                spaced.Add(WithContextualSpacing(
                    items[index],
                    index > 0 ? items[index - 1] : null,
                    index < items.Count - 1 ? items[index + 1] : null));
            }

            return spaced;
        }

        static ParagraphElement WithContextualSpacing(ParagraphElement paragraph, ParagraphElement? previous, ParagraphElement? next)
        {
            var properties = paragraph.Properties;
            var before = properties.SpacingBeforePoints;
            var after = properties.SpacingAfterPoints;
            var styleKey = ParagraphGap.StyleKey(properties);
            if (previous != null &&
                ParagraphGap.StyleKey(previous.Properties) == styleKey)
            {
                if (properties.ContextualSpacing)
                {
                    before = 0;
                }
                else if (previous.Properties.ContextualSpacing)
                {
                    before = Math.Max(0, before - previous.Properties.SpacingAfterPoints);
                }
            }

            if (properties.ContextualSpacing &&
                next != null &&
                ParagraphGap.StyleKey(next.Properties) == styleKey)
            {
                after = 0;
            }

            if (before == properties.SpacingBeforePoints &&
                after == properties.SpacingAfterPoints)
            {
                return paragraph;
            }

            return new()
            {
                Runs = paragraph.Runs,
                Properties = properties with
                {
                    SpacingBeforePoints = before,
                    SpacingAfterPoints = after
                },
                IsAnchorOnlyMark = paragraph.IsAnchorOnlyMark,
                IsCollapsedCellMark = paragraph.IsCollapsedCellMark,
                IsSectionBreakMark = paragraph.IsSectionBreakMark
            };
        }

        void WriteBlock(DocumentElement element, int depth)
        {
            options.Cancellation.ThrowIfCancellationRequested();
            Spill();
            switch (element)
            {
                case ParagraphElement paragraph:
                    // w:pageBreakBefore starts the paragraph's page when printed, as a page break
                    // before it would.
                    if (paragraph.Properties.PageBreakBefore)
                    {
                        Indent(depth).Append(pageBreak).Append('\n');
                    }

                    WriteParagraph(paragraph, depth);
                    break;
                case TableElement table:
                    WriteTable(table, depth);
                    break;
                case ImageElement image:
                    WriteImageParagraph(Picture(image), depth);
                    break;
                case FloatingImageElement floatingImage:
                    WriteFloatingImage(floatingImage, depth);
                    break;
                case HorizontalRuleElement:
                    Indent(depth).Append("<hr />\n");
                    break;
                case FloatingTextBoxElement {WrapType: WrapType.None} floatingTextBox:
                    WriteAbsoluteTextBox(floatingTextBox, depth);
                    break;
                case FloatingTextBoxElement textBox:
                    // In-flow placement (the reflowable export's model for wrapped text boxes),
                    // but with the box's own chrome — its fill and frame are what make a quote
                    // box or panel read as one (they were dropped, leaving bare paragraphs).
                    // A box with nothing visible in it stays a bare div, so an empty one costs
                    // the flow nothing.
                    var hasVisibleContent = textBox
                        .Content
                        .Any(_ => _ is not ParagraphElement contentParagraph ||
                                  !IsBlankForHtml(contentParagraph));
                    Indent(depth).Append(hasVisibleContent ? TextBoxOpenTag(textBox, positionStyle: null) : "<div>").Append('\n');
                    WriteElements(textBox.Content, depth + 1);
                    Indent(depth).Append("</div>\n");
                    break;
                case PositionedFrameElement frame:
                    Indent(depth).Append(FrameOpenTag(frame)).Append('\n');
                    WriteElements(frame.Content, depth + 1);
                    Indent(depth).Append("</div>\n");
                    break;
                case ContentControlElement contentControl:
                    WriteContentControl(contentControl, depth);
                    break;
                case WordArtElement wordArt:
                    WriteInlineWordArt(wordArt, depth);
                    break;
                case FloatingWordArtElement floatingWordArt:
                    WriteFloatingWordArt(floatingWordArt, depth);
                    break;
                case TextFormFieldElement textField:
                    WriteTextParagraph(textField.Value.Length > 0 ? textField.Value : textField.DefaultText ?? "", depth);
                    break;
                case DropDownFormFieldElement dropDown:
                    WriteTextParagraph(SelectedItem(dropDown), depth);
                    break;
                case CheckBoxFormFieldElement checkBox:
                    WriteTextParagraph(checkBox.Checked ? "☑" : "☐", depth);
                    break;
                case FloatingShapeElement shape:
                    WriteShape(shape, depth);
                    break;
                case FloatingChartElement chart:
                    WriteChart(chart, depth);
                    break;
                case InkElement:
                    options.OnWarning?.Invoke(
                        new(
                            WarningKind.UnsupportedElement,
                            $"{element.GetType().Name} cannot be represented in reflowable HTML and was dropped."));
                    break;
                // A page break the author put in, and a section that starts a page, start one when
                // the page is printed: an empty block, so the screen shows nothing. A break the
                // parser made from Word's record of where its pages fell is no break of the
                // author's, and the export's lines do not fall where Word's did. Column and line
                // breaks have nothing to break in reflowable HTML.
                case PageBreakElement {FromPaginationHint: false}:
                case SectionBreakElement {BreakType: SectionBreakType.NextPage or SectionBreakType.EvenPage or SectionBreakType.OddPage}:
                    Indent(depth).Append(pageBreak).Append('\n');
                    break;
            }
        }

        const string pageBreak = "<div style=\"break-after: page\"></div>";

        void WriteParagraph(ParagraphElement paragraph, int depth)
        {
            TakeAnchors(paragraph.Runs);
            if (IsBlankForHtml(paragraph))
            {
                // Word's letter/résumé templates space their blocks (date, address, greeting, body
                // paragraphs, closing) with EMPTY paragraphs rather than paragraph spacing, and each
                // is a real line. Silently dropping them — the obvious "skip empty blocks" move —
                // collapses those gaps (cover-letters run together). Emit a one-line spacer instead,
                // carrying the paragraph's own before/after spacing; the &nbsp; forces the line box a
                // bare <p> would collapse. Matches the raster/PDF backends, which lay the empty line
                // out at its font height, which is the paragraph MARK's, and in its face's own line
                // as a heading's is (HeadingLineEms): the line holds nothing but its strut, so the
                // em it scales is the mark's. labels/04's three spacers under a 9pt Century Gothic
                // docDefaults stood at the stylesheet's 11pt em and set its labels 6pt low; at the
                // mark's em alone they set them 8pt high.
                Indent(depth).Append("<p");
                var markSize = paragraph.Properties.ParagraphMarkFontSizePoints;
                AppendParagraphStyle(
                    paragraph.Properties,
                    fontSizePoints: markSize is { } size && Math.Abs(size - defaultBodyFontSizePoints) > 0.01 ? size : null,
                    lineEms: markSize == null ? null : SlideLineEms(paragraph) ?? FaceLineEms(paragraph.Properties.ParagraphMarkFontFamily, paragraph.Properties.ParagraphMarkRunProperties?.Bold ?? false));
                builder.Append('>');
                WritePendingAnchors();
                builder.Append("&nbsp;</p>\n");
                return;
            }

            var level = DocumentExportHelpers.TryGetHeadingLevel(paragraph.Properties);
            if (level != null)
            {
                Indent(depth);
                AppendHeading(paragraph, level.Value);
                builder.Append('\n');
                return;
            }

            if (TryWriteTabbedParagraph(paragraph, depth, pageSettings.ContentWidth))
            {
                return;
            }

            Indent(depth).Append("<p");
            if (SlideLineEms(paragraph) is { } slideEms)
            {
                // A slide paragraph's line scales its text's em, so its one size is lifted onto the
                // block as a heading's is (AppendHeading): left at the stylesheet's 11pt, the strut
                // would hold a smaller text's line open.
                var size = UniformRunFontSize(paragraph.Runs);
                AppendParagraphStyle(
                    paragraph.Properties,
                    fontSizePoints: size is { } uniform && Math.Abs(uniform - defaultBodyFontSizePoints) > 0.01 ? uniform : null,
                    lineEms: slideEms);
            }
            else
            {
                AppendParagraphStyle(paragraph.Properties, extraStyle: MarginDropCapStyle(paragraph));
            }

            builder.Append('>');
            AppendInline(paragraph.Runs);
            builder.Append("</p>\n");
        }

        // A paragraph that lays its content out against DECLARED tab stops — a TOC entry with a
        // dot leader to a right stop, a multi-column row of left stops, a decimal figure column, a
        // signature underline — reflows as flex boxes sized from the stops, instead of collapsing
        // every tab to a single space. Only declared stops are handled: a tab riding the default
        // 36pt grid lands wherever the text before it ends, which a reflowing export cannot know.
        // Tabs pair with stops in declaration order (the common authoring shape — each of the
        // corpus fixtures declares exactly one stop per tab); a paragraph with more tabs than
        // stops, or a mid-line right/decimal stop that is not the final tab, keeps the fallback.
        //
        // `measure` is the width the paragraph is set in — the page's content width in the flow,
        // the cell's inside a table — which is what decides whether a right stop stands at the
        // right edge. Word draws a stop past that edge AT the edge, so anything from 40pt short
        // of it outward is the edge. A paragraph in a cell (`inCell`) is written without the
        // flow's indent and line break, as the rest of a cell's content is.
        bool TryWriteTabbedParagraph(ParagraphElement paragraph, int depth, double measure, bool inCell = false)
        {
            var properties = paragraph.Properties;
            if (properties.TabStops.Count == 0)
            {
                return false;
            }

            var stops = new List<TabStop>();
            var barStops = new List<TabStop>();
            foreach (var stop in properties.TabStops)
            {
                if (stop.Alignment == TabAlignment.Bar)
                {
                    barStops.Add(stop);
                }
                else
                {
                    stops.Add(stop);
                }
            }

            stops.Sort((a, b) => a.PositionPoints.CompareTo(b.PositionPoints));
            if (stops.Count == 0 &&
                barStops.Count == 0)
            {
                return false;
            }

            var segments = new List<List<Run>>
            {
                new()
            };
            foreach (var run in paragraph.Runs)
            {
                if (run.IsTab)
                {
                    segments.Add([]);
                }
                else if (run.InlineImageData != null ||
                         run.InlineShapeGroup != null ||
                         run.InlineChart != null)
                {
                    // Images inside a flex row would become flex items and shift; leave those
                    // paragraphs on the plain path.
                    return false;
                }
                else
                {
                    segments[^1].Add(run);
                }
            }

            if (stops.Count == 0)
            {
                // Bar stops only (bar_tabs): the bars are vertical rules at their positions,
                // independent of any tab characters, and the tabs themselves ride the default
                // grid — approximated as a fixed gap, since a reflowing export cannot know where
                // the grid lands. The rules are absolutely positioned children of the paragraph.
                OpenTabbedParagraph(depth, inCell);
                AppendParagraphStyle(properties, extraStyle: "position: relative");
                builder.Append('>');
                foreach (var bar in barStops)
                {
                    builder.Append("<span style=\"position: absolute; top: 0; bottom: 0; border-left: 0.75pt solid currentColor; left: ")
                        .Append(Length(bar.PositionPoints))
                        .Append("\"></span>");
                }

                for (var i = 0; i < segments.Count; i++)
                {
                    AppendInline(segments[i]);
                    if (i < segments.Count - 1)
                    {
                        builder.Append("<span style=\"display: inline-block; min-width: 18pt\"></span>");
                    }
                }

                builder.Append(inCell ? "</p>" : "</p>\n");
                return true;
            }

            var tabCount = segments.Count - 1;
            if (tabCount == 0 || ReachableStops(segments, stops, properties) is not { } reached)
            {
                return false;
            }

            stops = reached;

            // A right/decimal stop short of the right edge right-justifies the FOLLOWING segment
            // inside the span up to the stop, consuming two segments at once — only supportable
            // as the final tab.
            for (var i = 0; i < tabCount - 1; i++)
            {
                var stop = stops[i];
                if (stop.Alignment is
                        TabAlignment.Right or
                        TabAlignment.Decimal &&
                    stop.PositionPoints < measure - 40)
                {
                    return false;
                }
            }

            OpenTabbedParagraph(depth, inCell);
            AppendParagraphStyle(properties, extraStyle: "display: flex");
            builder.Append('>');
            WriteTabbedSegments(segments, stops, TextContext.Body, measure);
            builder.Append(inCell ? "</p>" : "</p>\n");
            return true;
        }

        void OpenTabbedParagraph(int depth, bool inCell)
        {
            if (!inCell)
            {
                Indent(depth);
            }

            builder.Append("<p");
        }

        // The flex-item spans of a tabbed paragraph, written into an already-opened
        // `display: flex` element (a <p> or a heading).
        void WriteTabbedSegments(List<List<Run>> segments, List<TabStop> stops, TextContext context, double measure)
        {
            var start = 0.0;
            var index = 0;
            while (index < segments.Count)
            {
                var isLastSegment = index == segments.Count - 1;
                if (isLastSegment)
                {
                    builder.Append("<span>");
                    AppendInline(segments[index], context);
                    builder.Append("</span>");
                    index++;
                    continue;
                }

                var stop = stops[index];
                if (stop.Alignment is
                    TabAlignment.Right or
                    TabAlignment.Decimal)
                {
                    if (stop.PositionPoints >= measure - 40)
                    {
                        // The stop sits at (or near) the content's right edge: a stretching filler
                        // pushes the rest of the line flush right, carrying the leader as a rule.
                        builder.Append("<span>");
                        AppendInline(segments[index], context);
                        builder.Append("</span><span style=\"flex: 1; ").Append(LeaderStyle(stop.Leader)).Append("\"></span>");
                        start = stop.PositionPoints;
                        index++;
                    }
                    else
                    {
                        // Mid-line right/decimal stop (guarded above to be the final tab): the box
                        // runs from the previous stop to this one, this segment at its left edge
                        // and the next right-justified at the stop. Decimal alignment degrades to
                        // right alignment, which coincides with it whenever the column's values
                        // carry the same number of fraction digits.
                        builder.Append("<span style=\"display: inline-flex; justify-content: space-between; min-width: ")
                            .Append(Length(stop.PositionPoints - start))
                            .Append("\"><span>");
                        AppendInline(segments[index], context);
                        builder.Append("</span><span>");
                        AppendInline(segments[index + 1], context);
                        builder.Append("</span></span>");
                        start = stop.PositionPoints;
                        index += 2;
                    }
                }
                else
                {
                    // Left stop (center approximated as left): this segment's box ends where the
                    // stop begins, so the next segment starts at the stop's position.
                    builder.Append("<span style=\"min-width: ")
                        .Append(Length(stop.PositionPoints - start))
                        .Append("\">");
                    AppendInline(segments[index], context);
                    builder.Append("</span>");
                    start = stop.PositionPoints;
                    index++;
                }
            }
        }

        // The tab-stop layout plan a HEADING can reuse: the sorted non-bar stops and per-tab run
        // segments, under the same restrictions the paragraph flex path applies — declared stops
        // only, tabs within the stop count, no inline images, mid-line right/decimal only as the
        // final tab. Null when the heading should keep the plain path. resumes/18's Experience
        // rows are the shape that demanded it: Heading2 declares a left stop and authors
        // "20XX – 20XX<tab>Senior Editor…", which collapsed to a single space-joined line.
        (List<List<Run>> Segments, List<TabStop> Stops)? PlanTabbedHeading(ParagraphElement paragraph)
        {
            if (paragraph.Properties.TabStops.Count == 0)
            {
                return null;
            }

            var stops = new List<TabStop>();
            foreach (var stop in paragraph.Properties.TabStops)
            {
                if (stop.Alignment != TabAlignment.Bar)
                {
                    stops.Add(stop);
                }
            }

            stops.Sort((a, b) => a.PositionPoints.CompareTo(b.PositionPoints));
            if (stops.Count == 0)
            {
                return null;
            }

            var segments = new List<List<Run>>
            {
                new()
            };
            foreach (var run in paragraph.Runs)
            {
                if (run.IsTab)
                {
                    segments.Add([]);
                }
                else if (run.InlineImageData != null ||
                         run.InlineShapeGroup != null ||
                         run.InlineChart != null)
                {
                    return null;
                }
                else
                {
                    segments[^1].Add(run);
                }
            }

            var tabCount = segments.Count - 1;
            if (tabCount == 0 || ReachableStops(segments, stops, paragraph.Properties) is not { } reached)
            {
                return null;
            }

            stops = reached;

            for (var i = 0; i < tabCount - 1; i++)
            {
                if (stops[i].Alignment is
                        TabAlignment.Right or
                        TabAlignment.Decimal &&
                    stops[i].PositionPoints < pageSettings.ContentWidth - 40)
                {
                    return null;
                }
            }

            return (segments, stops);
        }

        /// <summary>
        /// The stops a paragraph's tabs go to, one per tab in order, or null when a tab has no
        /// declared stop left to go to. A tab advances to the first stop PAST the pen, so a stop the
        /// text before it has already passed is skipped. The export measures nothing, so the pen
        /// is a lower bound — <see cref="leastAdvanceEm"/> an em for every character — and only a
        /// stop the text has certainly passed is skipped; one it may or may not have reached is
        /// taken. business-plans/13's contents style declares four
        /// stops, the first two 22pt and 25pt in for a number the entries do not carry: paired
        /// with the first, each entry's page number was boxed to the left of where its title
        /// ends and ran on against it.
        /// </summary>
        static List<TabStop>? ReachableStops(List<List<Run>> segments, List<TabStop> stops, ParagraphProperties properties)
        {
            var reached = new List<TabStop>();
            var pen = properties.LeftIndentPoints;
            var next = 0;
            for (var index = 0; index < segments.Count - 1; index++)
            {
                foreach (var run in segments[index])
                {
                    if (!run.Properties.Hidden)
                    {
                        pen += run.Text.Length * run.Properties.FontSizePoints * leastAdvanceEm;
                    }
                }

                while (next < stops.Count &&
                       stops[next].PositionPoints <= pen)
                {
                    next++;
                }

                if (next == stops.Count)
                {
                    return null;
                }

                reached.Add(stops[next]);
                pen = stops[next].PositionPoints;
                next++;
            }

            return reached;
        }

        // The least a character of running text can be taken to advance, in ems: under the
        // narrowest letters of a proportional face, so that a width built from it is never more
        // than the text really sets.
        const double leastAdvanceEm = 0.2;

        // The flex filler that stands in for a leader tab: a rule along the gap, lifted to sit
        // near the baseline. A leaderless tab keeps a minimum gap so the two sides never touch.
        static string LeaderStyle(TabLeader leader) => leader switch
        {
            TabLeader.Dot => "border-bottom: 1pt dotted currentColor; margin: 0 2pt 0.28em",
            TabLeader.Hyphen => "border-bottom: 1pt dashed currentColor; margin: 0 2pt 0.28em",
            TabLeader.MiddleDot => "border-bottom: 1pt dotted currentColor; margin: 0 2pt 0.4em",
            TabLeader.Underscore or TabLeader.Heavy => "border-bottom: 1pt solid currentColor; margin: 0 2pt 0.28em",
            _ => "min-width: 8pt"
        };

        // Emits a heading paragraph as <hN ...>...</hN> (no indent or trailing newline — the body
        // and cell emit paths bracket it differently).
        void AppendHeading(ParagraphElement paragraph, int level)
        {
            TakeAnchors(paragraph.Runs);
            var id = givenHeadingIds?.TryGetValue(paragraph.Runs, out var given) == true ? given : UniqueHeadingId(PlainText(paragraph.Runs));
            builder.Append("<h").Append(level);
            if (id.Length > 0)
            {
                builder.Append(" id=\"").Append(EncodeAttribute(id)).Append('"');
            }

            // The heading's stylesheet size (24pt for h1, …) sets the line-box strut even when
            // every run inside is smaller — a 10pt-styled Heading 1 in a table strip would still
            // get a ~25pt line and inflate the row well beyond Word. When the runs agree on one
            // size, lift it onto the <hN> so the strut matches the text; the spans then inherit
            // the size and stay clean.
            var headingDefaultSize = headingFontSizePoints[level - 1];
            var uniformSize = UniformRunFontSize(paragraph.Runs);
            var effectiveSize = uniformSize ?? headingDefaultSize;
            double? liftedSize;
            if (uniformSize != null &&
                Math.Abs(uniformSize.Value - headingDefaultSize) > 0.01)
            {
                liftedSize = uniformSize;
            }
            else
            {
                liftedSize = null;
            }

            // A heading laying its content out against declared tab stops (resumes/18's
            // "date<tab>title" Experience rows) takes the same flex form the paragraph path uses,
            // inside the heading tag so it keeps its semantics and stylesheet weight.
            var tabPlan = PlanTabbedHeading(paragraph);
            AppendParagraphStyle(
                paragraph.Properties,
                defaultHeadingSpacingBeforePoints,
                defaultHeadingSpacingAfterPoints,
                liftedSize,
                tabPlan != null ? "display: flex" : null,
                HeadingLineEms(paragraph));
            builder.Append('>');

            // A numbered heading is a heading, not a list item, so its number is text before its
            // own, as Word draws it: "1. Introduction". It is formatted as a list item's marker
            // is (menus/03's gold step numbers, agendas-minutes/04's grey "a.").
            var headingContext = new TextContext(true, effectiveSize);
            if (DocumentExportHelpers.HeadingNumber(paragraph.Properties) is { } number)
            {
                WritePendingAnchors();
                builder.Append("<span class=\"heading-number\"");
                var numberStyle = MarkerStyle(MarkerContext(paragraph, headingContext), headingContext);
                if (numberStyle.Count > 0)
                {
                    builder.Append(" style=\"").Append(string.Join("; ", numberStyle)).Append('"');
                }

                builder.Append('>').Append(EncodeText(number)).Append("</span>");
            }

            if (tabPlan is { } plan)
            {
                WriteTabbedSegments(plan.Segments, plan.Stops, headingContext, pageSettings.ContentWidth);
            }
            else
            {
                AppendInline(paragraph.Runs, headingContext);
            }

            builder.Append($"</h{level}>");
        }

        // The single font size shared by every visible text run, or null when the runs disagree or
        // carry no explicit size.
        // The faces' own line heights, for the line-height a heading's Auto multiple asks for
        // (HeadingLineEms). Built on first use, since most exports never ask.
        FontResolver<FontMetrics>? lineFonts;

        // The one metrics resolver of the export — line heights, WordArt, the layout pass and every
        // chart's labels — since building one scans the font directory.
        FontResolver<FontMetrics> LineFonts =>
            lineFonts ??= LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);

        public void Dispose()
        {
            lineFonts?.Dispose();
            outlineFonts?.Dispose();
        }

        // Word's Auto line multiple scales the face's own single line (ascent and descent from
        // its metrics, FontMetrics.LinePitchPoints) where a CSS line-height number scales the em:
        // business-plans/07's 70pt title at 0.75 is a 64pt line in Word (0.75 x 70 x 1.2207 for
        // Calibri Light) and a 52.5pt one as a CSS number, its second line's caps on the first's
        // baseline; brochures/02's 36pt Franklin Gothic Demi title crowded the date under it the
        // same way. A heading lifts its uniform run size onto the <hN> (AppendHeading), so its
        // strut is its text and the em it scales is the right one; a paragraph's is not, which is
        // why only headings take the face's line. Null when the runs do not agree on one face or
        // the face cannot be found, and the multiple is then written as it was.
        double? HeadingLineEms(ParagraphElement paragraph)
        {
            if (paragraph.Properties.LineSpacingRule != LineSpacingRule.Auto)
            {
                return null;
            }

            if (SlideLineEms(paragraph) is { } slideEms)
            {
                return slideEms;
            }

            return FaceLineEms(UniformRunFontFamily(paragraph.Runs), paragraph.Runs.Count > 0 && paragraph.Runs[0].Properties.Bold);
        }

        // The block style that sets a cell paragraph on its face's own line: its one size lifted
        // off the runs, so the line's strut is its text (as AppendHeading lifts a heading's), and
        // its Auto multiple of that face's line. Null when the runs disagree on a face or a size,
        // or the spacing is not Auto, and the paragraph is joined into the cell as before.
        string? CellLineStyle(ParagraphElement paragraph)
        {
            if (paragraph.Properties.LineSpacingRule != LineSpacingRule.Auto ||
                UniformRunFontSize(paragraph.Runs) is not { } size ||
                HeadingLineEms(paragraph) is not { } ems)
            {
                return null;
            }

            return $"font-size: {Length(size)}; line-height: {Number(paragraph.Properties.LineSpacingMultiplier * ems)}";
        }

        // PowerPoint's line spacing is a multiple of a single line of 1.2 em, whatever the face
        // (CompatibilitySettings.UsesSlideLinePitch), and it holds for every paragraph of a slide.
        // Written as a multiple of the em alone, Basic.pptx's agenda at 150% was a 36pt line where
        // PowerPoint's is 43pt, and every 100% paragraph of the deck stood a sixth too tight; as a
        // multiple of the face's own line box, its Arial Black titles stood 1.41 em apart where
        // PowerPoint's are 1.2. Null outside a deck.
        double? SlideLineEms(ParagraphElement paragraph)
        {
            if (!slideDeck ||
                paragraph.Properties.LineSpacingRule != LineSpacingRule.Auto)
            {
                return null;
            }

            return slideLineEms;
        }

        const double slideLineEms = 1.2;

        double? FaceLineEms(string? family, bool bold)
        {
            if (string.IsNullOrEmpty(family))
            {
                return null;
            }

            try
            {
                var metrics = LineFonts.Resolve(family, bold, false);
                return (double) metrics.LineBoxUnits / metrics.UnitsPerEm;
            }
            catch (InvalidOperationException)
            {
                return null;
            }
        }

        static string? UniformRunFontFamily(IReadOnlyList<Run> runs)
        {
            string? family = null;
            foreach (var run in runs)
            {
                if (run.Properties.Hidden ||
                    run.IsTab ||
                    run.InlineImageData != null ||
                    string.IsNullOrEmpty(run.Text))
                {
                    continue;
                }

                if (string.IsNullOrEmpty(run.Properties.FontFamily))
                {
                    return null;
                }

                if (family == null)
                {
                    family = run.Properties.FontFamily;
                }
                else if (!family.Equals(run.Properties.FontFamily, StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }
            }

            return family;
        }

        static double? UniformRunFontSize(IReadOnlyList<Run> runs)
        {
            double? size = null;
            foreach (var run in runs)
            {
                if (run.Properties.Hidden ||
                    run.IsTab ||
                    run.InlineImageData != null ||
                    run.FootnoteReferenceId != null ||
                    run.EndnoteReferenceId != null ||
                    string.IsNullOrEmpty(run.Text))
                {
                    continue;
                }

                var runSize = run.Properties.FontSizePoints;
                if (runSize <= 0)
                {
                    return null;
                }

                if (size == null)
                {
                    size = runSize;
                }
                else if (Math.Abs(size.Value - runSize) > 0.01)
                {
                    return null;
                }
            }

            return size;
        }

        void WriteTextParagraph(string text, int depth)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            Indent(depth).Append($"<p>{EncodeText(text)}</p>\n");
        }

        // Consecutive Quote / Intense Quote paragraphs become one <blockquote> of plain <p>
        // children. The blockquote is the semantic stand-in for the Quote style's visual indent, so
        // the paragraph-level style (its indent / spacing) is dropped; run formatting — the style's
        // italic in particular — still flows through AppendInline.
        // Lines of code (DocumentExportHelpers.IsCodeParagraph) in a row are one <pre><code>, a line
        // to each paragraph. The block takes the first line's paragraph look and the last line's
        // space after, and each run keeps its own face and colours, so it reads as Word set it.
        void WriteCodeBlock(IReadOnlyList<ParagraphElement> lines, int depth)
        {
            var properties = lines[0].Properties with
            {
                SpacingAfterPoints = lines[^1].Properties.SpacingAfterPoints
            };
            Indent(depth).Append("<pre class=\"code\"");
            AppendParagraphStyle(properties);
            builder.Append("><code>");
            for (var index = 0; index < lines.Count; index++)
            {
                if (index > 0)
                {
                    builder.Append('\n');
                }

                AppendInline(lines[index].Runs);
            }

            builder.Append("</code></pre>\n");
        }

        void WriteBlockQuote(IReadOnlyList<ParagraphElement> paragraphs, int depth)
        {
            var visible = paragraphs.Where(_ => !IsBlankForHtml(_)).ToList();
            if (visible.Count == 0)
            {
                return;
            }

            Indent(depth).Append("<blockquote>\n");
            foreach (var paragraph in visible)
            {
                Indent(depth + 1).Append("<p>");
                AppendInline(paragraph.Runs);
                builder.Append("</p>\n");
            }

            Indent(depth).Append("</blockquote>\n");
        }

        // A footnote / endnote reference becomes a <sup> link to its entry in the trailing notes
        // section. Footnotes and endnotes count in sequences of their own (fn-n / en-n), in
        // first-reference order, and the link shows the mark Word shows — the citation number in the
        // document's format (endnotes are i, ii, iii by default), restarted where Word restarts it.
        // Repeat references to one note reuse its entry, and a reference whose note body is missing
        // emits nothing.
        string NoteMarker(Run run, string id, bool endnote)
        {
            var key = (endnote ? "e" : "f") + id;
            var prefix = endnote ? "en" : "fn";
            var cssClass = endnote ? "endnote-ref" : "footnote-ref";

            // A repeat reference links to the note but omits the reference id — the back-link already
            // targets the first citation, and a duplicate id would be invalid HTML.
            if (citedNotes.TryGetValue(key, out var existing))
            {
                return $"<sup class=\"{cssClass}\"><a href=\"#{prefix}-{existing.Number}\">{EncodeText(existing.Mark)}</a></sup>";
            }

            var bodies = endnote ? endnoteBodies : footnoteBodies;
            if (!bodies.TryGetValue(id, out var body))
            {
                return "";
            }

            var cited = endnote ? citedEndnotes : citedFootnotes;
            var number = cited.Count + 1;
            // A note cited with the author's own mark (w:customMarkFollows) shows no number: the text
            // after the reference is its mark, and the link only anchors the note's back-link.
            var mark = body.CustomMark
                ? ""
                : run.Text is {Length: > 0} text
                    ? text
                    : number.ToString(CultureInfo.InvariantCulture);
            var note = new CitedNote(number, mark, body.Text, body.Elements);
            citedNotes[key] = note;
            cited.Add(note);
            if (body.CustomMark)
            {
                return $"<a class=\"{cssClass}\" href=\"#{prefix}-{number}\" id=\"{prefix}ref-{number}\" aria-label=\"Note\"></a>";
            }

            return $"<sup class=\"{cssClass}\"><a href=\"#{prefix}-{number}\" id=\"{prefix}ref-{number}\">{EncodeText(mark)}</a></sup>";
        }

        // Emits the trailing notes sections — the footnotes cited, then the endnotes — each entry the
        // note's own paragraphs (formatting, links, lists and tables kept; its w:footnoteRef run shows
        // its number, so the list draws none) with a back-link to its citation. A section with no
        // note cited is left out.
        public void WriteNoteDefinitions()
        {
            WriteNotes(citedFootnotes, "footnotes", "fn");
            WriteNotes(citedEndnotes, "endnotes", "en");
        }

        void WriteNotes(List<CitedNote> cited, string cssClass, string prefix)
        {
            if (cited.Count == 0)
            {
                return;
            }

            Indent(0).Append($"<section class=\"{cssClass}\">\n");
            Indent(1).Append("<ol style=\"list-style: none; padding-left: 0\">\n");

            // A note can cite another, which joins the list while it is written.
            for (var index = 0; index < cited.Count; index++)
            {
                var note = cited[index];
                var backLink = $"""<a href="#{prefix}ref-{note.Number}">↩</a>""";
                Indent(2).Append($"<li id=\"{prefix}-{note.Number}\">\n");
                if (note.Elements.Count == 0)
                {
                    var shownMark = note.Mark.Length > 0 ? $"<sup>{EncodeText(note.Mark)}</sup> " : "";
                    Indent(3).Append($"<p>{shownMark}{EncodeText(note.Text)} {backLink}</p>\n");
                }
                else
                {
                    holdSpill = true;
                    var start = builder.Length;
                    WriteElements(note.Elements, 3);
                    var lastParagraphEnd = builder.ToString(start, builder.Length - start).LastIndexOf("</p>", StringComparison.Ordinal);
                    if (lastParagraphEnd >= 0)
                    {
                        builder.Insert(start + lastParagraphEnd, $" {backLink}");
                    }
                    else
                    {
                        Indent(3).Append(backLink).Append('\n');
                    }

                    holdSpill = false;
                }

                Indent(2).Append("</li>\n");
            }

            Indent(1).Append("</ol>\n");
            Indent(0).Append("</section>\n");
        }

        // Resolves the image source before opening the <p> so a dropped image (no handler,
        // embedding disabled) produces no empty paragraph.
        void WriteImageParagraph(FloatingImageElement image, int depth)
        {
            var picture = Softened(image);
            if (PictureSource(picture) is not { } source)
            {
                return;
            }

            Indent(depth).Append("<p>");
            AppendPicture(source, picture, LineMargin(image, picture));
            builder.Append("</p>\n");
        }

        // A text frame (w:framePr) that leaves room beside it becomes a CSS float at the side it stands at,
        // its distance from the text as a margin, so a footer's page number stands at the end of the
        // footer's line and not on one of its own. One with nothing beside it, or as wide as the column
        // (more than one paragraph and no width), is a block, and so is one in the middle: CSS floats
        // none there.
        string FrameOpenTag(PositionedFrameElement element)
        {
            var frame = element.Frame;
            var style = new List<string>();
            var isFloat = frame.Wrap != FrameWrap.NotBeside &&
                          (frame.WidthPoints != null || element.Content.Count == 1);
            var reference = frame.HorizontalAnchor == HorizontalAnchor.Page ? pageSettings.WidthPoints : pageSettings.ContentWidth;
            var side = frame.HorizontalAlignment switch
            {
                FrameHorizontalAlignment.Left or FrameHorizontalAlignment.Inside => "left",
                FrameHorizontalAlignment.Right or FrameHorizontalAlignment.Outside => "right",
                FrameHorizontalAlignment.Center => null,
                _ => frame.XPoints + (frame.WidthPoints ?? 0) / 2 <= reference / 2 ? "left" : "right"
            };
            if (isFloat && side != null)
            {
                style.Add($"float: {side}; clear: {side}");
            }

            if (frame.WidthPoints is { } width)
            {
                style.Add($"width: {Length(width)}");
            }
            else if (isFloat && side == null)
            {
                style.Add("width: fit-content");
            }

            var beside = side == null ? "auto" : Length(isFloat ? frame.HorizontalSpacePoints : 0);
            var above = Length(frame.VerticalSpacePoints);
            if (side == null ||
                frame.VerticalSpacePoints > 0 ||
                isFloat && frame.HorizontalSpacePoints > 0)
            {
                style.Add($"margin: {above} {beside}");
            }

            return style.Count == 0 ? "<div>" : $"<div style=\"{string.Join("; ", style)}\">";
        }

        // A wrap-enabled float becomes a CSS float so the following text flows beside it — the
        // same layout the raster backends produce for wrapSquare/Tight/Through. wrapNone
        // (overlap) and wrapTopAndBottom (text above and below) keep the block treatment,
        // which is already HTML's closest match for them.
        void WriteFloatingImage(FloatingImageElement image, int depth)
        {
            // Wrap NONE means the image floats over or under the text rather than displacing it, so
            // it is placed absolutely at its anchor coordinates exactly as a floating SHAPE is
            // (WriteShape) — same page-absolute arithmetic, same z-index rule. Emitting it as a
            // block paragraph instead cost it both its position and, worse, its transparency to the
            // flow: a full-width decorative banner then consumed its own height, pushing the text
            // that follows down the document. That is how a template's white cover text ends up
            // BELOW the dark panel meant to sit behind it, rendering white-on-white and
            // unreadable (agendas-minutes/02's masthead and roster). TopAndBottom
            // is the one non-wrapping type that genuinely does take flow space — text goes above and
            // below it, never beside — so it keeps the paragraph.
            if (image.WrapType == WrapType.TopAndBottom)
            {
                WriteImageParagraph(image, depth);
                return;
            }

            image = Softened(image);
            if (image.WrapType == WrapType.None)
            {
                WriteAbsoluteImage(image, depth);
                return;
            }

            if (PictureSource(image) is not { } source)
            {
                return;
            }

            // An explicit @wrapText side dictates where the text goes (so the image floats the
            // opposite way); otherwise float to whichever half of the content area holds the
            // image's centre. The same-side clear keeps successive floats stacked vertically —
            // in Word each float's Y comes from its anchor paragraph, which flows below the
            // previous float's wrapped text, so side-by-side pile-ups don't happen there. The
            // wrap clearances (wp @dist*) become margins so the wrapped text keeps Word's gap.
            var side = image.WrapTextSide switch
            {
                WrapTextSide.Left => "right",
                WrapTextSide.Right => "left",
                _ => image.HorizontalPositionPoints + image.WidthPoints / 2 <= pageSettings.ContentWidth / 2 ? "left" : "right"
            };
            var style = $"float: {side}; clear: {side}";
            if (Math.Abs(image.WrapDistanceTopPoints) > 0.01 ||
                Math.Abs(image.WrapDistanceRightPoints) > 0.01 ||
                Math.Abs(image.WrapDistanceBottomPoints) > 0.01 ||
                Math.Abs(image.WrapDistanceLeftPoints) > 0.01)
            {
                style += $"; margin: {BoxShorthand(image.WrapDistanceTopPoints, image.WrapDistanceRightPoints, image.WrapDistanceBottomPoints, image.WrapDistanceLeftPoints)}";
            }

            Indent(depth);
            AppendPicture(source, image, style);
            builder.Append('\n');
        }

        // A wrap-NONE float, placed at its anchor coordinates and layered by its behind-text flag.
        // The box arithmetic mirrors ShapeBox: a page-relative anchor measures from the paper edge,
        // anything else from the margin, and the absolute coordinates land against the body's
        // padding box — which starts at the page edge, since the body carries the page margins as
        // padding and no margin of its own.
        void WriteAbsoluteImage(FloatingImageElement image, int depth)
        {
            if (PictureSource(image) is not { } source)
            {
                return;
            }

            var (left, top) = FloatOrigin(
                PageLeft(image.HorizontalAnchor, image.HorizontalPositionPoints),
                PageTop(image.VerticalAnchor, image.VerticalPositionPoints),
                image.VerticalAnchor);
            var wrapper = FloatWrapper(image, ref top);
            Indent(depth).Append(wrapper);
            AppendPicture(source, image, $"position: absolute; left: {Length(left)}; top: {Length(top)}; z-index: {(image.BehindText ? "-1" : "1")}");
            builder.Append("</div>\n");
        }

        /// <summary>
        /// A text box the text does not wrap round floats over the page like a wrap-NONE picture,
        /// so it is placed the same way: absolutely, at its anchor offsets, at its own size, and
        /// out of the flow. Every body-level text box of the corpus is one of these, and written
        /// into the flow each took the room of its text where Word gives it none — which pushed
        /// everything after it down against the art placed around it. labels/06's twenty ADMIT
        /// ONE stubs stacked as a column at the head of the sheet, cards/02's two code boxes
        /// opened the page above the first ticket, cards/13's page-sized wash drew as a strip
        /// one line tall, and labels/10 and labels/11 ran a label late against their artwork.
        ///
        /// The box is laid out as the layout engine lays it (Fragmenter.PlaceTextBox): its fill
        /// and frame are a shape of the box's size and geometry behind the text, a box of fixed
        /// size hides what falls outside it, and a rotated box turns about its centre with its
        /// text.
        /// </summary>
        void WriteAbsoluteTextBox(FloatingTextBoxElement textBox, int depth)
        {
            // A box that fits its text is sized by the browser, as Word sizes it whatever the file says, but
            // where its look is not a style's to give: that is drawn at the size the file states.
            var box = TextBoxShape(textBox);
            var painted = IsPainted(box);
            var fits = textBox.FitsText && (!painted || IsPlainBox(textBox));
            if (painted && !fits)
            {
                WriteShape(box, depth);
            }

            if (textBox.Content.All(_ => _ is ParagraphElement paragraph &&
                                         IsBlankForHtml(paragraph)))
            {
                if (painted && fits)
                {
                    WriteShape(box, depth);
                }

                return;
            }

            var (pageLeft, pageTop, _, _) = ShapeBox(box, pageSettings);
            var (left, top) = FloatOrigin(pageLeft, pageTop, box.VerticalAnchor);
            var style = new StringBuilder();
            style.Append($"position: absolute; left: {Length(left)}; top: {Length(top)}; ");
            AppendTextBoxBody(style, textBox, fits);
            style.Append($"z-index: {(textBox.BehindText ? "-1" : "1")}");
            Indent(depth).Append("""<div style="position: relative">""").Append('\n');
            Indent(depth + 1).Append($"""<div style="{style}">""").Append('\n');
            WriteElements(textBox.Content, depth + 2);
            Indent(depth + 1).Append("</div>\n");
            Indent(depth).Append("</div>\n");
        }

        // How a text box holds its text, as a style: how long its lines are and how deep it is, unless the
        // browser fits it to its text, its look where that is a style's to give, the room it keeps, where its
        // text is anchored, and how it runs and is turned.
        static void AppendTextBoxBody(StringBuilder style, FloatingTextBoxElement textBox, bool fits)
        {
            style.Append($"{TextBoxLength(textBox)}; ");
            var (side, depthPoints) = textBox.Direction == TextBoxDirection.Horizontal
                ? ("height", textBox.HeightPoints)
                : ("width", textBox.WidthPoints);
            if (textBox.HidesOverflow)
            {
                style.Append($"{side}: {Length(depthPoints)}; overflow: hidden; {TextBoxCut(textBox)}");
            }
            else if (!fits)
            {
                style.Append($"min-{side}: {Length(depthPoints)}; ");
            }

            var border = fits ? AppendTextBoxLook(style, textBox) : 0;
            style.Append(TextBoxPadding(textBox, border));
            if (textBox.VerticalAlignment != CellVerticalAlignment.Top)
            {
                // Text too deep for a Word box starts at its top wherever it is anchored, and is cut at its foot
                // (FloatingTextBoxElement.AnchorsOverflow), which is what a safe alignment comes to. Without it
                // the text would be cut at the top: business/06's LOGO, whose 12pt after does not fit.
                var safe = textBox.HidesOverflow ? "safe " : "";
                style.Append($"display: flex; flex-direction: column; justify-content: {safe}{(textBox.VerticalAlignment == CellVerticalAlignment.Center ? "center" : "flex-end")}; ");
            }

            style.Append(TextBoxTurn(textBox));
        }

        // Where the text of a box that hides its overflow is cut, inside the box: at its text rectangle, but for the
        // room past the start and the end of its lines (Fragmenter.CutTo).
        static string TextBoxCut(FloatingTextBoxElement textBox)
        {
            var (left, top, right, bottom) = textBox.Insets;
            var (start, end) = textBox.SideRoom;
            switch (textBox.Direction)
            {
                case TextBoxDirection.Horizontal:
                    (left, right) = (left - start, right - end);
                    break;
                case TextBoxDirection.BottomToTop:
                    (bottom, top) = (bottom - start, top - end);
                    break;
                default:
                    (top, bottom) = (top - start, bottom - end);
                    break;
            }

            return left > 0.01 || top > 0.01 || right > 0.01 || bottom > 0.01
                ? $"clip-path: inset({Padding(new(left, top, right, bottom), 0)}); "
                : "";
        }

        // How long a positioned text box's lines are: as wide as the box, or as tall where they run up or down it.
        // A box that does not wrap is as long as its longest line, however long it was drawn (TextBoxSize).
        static string TextBoxLength(FloatingTextBoxElement textBox)
        {
            var (side, length) = textBox.Direction == TextBoxDirection.Horizontal
                ? ("width", textBox.WidthPoints)
                : ("height", textBox.HeightPoints);
            return textBox.NoWrap
                ? $"{side}: max-content; white-space: nowrap"
                : $"{side}: {Length(length)}";
        }

        // Whether a style can draw all of a text box's look: a rectangle of one fill in a whole line.
        static bool IsPlainBox(FloatingTextBoxElement textBox) =>
            textBox is
            {
                Subpaths: null,
                Layers: null,
                Gradient: null,
                Pattern: null,
                Picture: null,
                LineDashPattern: null,
                LineAlpha: > 0.999
            };

        // A text box's fill and frame as a style, and how wide the frame is.
        static double AppendTextBoxLook(StringBuilder style, FloatingTextBoxElement textBox)
        {
            if (textBox.Shadow is { } shadow &&
                textBox.Chrome() != null)
            {
                style.Append($"filter: {DropShadow(shadow, shadow.Within(textBox.TextRotationDegrees, false, false))}; ");
            }

            if (DocumentExportHelpers.NormalizeColor(textBox.BackgroundColorHex) is { } fill)
            {
                // A translucent background keeps its alpha as an eight-digit hex colour.
                var alpha = textBox.BackgroundAlpha < 0.999 && fill.Length == 7
                    ? ((int) Math.Round(Math.Clamp(textBox.BackgroundAlpha, 0, 1) * 255)).ToString("x2", CultureInfo.InvariantCulture)
                    : string.Empty;
                style.Append($"background-color: {fill}{alpha}; ");
            }

            if (DocumentExportHelpers.NormalizeColor(textBox.LineColorHex) is not { } line ||
                textBox.LineWidthPoints <= 0)
            {
                return 0;
            }

            style.Append($"border: {Number(textBox.LineWidthPoints)}pt solid {line}; ");

            // A round corner is half the line's width round, on a thin line too little to see, and a bevel cuts
            // as much off it
            if (textBox is {LineWidthPoints: > 1, LineJoin.Kind: not StrokeJoinKind.Miter})
            {
                style.Append($"border-radius: {Number(textBox.LineWidthPoints / 2)}pt; ");
                if (textBox.LineJoin.Kind == StrokeJoinKind.Bevel)
                {
                    style.Append("corner-shape: bevel; ");
                }
            }

            return textBox.LineWidthPoints;
        }

        // How a positioned text box's text runs and is turned.
        static string TextBoxTurn(FloatingTextBoxElement textBox)
        {
            var runs = textBox.Direction switch
            {
                TextBoxDirection.TopToBottom => "writing-mode: vertical-rl; text-orientation: sideways; ",
                TextBoxDirection.BottomToTop => "writing-mode: sideways-lr; ",
                TextBoxDirection.TopToBottomRightward => "writing-mode: vertical-lr; text-orientation: sideways; ",
                _ => ""
            };
            var turned = textBox.TextRotationDegrees % 360;
            return Math.Abs(turned) > 0.01
                ? $"{runs}transform: rotate({Number(turned)}deg); "
                : runs;
        }

        // The room a positioned text box keeps round its text, within its own size and past the border CSS
        // draws inside it.
        static string TextBoxPadding(FloatingTextBoxElement textBox, double border)
        {
            var insets = textBox.Insets;
            if (insets == default)
            {
                return "";
            }

            return $"box-sizing: border-box; padding: {Padding(insets, border)}; ";
        }

        static string Padding(WordArtInsets insets, double border)
        {
            var (left, top, right, bottom) = (Side(insets.Left), Side(insets.Top), Side(insets.Right), Side(insets.Bottom));
            return left == right && top == bottom
                ? $"{top} {right}"
                : $"{top} {right} {bottom} {left}";

            string Side(double inset) =>
                Length(Math.Max(0, inset - border));
        }

        static bool IsPainted(FloatingShapeElement box) =>
            box.HasFill ||
            box.ImageData != null ||
            box.LineColorHex != null;

        // A text box's own box as a shape: where it stands, its size, and the fill and frame
        // drawn behind its text.
        static FloatingShapeElement TextBoxShape(FloatingTextBoxElement textBox) =>
            new()
            {
                WidthPoints = textBox.WidthPoints,
                HeightPoints = textBox.HeightPoints,
                HorizontalPositionPoints = textBox.HorizontalPositionPoints,
                VerticalPositionPoints = textBox.VerticalPositionPoints,
                HorizontalAnchor = textBox.HorizontalAnchor,
                VerticalAnchor = textBox.VerticalAnchor,
                HorizontalPositionPercent = textBox.HorizontalPositionPercent,
                VerticalPositionPercent = textBox.VerticalPositionPercent,
                BehindText = textBox.BehindText,
                FillColorHex = textBox.BackgroundColorHex,
                FillAlpha = textBox.BackgroundAlpha,
                Gradient = textBox.Gradient,
                Pattern = textBox.Pattern,
                FillOutline = textBox.FillOutline,
                ImageData = textBox.Picture?.Data,
                ImageContentType = textBox.Picture?.ContentType,
                ImageOpacity = textBox.Picture?.Opacity ?? 1,
                ImageCrop = textBox.Picture?.Crop,
                ImageTile = textBox.Picture?.Tile,
                ImageRecolor = textBox.Picture?.Recolor,
                LineColorHex = textBox.LineWidthPoints > 0 ? textBox.LineColorHex : null,
                LineWidthPoints = textBox.LineWidthPoints > 0 ? textBox.LineWidthPoints : null,
                LineAlpha = textBox.LineAlpha,
                LineDashPattern = textBox.LineDashPattern,
                LineJoin = textBox.LineJoin,
                Subpaths = textBox.Subpaths,
                Layers = textBox.Layers,
                Softening = textBox.Softening,
                Shadow = textBox.Shadow,
                RotationDegrees = textBox.RotationDegrees,
                FlipHorizontal = textBox.FlipHorizontal,
                FlipVertical = textBox.FlipVertical
            };

        // A picture cropped to its pic:spPr geometry, as the raster painters clip it. An ellipse
        // (a:prstGeom prst="ellipse") is the oval inscribed in the box, which a 50% radius on each
        // axis draws. A custom geometry arrives as contours in the unit square
        // (FloatingImageElement.ClipSubpaths), which is a polygon in percentages of the box. A CSS
        // polygon is one contour, so several are run together: each is gone to from the first one's
        // beginning and back, and what is walked both ways encloses nothing.
        // brochures/03's round portrait photo is cut by a custGeom circle, and came out square;
        // its inline photo on page 2 is cut by an ellipse.
        // The line round a picture is a CSS outline, which lies outside the box and takes no room, as the line
        // does, and has square corners. A polygon cuts off whatever is outside it, that line and the shadow too, so a
        // picture with both is drawn (IsDrawn).
        static string PictureClip(bool clipToEllipse, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? clipSubpaths, ImageOutline? line)
        {
            var contours = clipSubpaths?.Where(_ => _.Count > 2).ToList() ?? [];
            if (clipToEllipse ||
                contours.Count == 0)
            {
                var edge = "";
                if (line != null &&
                    DocumentExportHelpers.NormalizeColor(line.ColorHex) is { } color)
                {
                    var inwards = line.PathOffset - line.WidthPoints / 2;
                    edge = $"; outline: {Length(line.WidthPoints)} solid {Translucent(color, (int) Math.Round(line.Alpha * 100))}{(inwards < 0 ? $"; outline-offset: {Length(inwards)}" : "")}";
                }

                return clipToEllipse ? $"; border-radius: 50%{edge}" : edge;
            }

            var points = contours.Count == 1
                ? contours[0]
                : contours.SelectMany(_ => _.Append(_[0]).Append(contours[0][0]));
            return $"; clip-path: polygon(evenodd, {string.Join(", ", points.Select(_ => $"{Number(_.X * 100)}% {Number(_.Y * 100)}%"))})";
        }

        /// <summary>
        /// Turns a float's page-absolute box into coordinates relative to an empty
        /// <c>position: relative</c> wrapper emitted at the float's own place in the flow — which is
        /// where the anchor paragraph sits, since the parser detaches a float from the paragraph that
        /// declared it. Anchoring there rather than at the document origin is what Word's dominant
        /// case actually asks for: across the corpus 128 of ~207 wrap-NONE floats declare
        /// <c>wp:positionV relativeFrom="paragraph"</c> against only 24 page-relative ones, so a
        /// document-origin placement mis-positions the majority and, worse, stacks every page's
        /// background art on page one — the HTML export has no pages to separate them. The wrapper
        /// is empty and zero-height, so it collapses through and costs the flow nothing.
        /// A page-relative anchor takes the wrapper for where its page's CONTENT starts, one top
        /// margin down the page; that is exact for art anchored at a page's first paragraph (the
        /// common template shape) and an approximation elsewhere, which beats collapsing pages
        /// together. Taken for the page's top EDGE, it sets every page-relative drawing one top margin
        /// low (business/02's shaded panel under the COMPANY NAME heading it backs). What reaches
        /// up into the margin has the body's top padding to draw in on the first page and the
        /// room <see cref="WriteBody"/> reserves on a later one.
        /// </summary>
        (double Left, double Top) FloatOrigin(double pageLeft, double pageTop, VerticalAnchor anchor) =>
            (pageLeft - pageSettings.MarginLeft,
                pageTop - (anchor is VerticalAnchor.Page or VerticalAnchor.Margin ? flowPageTop ?? pageSettings.MarginTop : pageSettings.MarginTop));

        // The wrapper a wrap-NONE float is written in: positioned, so the float is placed from its
        // own place in the flow, or bare for one placed against its page's block (pagePlaced), whose
        // top then counts from that block's padding edge.
        string FloatWrapper(DocumentElement element, ref double top)
        {
            if (!pagePlaced.Contains(element))
            {
                return """<div style="position: relative">""";
            }

            top += pagePadding;
            return "<div>";
        }

        // A float's offset from the page's top-left corner: a page-relative anchor measures from
        // the paper edge, anything else from the margin.
        double PageLeft(HorizontalAnchor anchor, double offsetPoints) =>
            (anchor == HorizontalAnchor.Page ? 0 : pageSettings.MarginLeft) + offsetPoints;

        double PageTop(VerticalAnchor anchor, double offsetPoints) =>
            (anchor == VerticalAnchor.Page ? 0 : pageSettings.MarginTop) + offsetPoints;

        // A date control is written as one only with the date it holds; without, it is its text.
        static bool CanWrite(FormControl formControl) =>
            formControl.Kind != FormControlKind.Date || formControl.Date != null;

        // A form control as the disabled element it is (HtmlExportOptions.WriteFormControls).
        void AppendFormControl(FormControl formControl)
        {
            var label = formControl.Title is { Length: > 0 } title ? $" aria-label=\"{EncodeAttribute(title)}\"" : "";
            switch (formControl.Kind)
            {
                case FormControlKind.CheckBox:
                    builder.Append("<input type=\"checkbox\" disabled");
                    if (formControl.Checked)
                    {
                        builder.Append(" checked");
                    }

                    builder.Append(label).Append('>');
                    break;
                case FormControlKind.DropDown:
                    builder.Append("<select disabled").Append(label).Append('>');
                    // What is shown that is no item — Word's "Choose an item." — stands first, chosen.
                    if (!formControl.Items.Contains(formControl.Value))
                    {
                        builder.Append("<option selected>").Append(EncodeText(formControl.Value)).Append("</option>");
                    }

                    foreach (var item in formControl.Items)
                    {
                        builder.Append(item == formControl.Value ? "<option selected>" : "<option>").Append(EncodeText(item)).Append("</option>");
                    }

                    builder.Append("</select>");
                    break;
                case FormControlKind.ComboBox:
                    var listId = $"morph-choices-{++formControlLists}";
                    builder.Append("<input type=\"text\" disabled value=\"").Append(EncodeAttribute(formControl.Value))
                        .Append("\" list=\"").Append(listId).Append('"').Append(label).Append('>')
                        .Append("<datalist id=\"").Append(listId).Append("\">");
                    foreach (var item in formControl.Items)
                    {
                        builder.Append("<option value=\"").Append(EncodeAttribute(item)).Append("\"></option>");
                    }

                    builder.Append("</datalist>");
                    break;
                case FormControlKind.Text:
                    // As wide as what it holds, as Word's field is.
                    builder.Append("<input type=\"text\" disabled value=\"").Append(EncodeAttribute(formControl.Value))
                        .Append("\" size=\"").Append(Math.Max(1, formControl.Value.Length)).Append('"').Append(label).Append('>');
                    break;
                case FormControlKind.Date:
                    builder.Append("<input type=\"date\" disabled value=\"")
                        .Append(formControl.Date!.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))
                        .Append('"').Append(label).Append('>');
                    break;
            }
        }

        // An empty checkbox, drop-down, combo box or date control, as the form control it is.
        static FormControl? FormControlOf(ContentControlElement contentControl) =>
            contentControl.ControlType switch
            {
                ContentControlType.CheckBox => new()
                {
                    Kind = FormControlKind.CheckBox,
                    Checked = contentControl.Checked == true,
                    Title = contentControl.Title
                },
                ContentControlType.DropDownList => new()
                {
                    Kind = FormControlKind.DropDown,
                    Items = contentControl.ListItems ?? [],
                    Value = contentControl.Content,
                    Title = contentControl.Title
                },
                ContentControlType.ComboBox => new()
                {
                    Kind = FormControlKind.ComboBox,
                    Items = contentControl.ListItems ?? [],
                    Value = contentControl.Content,
                    Title = contentControl.Title
                },
                ContentControlType.Date when contentControl.DateValue != null => new()
                {
                    Kind = FormControlKind.Date,
                    Date = contentControl.DateValue,
                    Title = contentControl.Title
                },
                _ => null
            };

        void WriteContentControl(ContentControlElement contentControl, int depth)
        {
            if (options.WriteFormControls &&
                FormControlOf(contentControl) is { } formControl)
            {
                Indent(depth).Append("<p>");
                AppendFormControl(formControl);
                builder.Append("</p>\n");
                return;
            }

            if (contentControl.Runs is {Count: > 0} runs)
            {
                Indent(depth).Append("<p>");
                AppendInline(runs);
                builder.Append("</p>\n");
                return;
            }

            WriteTextParagraph(contentControl.Content, depth);
        }

        void AppendParagraphStyle(
            ParagraphProperties properties,
            double defaultBeforePoints = 0,
            double defaultAfterPoints = defaultSpacingAfterPoints,
            double? fontSizePoints = null,
            string? extraStyle = null,
            double? lineEms = null)
        {
            // w:bidi — the paragraph reads right-to-left. dir="rtl" flips the default alignment
            // to the right and lets the browser run its own bidi reordering, matching the raster
            // backends' right-aligned layout.
            if (properties.IsRightToLeft)
            {
                builder.Append(" dir=\"rtl\"");
            }

            var parts = new List<string>();
            if (extraStyle != null)
            {
                parts.Add(extraStyle);
            }

            // A heading's lifted uniform run size (see AppendHeading) rides on the same attribute.
            if (fontSizePoints is { } fontSize)
            {
                parts.Add($"font-size: {Length(fontSize)}");
            }

            var align = properties.Alignment switch
            {
                TextAlignment.Center => "center",
                TextAlignment.Right => "right",
                TextAlignment.Justify => "justify",
                _ => null
            };
            if (align != null)
            {
                parts.Add($"text-align: {align}");
            }

            // A drop cap (w:framePr/@w:dropCap) is a paragraph of its own, framed, that the next one
            // wraps around: a float. Hung in the margin, it stands left of the text's edge.
            switch (properties.DropCap)
            {
                case DropCapPosition.Drop:
                    parts.Add("float: left");
                    parts.Add("margin: 0 0.1em 0 0");
                    break;
                case DropCapPosition.Margin:
                    // Hung by its own width (MarginDropCapStyle), in the page's margin.
                    parts.Add("float: left");
                    break;
            }

            // Vertical spacing — only deviations from the stylesheet default (0-before / 8pt-after
            // for paragraphs, 12pt-before / 8pt-after for headings).
            if (Math.Abs(properties.SpacingBeforePoints - defaultBeforePoints) > 0.01)
            {
                parts.Add($"margin-top: {Length(properties.SpacingBeforePoints)}");
            }

            if (Math.Abs(properties.SpacingAfterPoints - defaultAfterPoints) > 0.01)
            {
                parts.Add($"margin-bottom: {Length(properties.SpacingAfterPoints)}");
            }

            AppendIndentStyle(parts, properties);

            // Word hyphenates a paragraph where the document turns automatic hyphenation on and the
            // paragraph does not suppress it; the browser hyphenates by the page's lang.
            if (properties.AutoHyphenation != null)
            {
                parts.Add("hyphens: auto");
            }

            // Line spacing. Auto → a unitless multiplier (the body default is 1.08); Exactly / AtLeast
            // → a fixed point height (CSS has no "at least", so AtLeast is approximated by the value).
            if (properties.LineSpacingRule == LineSpacingRule.Auto)
            {
                // A heading's multiple scales its face's own line (HeadingLineEms); written even at
                // the default multiple, since the stylesheet's 1.08 is of the em.
                if (lineEms is { } ems)
                {
                    parts.Add($"line-height: {Number(properties.LineSpacingMultiplier * ems)}");
                }
                else if (Math.Abs(properties.LineSpacingMultiplier - defaultLineHeightMultiplier) > 0.001)
                {
                    parts.Add($"line-height: {Number(properties.LineSpacingMultiplier)}");
                }
            }
            else if (properties.LineSpacingPoints > 0.01)
            {
                parts.Add($"line-height: {Length(properties.LineSpacingPoints)}");
            }

            AppendParagraphBorderStyle(parts, properties);

            // Paragraph shading (w:shd, or a block background-color in HTML input) — Word draws a
            // full-width band behind the paragraph; the <p>'s own background box is the reflowable
            // equivalent.
            var shading = DocumentExportHelpers.NormalizeColor(properties.BackgroundColorHex);
            if (shading != null)
            {
                parts.Add($"background-color: {shading}");
            }

            if (parts.Count > 0)
            {
                builder.Append(" style=\"").Append(string.Join("; ", parts)).Append('"');
            }
        }

        // Indentation. The left indent applies to the whole block; a hanging indent then pulls
        // the first line back out of it (negative text-indent), while a first-line indent pushes
        // only the first line in (OOXML makes the two mutually exclusive). Negative values
        // (outdents) are valid CSS and emitted verbatim.
        static void AppendIndentStyle(List<string> parts, ParagraphProperties properties)
        {
            var marginLeft = properties.LeftIndentPoints;
            var textIndent = 0.0;
            if (properties.HangingIndentPoints > 0.01)
            {
                textIndent = -properties.HangingIndentPoints;
            }
            else if (properties.FirstLineIndentPoints > 0.01)
            {
                textIndent = properties.FirstLineIndentPoints;
            }

            if (Math.Abs(marginLeft) > 0.01)
            {
                parts.Add($"margin-left: {Length(marginLeft)}");
            }

            if (properties.RightIndentPoints > 0.01)
            {
                parts.Add($"margin-right: {Length(properties.RightIndentPoints)}");
            }

            if (Math.Abs(textIndent) > 0.01)
            {
                parts.Add($"text-indent: {Length(textIndent)}");
            }
        }

        static bool HasIndent(ParagraphProperties properties) =>
            Math.Abs(properties.LeftIndentPoints) > 0.01 ||
            properties.RightIndentPoints > 0.01 ||
            properties.HangingIndentPoints > 0.01 ||
            properties.FirstLineIndentPoints > 0.01;

        // Paragraph borders (w:pBdr). Word draws ONE box around a run of consecutive paragraphs
        // sharing the same w:pBdr (SharesBorderGroupWith), so where the neighbours are known
        // (borderGroupPrevious/Next) the group law applies per member: the top edge belongs to the
        // group's first member (a later member shows the w:between rule there, or nothing) and the
        // bottom edge to its last. Members still render as separate CSS boxes, which meet because
        // a member that continues the group carries its after-spacing as padding.
        void AppendParagraphBorderStyle(List<string> parts, ParagraphProperties properties)
        {
            if (properties.Borders is not {HasAnyBorder: true} borders)
            {
                return;
            }

            var joinsPrevious = borderGroupPrevious != null &&
                                borderGroupPrevious.SharesBorderGroupWith(properties);
            var joinsNext = borderGroupNext != null &&
                            properties.SharesBorderGroupWith(borderGroupNext);
            var top = properties.BorderTopSpacePoints;
            var bottom = properties.BorderBottomSpacePoints;
            var effective = borders;
            if (joinsPrevious)
            {
                effective = effective with
                {
                    Top = properties.BorderBetween
                };
                top = properties.BorderBetween.IsVisible ? properties.BorderBetweenSpacePoints : 0;
            }

            if (joinsNext)
            {
                effective = effective with
                {
                    Bottom = BorderEdge.None
                };

                // Word draws the member's after-spacing inside the box, above the w:between rule,
                // where a CSS margin would part the members' side rules (paragraph_borders).
                bottom = properties.SpacingAfterPoints;
                parts.Add("margin-bottom: 0");
            }

            if (effective.HasAnyBorder)
            {
                AppendBorders(parts, effective);
            }

            // w:pBdr/@w:space is the gap between each border and the text → CSS padding.
            var right = properties.BorderRightSpacePoints;
            var left = properties.BorderLeftSpacePoints;
            if (top > 0 || right > 0 || bottom > 0 || left > 0)
            {
                parts.Add($"padding: {BoxShorthand(top, right, bottom, left)}");
            }
        }

        void WriteList(IReadOnlyList<ListNode> nodes, int depth) =>
            WriteList(nodes, depth, TextContext.Body);

        void WriteList(IReadOnlyList<ListNode> nodes, int depth, TextContext context)
        {
            var index = 0;
            while (index < nodes.Count)
            {
                var end = index + 1;
                while (end < nodes.Count &&
                       IsSameList(nodes[end - 1], nodes[end]))
                {
                    end++;
                }

                var numbering = nodes[index].Paragraph.Properties.Numbering!;
                var ordered = nodes[index].Ordered;
                var tag = ordered ? "ol" : "ul";
                Indent(depth).Append('<').Append(tag);

                // Word's roman/letter markers (w:numFmt) become the CSS counter style — an <ol>
                // defaults to decimal, so without this every "I."/"a)" list renders "1.". Only
                // the four non-decimal styles need an override; decimal inherits and stays clean.
                // In a bulleted list the level's own glyph decides the marker. Browsers cycle
                // disc/circle/square by nesting depth and then stay on square, so a level-4 "•"
                // renders as a square and Word's deeper Wingdings markers (▪, ►) are lost without
                // this. Glyphs with a CSS keyword use it; the rest become a string marker of the
                // glyph itself.
                var marker = ordered ? ListStyleType(numbering.Format) : BulletStyleType(numbering.Text);
                var parts = new List<string>();
                if (marker != null)
                {
                    parts.Add($"list-style-type: {marker}");
                }

                // Two lists have between them only the spacing of their items.
                if (end < nodes.Count)
                {
                    parts.Add("margin-bottom: 0");
                }

                if (parts.Count > 0)
                {
                    builder.Append(" style=\"").Append(string.Join("; ", parts)).Append('"');
                }

                // A list restarted, or resumed after body text (Word keeps one running counter;
                // a fresh <ol> is opened each time), keeps its numbers.
                var number = numbering.Number ?? 1;
                if (ordered &&
                    number != 1)
                {
                    builder.Append(" start=\"").Append(number).Append('"');
                }

                builder.Append(">\n");
                while (index < end)
                {
                    var own = nodes[index].Paragraph.Properties.Numbering!.Number ?? number;
                    WriteListItem(nodes[index], depth + 1, context, ordered && own != number ? own : null);
                    number = own + 1;
                    index++;
                }

                Indent(depth).Append($"</{tag}>\n");
            }
        }

        // Whether an item goes on with the list of the item before it: both are marked in the same
        // way, and its number is the higher. Two lists with nothing between them were one, the
        // second's items counted on from the first's and marked as they are.
        static bool IsSameList(ListNode previous, ListNode node)
        {
            if (previous.Ordered != node.Ordered)
            {
                return false;
            }

            var before = previous.Paragraph.Properties.Numbering!;
            var numbering = node.Paragraph.Properties.Numbering!;
            if (!node.Ordered)
            {
                return BulletStyleType(before.Text) == BulletStyleType(numbering.Text);
            }

            return before.Format == numbering.Format &&
                   !(numbering.Number <= before.Number);
        }

        /// <summary>
        /// A browser draws a list item's marker in the item's own font, size and colour, so the
        /// marker's formatting goes on the <c>&lt;li&gt;</c> and the runs inside carry only what
        /// differs from it. Left on the runs alone, the marker took the body's 11pt black
        /// whatever the item's text was: business-plans/08 and business-plans/12 numbered their
        /// 20pt and 22pt section headings with a body-sized "3.", and resumes/10's accent
        /// bullets and business-plans/12's SWOT bullets drew black. <paramref name="value"/> is the
        /// item's number, where that is not the one after the item before it.
        /// </summary>
        void WriteListItem(ListNode node, int depth, TextContext context, int? value)
        {
            options.Cancellation.ThrowIfCancellationRequested();
            Spill();
            var item = MarkerContext(node.Paragraph, context);
            var parts = MarkerStyle(item, context);

            // The <ol>'s counter draws "N." in its style. A marker that reads otherwise — a
            // multilevel "2.1", "Step 3", "a)", "(iv)", "07." — is written as it reads.
            if (node.Ordered &&
                node.Paragraph.Properties.Numbering is {LevelNumber: not null, Number: { } number} numbering &&
                !CounterDraws(numbering, number))
            {
                parts.Add($"list-style-type: {CssString($"{numbering.Text} ")}");
            }

            // An item is a paragraph, with the spacing Word leaves round it (a slide's bullets have
            // PowerPoint's: Basic.pptx's layouts put 10pt before each, and the stylesheet's bare
            // li ran its lists together), its alignment, its right indent, its borders and its
            // shading. Its left indent is the list's nesting.
            var properties = node.Paragraph.Properties;
            if (properties.SpacingBeforePoints > 0.01)
            {
                parts.Add($"margin-top: {Length(properties.SpacingBeforePoints)}");
            }

            if (properties.SpacingAfterPoints > 0.01)
            {
                parts.Add($"margin-bottom: {Length(properties.SpacingAfterPoints)}");
            }

            // The item's size is its text's, so the line scales the right em.
            if (slideDeck &&
                SlideLineEms(node.Paragraph) is { } ems)
            {
                parts.Add($"line-height: {Number(properties.LineSpacingMultiplier * ems)}");
            }

            switch (properties.Alignment)
            {
                case TextAlignment.Center:
                    parts.Add("text-align: center");
                    break;
                case TextAlignment.Right:
                    parts.Add("text-align: right");
                    break;
                case TextAlignment.Justify:
                    parts.Add("text-align: justify");
                    break;
            }

            if (properties.RightIndentPoints > 0.01)
            {
                parts.Add($"margin-right: {Length(properties.RightIndentPoints)}");
            }

            AppendParagraphBorderStyle(parts, properties);
            if (DocumentExportHelpers.NormalizeColor(properties.BackgroundColorHex) is { } shading)
            {
                parts.Add($"background-color: {shading}");
            }

            Indent(depth).Append("<li");
            if (value != null)
            {
                builder.Append(" value=\"").Append(value.Value).Append('"');
            }

            if (properties.IsRightToLeft)
            {
                builder.Append(" dir=\"rtl\"");
            }

            if (parts.Count > 0)
            {
                builder.Append(" style=\"").Append(string.Join("; ", parts)).Append('"');
            }

            builder.Append('>');
            AppendInline(node.Paragraph.Runs, item);
            if (node.Children.Count > 0)
            {
                builder.Append('\n');
                WriteList(node.Children, depth + 1, item);
                Indent(depth);
            }

            builder.Append("</li>\n");
        }

        // Whether an <ol> in the level's counter style draws the marker as Word does: the number
        // as CSS writes it in a style it has (ListStyleType), and a period. A decimal with a leading
        // zero is not, nor are letters from the 28th on: CSS goes from "aa" to "ab" where Word goes
        // to "bb". Its Roman numerals stop at 3,999.
        static bool CounterDraws(NumberingInfo numbering, int number)
        {
            var counter = numbering.Format switch
            {
                ListNumberFormat.Decimal => number.ToString(CultureInfo.InvariantCulture),
                ListNumberFormat.UpperLetter when number <= 27 => Numerals.Letters(number),
                ListNumberFormat.LowerLetter when number <= 27 => Numerals.Letters(number).ToLowerInvariant(),
                ListNumberFormat.UpperRoman when number <= 3999 => Numerals.Roman(number),
                ListNumberFormat.LowerRoman when number <= 3999 => Numerals.Roman(number).ToLowerInvariant(),
                _ => null
            };
            return counter != null &&
                   numbering.Text == $"{counter}.";
        }

        // The CSS a marker's formatting needs over the context it sits in: what differs in
        // weight, family, colour and size.
        List<string> MarkerStyle(TextContext marker, TextContext context)
        {
            var parts = new List<string>();
            var markerWeight = ElementWeight(marker, bodyFont);
            if (markerWeight != ElementWeight(context, bodyFont))
            {
                parts.Add($"font-weight: {CssWeight(markerWeight)}");
            }

            if (marker.Italic != context.Italic)
            {
                parts.Add(marker.Italic ? "font-style: italic" : "font-style: normal");
            }

            if (marker.FontFamily != context.FontFamily)
            {
                parts.Add($"font-family: {CssFontStack(marker.FontFamily ?? bodyFont ?? "sans-serif")}");
            }

            if (marker.Color != context.Color)
            {
                parts.Add($"color: {marker.Color ?? "#000000"}");
            }

            if (Math.Abs(marker.FontSizePoints - context.FontSizePoints) > 0.01)
            {
                parts.Add($"font-size: {Length(marker.FontSizePoints)}");
            }

            return parts;
        }

        // What a list item sets for its text: its marker's formatting, by the layout engine's
        // rule (CanonicalParagraphMeasurer.MarkerProperties) — a Word paragraph mark's, with what
        // the numbering level states over it. A glyph bullet is drawn from the bullet face whatever
        // the text's, so it takes neither the mark's weight and slant nor its family.
        // An item with no runs has nothing to read a marker from and keeps what it inherits.
        TextContext MarkerContext(ParagraphElement paragraph, TextContext context)
        {
            if (paragraph.Properties.Numbering is not { } numbering ||
                paragraph.Runs.Count == 0)
            {
                return context;
            }

            var marker = CanonicalParagraphMeasurer.MarkerProperties(paragraph, numbering).WithoutRevisionMarkup();
            var glyph = FontHelpers.UseBulletFont(numbering.Text, numbering.FontFamily);
            var color = DocumentExportHelpers.NormalizeColor(marker.ColorHex);
            var sameFamily = string.IsNullOrEmpty(marker.FontFamily) ||
                             string.Equals(marker.FontFamily, context.FontFamily ?? bodyFont, StringComparison.OrdinalIgnoreCase);
            return new(
                glyph ? context.Bold : marker.Bold,
                marker.FontSizePoints > 0 ? marker.FontSizePoints : context.FontSizePoints,
                color == "#000000" ? null : color,
                glyph || sameFamily ? context.FontFamily : marker.FontFamily,
                glyph ? context.Italic : marker.Italic);
        }

        // The CSS list-style-type for an ordered level's counter style, or null for Decimal (the
        // <ol> default, which needs no override). CSS names letter styles "alpha"; the ")" vs "."
        // marker suffix isn't expressible via list-style-type and is left as the CSS default ".".
        // The CSS marker for an unordered level's bullet glyph. Word's Symbol-font "•" is the
        // browser's disc and the Courier "o" its circle; everything else — the Wingdings small
        // square, pointer, and any other glyph the parser surfaced — is emitted as a CSS string
        // marker so the exact character shows. A trailing space keeps the string marker from
        // hugging the item text. Null (no numbering info) leaves the browser default.
        static string? BulletStyleType(string? glyph) => glyph switch
        {
            null or "" => null,
            "•" or "●" => "disc",
            "o" or "○" => "circle",
            _ => CssString($"{glyph} ")
        };

        static string? ListStyleType(ListNumberFormat format) => format switch
        {
            ListNumberFormat.UpperRoman => "upper-roman",
            ListNumberFormat.LowerRoman => "lower-roman",
            ListNumberFormat.UpperLetter => "upper-alpha",
            ListNumberFormat.LowerLetter => "lower-alpha",
            _ => null
        };

        void WriteTable(TableElement table, int depth)
        {
            if (tableNesting >= options.MaxTableNesting)
            {
                LimitExceeded($"A table nested more than {options.MaxTableNesting} deep was left out (HtmlExportOptions.MaxTableNesting).");
                return;
            }

            tableNesting++;
            try
            {
                WriteTableUnbounded(table, depth);
            }
            finally
            {
                tableNesting--;
            }
        }

        // Whether the output has run past HtmlExportOptions.MaxOutputCharacters, warning the first time.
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
            LimitExceeded($"The output passed {options.MaxOutputCharacters} characters, and what followed was left out (HtmlExportOptions.MaxOutputCharacters).");
            return true;
        }

        void LimitExceeded(string message) =>
            options.OnWarning?.Invoke(new(WarningKind.LimitExceeded, message));

        // Whether the entries from here on are a table of contents: in a TOC style, and with text in
        // one of them. A blank paragraph left in a TOC style (newsletters/12's panel) is no contents.
        static bool IsContentsGroup(IReadOnlyList<DocumentElement> elements, int start)
        {
            for (var index = start; index < elements.Count && DocumentExportHelpers.IsContentsEntry(elements[index]); index++)
            {
                if (!IsBlankForHtml((ParagraphElement) elements[index]))
                {
                    return true;
                }
            }

            return false;
        }

        // Whether a table of contents stands in the flow or in a table's cell, at any depth.
        static bool HasContentsEntry(IReadOnlyList<DocumentElement> elements) =>
            elements.Any(_ => DocumentExportHelpers.IsContentsEntry(_) ||
                              _ is TableElement table &&
                              table.Rows.Any(row => row.Cells.Any(cell => HasContentsEntry(cell.Content))));

        // The body's headings at the levels the table of contents lists, as a tree, for it to be
        // written from (HtmlExportOptions.RegenerateTableOfContents). The contents come before the
        // headings they link to, so every body heading's id is given here, in order, for
        // AppendHeading to write.
        void GatherContents(IReadOnlyList<DocumentElement> elements)
        {
            var (first, last) = DocumentExportHelpers.ContentsLevels(source?.FieldCodes ?? []);
            givenHeadingIds = new(ReferenceEqualityComparer.Instance);
            contents = [];
            var open = new Stack<ContentsEntry>();
            foreach (var element in elements)
            {
                if (element is not ParagraphElement paragraph ||
                    DocumentExportHelpers.TryGetHeadingLevel(paragraph.Properties) is not { } level)
                {
                    continue;
                }

                var text = PlainText(paragraph.Runs);
                var id = UniqueHeadingId(text);
                givenHeadingIds[paragraph.Runs] = id;
                if (level < first ||
                    level > last ||
                    id.Length == 0)
                {
                    continue;
                }

                if (DocumentExportHelpers.HeadingNumber(paragraph.Properties) is {Length: > 0} number)
                {
                    text = $"{number.Trim()} {text}";
                }

                var entry = new ContentsEntry(level, text.Trim(), id);
                while (open.Count > 0 &&
                       open.Peek().Level >= level)
                {
                    open.Pop();
                }

                (open.Count > 0 ? open.Peek().Children : contents).Add(entry);
                open.Push(entry);
            }
        }

        void WriteContents(List<ContentsEntry> entries, int depth, bool nested)
        {
            Indent(depth).Append(nested ? "<ul style=\"list-style: none; margin: 0; padding-left: 1.5em\">\n" : "<ul style=\"list-style: none; margin: 0; padding: 0\">\n");
            foreach (var entry in entries)
            {
                Indent(depth + 1).Append("<li><a href=\"#").Append(EncodeAttribute(entry.Id)).Append("\">").Append(EncodeText(entry.Text)).Append("</a>");
                if (entry.Children.Count > 0)
                {
                    builder.Append('\n');
                    WriteContents(entry.Children, depth + 2, nested: true);
                    Indent(depth + 1);
                }

                builder.Append("</li>\n");
            }

            Indent(depth).Append("</ul>\n");
        }

        // A heading the regenerated table of contents lists, and those under it.
        sealed record ContentsEntry(int Level, string Text, string Id)
        {
            public List<ContentsEntry> Children { get; } = [];
        }

        // A figure and its caption (DocumentExportHelpers.IsFigureContent, IsCaption). The figure's
        // margin is taken off, as the paragraphs inside carry Word's spacing.
        void WriteFigure(ParagraphElement figure, ParagraphElement caption, bool captionFirst, int depth)
        {
            Indent(depth).Append("<figure style=\"margin: 0\">\n");
            if (captionFirst)
            {
                WriteWrapped(caption, "figcaption", null, depth + 1);
            }

            WriteBlock(figure, depth + 1);
            if (!captionFirst)
            {
                WriteWrapped(caption, "figcaption", null, depth + 1);
            }

            Indent(depth).Append("</figure>\n");
        }

        // A definition list: each paragraph as written anywhere else, inside its <dt> or <dd>. The
        // list's and the descriptions' own margins are taken off, as the paragraphs carry Word's
        // spacing and indents.
        void WriteDefinitionList(List<ParagraphElement> definitions, int depth)
        {
            Indent(depth).Append("<dl style=\"margin: 0\">\n");
            foreach (var definition in definitions)
            {
                if (DocumentExportHelpers.DefinitionRole(definition) == true)
                {
                    WriteWrapped(definition, "dd", "margin: 0", depth + 1);
                }
                else
                {
                    WriteWrapped(definition, "dt", null, depth + 1);
                }
            }

            Indent(depth).Append("</dl>\n");
        }

        // A paragraph as written anywhere else, inside the element that gives it its part: a caption,
        // a term or a description.
        void WriteWrapped(ParagraphElement paragraph, string tag, string? style, int depth)
        {
            Indent(depth).Append('<').Append(tag);
            if (style != null)
            {
                builder.Append(" style=\"").Append(style).Append('"');
            }

            builder.Append(">\n");
            WriteBlock(paragraph, depth + 1);
            Indent(depth).Append("</").Append(tag).Append(">\n");
        }

        void WriteTableUnbounded(TableElement table, int depth)
        {
            // The caption WriteElements found beside this table, taken before a nested table can.
            var captionBeside = tableCaption;
            tableCaption = null;

            // An HTML table's own caption, which is among its rows (TableRow.IsCaption).
            var captionRows = captionBeside == null ? table.Rows.Where(_ => _.IsCaption).ToList() : [];
            var captionsBelow = table.Rows is not [{IsCaption: true}, ..];
            if (captionRows.Count > 0)
            {
                table = table.WithRows([.. table.Rows.Where(_ => !_.IsCaption)]);
            }

            if (table.Properties.Fill is { } ground)
            {
                Indent(depth).Append("""<div style="position: relative; width: fit-content">""");
                AppendFill(ground, table.Properties.GridColumnWidths?.Sum() ?? 0, DeclaredTops(table)[^1]);
                builder.Append('\n');
            }

            Indent(depth).Append("<table");

            // Its columns run from the right; each cell turns its own text back (WriteRow).
            var rightToLeft = table.Properties.IsRightToLeft;
            if (rightToLeft)
            {
                builder.Append(" dir=\"rtl\"");
            }

            // Word's Alt Text for a table: its title names the table to a screen reader and its
            // description says more.
            if (table.Properties.Caption is { } caption)
            {
                builder.Append(" aria-label=\"").Append(EncodeAttribute(caption)).Append('"');
            }

            if (table.Properties.Description is { } description)
            {
                builder.Append(" aria-description=\"").Append(EncodeAttribute(description)).Append('"');
            }

            // Table-level geometry the stylesheet can't know: w:jc rides on the margins (a
            // centred/right table otherwise renders flush left), w:tblInd indents a left table,
            // and a pct-width table (w:tblW type="pct") fills its container instead of hugging
            // content. dxa widths stay off the table — their columns already carry cell widths.
            // A right-to-left table is placed so from the right.
            var tableStyles = new List<string>();
            var tableProperties = table.Properties;
            var start = rightToLeft ? "right" : "left";
            switch (tableProperties.Alignment)
            {
                case TextAlignment.Center:
                    tableStyles.Add("margin-left: auto; margin-right: auto");
                    break;
                case TextAlignment.Right:
                    tableStyles.Add($"margin-{start}: auto");
                    break;
                default:
                    if (rightToLeft)
                    {
                        tableStyles.Add("margin-left: auto");
                    }

                    if (Math.Abs(tableProperties.IndentPoints) > 0.01)
                    {
                        tableStyles.Add($"margin-{start}: {Length(tableProperties.IndentPoints)}");
                    }

                    break;
            }

            if (tableProperties.FillContainer)
            {
                var fraction = tableProperties.PreferredWidthFraction ?? 1.0;
                tableStyles.Add($"width: {Number(fraction * 100)}%");
            }
            else if (tableProperties.PreferredWidthPoints is > 0 and var preferredWidth &&
                     table.Rows.Any(_ => _.Cells.Any(cell => cell.Properties is {WidthPoints: not > 0, WidthFraction: > 0})))
            {
                // A dxa table whose cells are percentages: they are percentages of the table, so the
                // table needs its width or the browser shrinks it round its content. wedding/05's
                // second sheet of cards came out a third of the page wide, its washes standing
                // beside the cards rather than behind them.
                tableStyles.Add($"width: {Length(preferredWidth)}");
            }

            // w:tblCellSpacing switches Word to the detached-border model: an outer frame around
            // the table plus a box per cell, separated by twice the declared spacing. That is
            // exactly CSS's separate-borders table, so override the stylesheet's collapse and put
            // the table's own borders on the frame (the per-cell boxes already ride on the cells).
            if (tableProperties.CellSpacingPoints > 0)
            {
                tableStyles.Add($"border-collapse: separate; border-spacing: {Length(2 * tableProperties.CellSpacingPoints)}");
                if (TableLayout.Frame(tableProperties) is {HasAnyBorder: true} frame)
                {
                    AppendBorders(tableStyles, frame);
                }

                if (table.Rows.SelectMany(_ => _.Cells).FirstOrDefault(_ => _.Properties.GapColorHex != null) is { } filled &&
                    DocumentExportHelpers.NormalizeColor(filled.Properties.GapColorHex) is { } gapColor)
                {
                    tableStyles.Add($"background-color: {gapColor}");
                }
            }

            if (tableStyles.Count > 0)
            {
                builder.Append(" style=\"").Append(string.Join("; ", tableStyles)).Append('"');
            }

            builder.Append(">\n");

            // A browser centres a caption; the paragraph inside carries Word's alignment.
            if (captionBeside is var (captionParagraph, below))
            {
                WriteWrapped(captionParagraph, "caption", CaptionStyle(below, rightToLeft), depth + 1);
            }
            else if (captionRows.Count > 0)
            {
                Indent(depth + 1).Append("<caption style=\"").Append(CaptionStyle(captionsBelow, rightToLeft)).Append("\">\n");
                WriteElements([.. captionRows.SelectMany(_ => _.Cells).SelectMany(_ => _.Content)], depth + 2);
                Indent(depth + 1).Append("</caption>\n");
            }

            var rows = table.Rows;
            var totalColumns = 0;
            foreach (var row in rows)
            {
                var width = row.GridBefore + row.GridAfter;
                foreach (var cell in row.Cells)
                {
                    width += Math.Max(1, cell.Properties.GridSpan);
                }

                totalColumns = Math.Max(totalColumns, width);
            }

            // Where a cell spans grid columns the browser has to infer the grid from cells of
            // different spans, and gets it wrong: newsletters/12's quote row spans six of nine
            // columns, came out at 45% of the table where Word's is 60%, and the dash column
            // anchored at the quote's edge landed on the text beside it. Its own grid settles it.
            if (tableProperties.GridColumnWidths is { } grid &&
                grid.Count == totalColumns &&
                rows.Any(_ => _.Cells.Any(cell => cell.Properties.GridSpan > 1)))
            {
                Indent(depth + 1).Append("<colgroup>");
                foreach (var column in grid)
                {
                    builder.Append($"<col style=\"width: {Length(column)}\">");
                }

                builder.Append("</colgroup>\n");
            }

            var headerRowCount = 0;
            while (headerRowCount < rows.Count &&
                   rows[headerRowCount].IsHeader)
            {
                headerRowCount++;
            }

            if (headerRowCount > 0)
            {
                Indent(depth + 1).Append("<thead>\n");
                for (var rowIndex = 0; rowIndex < headerRowCount; rowIndex++)
                {
                    WriteRow(table, rowIndex, depth + 2, header: true, totalColumns);
                }

                Indent(depth + 1).Append("</thead>\n");
            }

            // A look that sets the last row apart makes it a total row: a <tfoot>, where a body is
            // left above it and no cell merges down into it (a rowspan cannot cross from <tbody>
            // into <tfoot>: brochures/04's layout table lost its quote's column that way).
            var bodyEnd = table.Properties.HasTotalRow &&
                          rows.Count - headerRowCount > 1 &&
                          rows[^1].Cells.All(_ => _.Properties.VerticalMerge != VerticalMergeType.Continue)
                ? rows.Count - 1
                : rows.Count;
            Indent(depth + 1).Append("<tbody>\n");
            for (var rowIndex = headerRowCount; rowIndex < bodyEnd; rowIndex++)
            {
                WriteRow(table, rowIndex, depth + 2, header: false, totalColumns);
            }

            Indent(depth + 1).Append("</tbody>\n");
            if (bodyEnd < rows.Count)
            {
                Indent(depth + 1).Append("<tfoot>\n");
                WriteRow(table, bodyEnd, depth + 2, header: false, totalColumns);
                Indent(depth + 1).Append("</tfoot>\n");
            }

            Indent(depth).Append("</table>\n");
            if (table.Properties.Fill != null)
            {
                Indent(depth).Append("</div>\n");
            }
        }

        // What fills a slide's table or one of its cells (TableCellProperties.Fill), under what stands in it and
        // as large as that comes out, laid as Fragmenter.PlaceFill lays it.
        void AppendFill(FloatingShapeElement fill, double width, double height, double fromLeft = 0, double fromTop = 0)
        {
            if (width <= 0.01 || height <= 0.01)
            {
                return;
            }

            builder.Append($"""<svg style="position: absolute; left: 0; top: 0; width: 100%; height: 100%; z-index: -1" viewBox="0 0 {Number(width)} {Number(height)}" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg">""");
            AppendShapeFigure(fill.Over(width, height, fromLeft, fromTop), 0, 0, width, height);
            builder.Append("</svg>");
        }

        // Where each row of a slide's table says it begins, and at the end where the last one stops: a row's
        // height leaves its cells' margins out (SlideTableParser). Worked out once for all of a table's cells.
        double[] DeclaredTops(TableElement table)
        {
            if (declaredTops is { } known &&
                known.Table == table)
            {
                return known.Tops;
            }

            var tops = new double[table.Rows.Count + 1];
            for (var index = 0; index < table.Rows.Count; index++)
            {
                var row = table.Rows[index];
                var (above, below) = TableLayout.RowVerticalPadding(row, table.Properties);
                tops[index + 1] = tops[index] + (row.HeightPoints ?? 0) + above + below;
            }

            declaredTops = (table, tops);
            return tops;
        }

        static string CaptionStyle(bool below, bool rightToLeft)
        {
            var style = below ? "text-align: start; caption-side: bottom" : "text-align: start";
            return rightToLeft ? $"direction: ltr; {style}" : style;
        }

        void WriteRow(TableElement table, int rowIndex, int depth, bool header, int totalColumns)
        {
            options.Cancellation.ThrowIfCancellationRequested();
            Spill();
            var rows = table.Rows;
            Indent(depth).Append("<tr");

            // An explicit w:trHeight becomes a row height. CSS treats a table-row height as a
            // minimum (the row still grows with its content), which matches Word's default
            // "atLeast" rule; "exact" rows get the same treatment — close enough, since clipping
            // overflow is not representable on a <tr>.
            //
            // Word's height is not the row's whole height, where a <tr>'s is: an "atLeast" height
            // floors the cells' CONTENT box, their top and bottom margins outside it, and an exact
            // one is the declared height and the bottom margin (TableLayout.DeclaredRowHeight).
            // wedding/06's last card row declares 64.8pt under margins of 2.85 and 76.55 and stands
            // 146.8pt in Word; read as the whole row it stood 92pt, and the card 54pt short.
            if (rows[rowIndex].HeightPoints is { } heightPoints and > 0)
            {
                var (rowTop, rowBottom) = TableLayout.RowVerticalPadding(rows[rowIndex], table.Properties);
                var margins = rows[rowIndex].IsExactHeight ? rowBottom : rowTop + rowBottom;
                builder.Append(" style=\"height: ").Append(Length(heightPoints + margins)).Append('"');
            }

            builder.Append(">\n");

            var cells = rows[rowIndex].Cells;
            var gridColumn = rows[rowIndex].GridBefore;

            // w:gridBefore leaves grid columns empty ahead of the row's first cell; one bare cell keeps
            // the rest in their columns.
            if (gridColumn > 0)
            {
                Indent(depth + 1).Append("<td");
                if (gridColumn > 1)
                {
                    builder.Append(" colspan=\"").Append(gridColumn).Append('"');
                }

                builder.Append("></td>\n");
            }

            foreach (var cell in cells)
            {
                var properties = cell.Properties;
                var span = Math.Max(1, properties.GridSpan);
                if (properties.VerticalMerge == VerticalMergeType.Continue)
                {
                    gridColumn += span;
                    continue;
                }

                var tag = header ? "th" : "td";
                Indent(depth + 1).Append('<').Append(tag);
                if (table.Properties.IsRightToLeft)
                {
                    builder.Append(" dir=\"ltr\"");
                }

                if (header)
                {
                    builder.Append(span > 1 ? " scope=\"colgroup\"" : " scope=\"col\"");
                }

                if (span > 1)
                {
                    builder.Append(" colspan=\"").Append(span).Append('"');
                }

                var rowSpan = properties.VerticalMerge == VerticalMergeType.Restart
                    ? ComputeRowSpan(rows, rowIndex, gridColumn)
                    : 1;
                if (rowSpan > 1)
                {
                    builder.Append(" rowspan=\"").Append(rowSpan).Append('"');
                }

                // Resolve the cell's effective borders through the shared cell→table→inside cascade,
                // so a cell inherits the table's grid/outline borders when it sets none of its own.
                var borders = TableLayout.ResolveCellBorders(
                    properties, table.Properties, rowIndex, gridColumn, rows.Count, totalColumns, rows[rowIndex], rows);

                var cellStyle = CellStyle(properties, borders, table.Properties, rows[rowIndex]);

                // A cell holding anchored art, or filled with a shape, becomes the positioning context for it
                // (below).
                if (cell.Floats.Count > 0 ||
                    properties.Fill != null)
                {
                    cellStyle = cellStyle == null ? "position: relative" : $"{cellStyle}; position: relative";
                }

                // Cell paragraphs render inline (see AppendCellContent), so their alignment must
                // ride on the cell: when every non-heading paragraph shares one non-left alignment
                // (card/label templates centre their panel text), emit it as the td's text-align.
                var cellAlign = CommonCellAlignment(cell.Content);
                if (cellAlign != null)
                {
                    cellStyle = cellStyle == null ? cellAlign : $"{cellStyle}; {cellAlign}";
                }

                if (cellStyle != null)
                {
                    builder.Append(" style=\"").Append(cellStyle).Append('"');
                }

                builder.Append('>');
                if (properties.Fill is { } fill)
                {
                    var tops = DeclaredTops(table);
                    AppendFill(
                        fill,
                        properties.WidthPoints ?? 0,
                        tops[Math.Min(rowIndex + rowSpan, rows.Count)] - tops[rowIndex],
                        table.Properties.GridColumnWidths?.Take(gridColumn).Sum() ?? 0,
                        tops[rowIndex]);
                }

                AppendCellFloats(cell);
                if (properties.Icon is { } icon &&
                    DocumentExportHelpers.IconGlyph(icon) is var (glyph, glyphColor))
                {
                    builder.Append("<span style=\"color: #").Append(glyphColor).Append("\">").Append(glyph).Append("</span>");
                }

                AppendCellContent(cell.Content, depth + 1, CellMeasure(properties, table.Properties), table.Properties.IsSheetGrid || rows[rowIndex].IsExactHeight);
                builder.Append($"</{tag}>\n");
                gridColumn += span;
            }

            Indent(depth).Append("</tr>\n");
        }

        // Per-cell layout that the shared stylesheet can't express: explicit column width, shading,
        // a non-default vertical alignment, declared cell margins, text direction, diagonals, and
        // resolved borders. Top alignment is the td/th stylesheet default, so only middle/bottom
        // are emitted.
        static string? CellStyle(TableCellProperties properties, CellBorders? borders, TableProperties tableProperties, TableRow row)
        {
            var parts = new List<string>();

            if (properties.WidthPoints is > 0)
            {
                parts.Add($"width: {properties.WidthPoints.Value.ToString("0.##", CultureInfo.InvariantCulture)}pt");
            }
            else if (properties.WidthFraction is > 0)
            {
                // w:tcW type="pct" — a percentage column. Without it the browser sizes the column
                // to content, which collapsed menus/04's wide pct meal cells to ~40px stubs beside
                // their day labels.
                parts.Add($"width: {Number(properties.WidthFraction.Value * 100)}%");
            }

            var background = DocumentExportHelpers.NormalizeColor(properties.BackgroundColorHex);
            if (background != null)
            {
                parts.Add($"background-color: {background}");
            }

            // A spreadsheet data bar: its share of the cell in its colour from the left, over the fill
            if (properties.DataBar is { } bar &&
                DocumentExportHelpers.NormalizeColor(bar.ColorHex) is { } barColor)
            {
                var share = Number(Math.Clamp(bar.Fraction, 0, 1) * 100);
                parts.Add($"background-image: linear-gradient(to right, {barColor} {share}%, transparent {share}%)");
            }

            var verticalAlign = properties.VerticalAlignment switch
            {
                CellVerticalAlignment.Center => "middle",
                CellVerticalAlignment.Bottom => "bottom",
                _ => null
            };
            if (verticalAlign != null)
            {
                parts.Add($"vertical-align: {verticalAlign}");
            }

            // Declared cell margins (w:tcMar / w:tblCellMar) become padding. A per-cell override is
            // always the author's explicit ask; the table-wide default is emitted only when it
            // exceeds the stylesheet's generic 4pt/7pt look, or is declared narrowing the sides below
            // Word's own 5.4pt — an ordinary Word default (0 vertical, 5.4pt horizontal) keeps the shared rule.
            // labels/09's ticket stubs zero the sides to fit a 26.25pt table in a 27pt cell, and
            // the stylesheet's 7pt either side clipped the ticket numbers.
            //
            // A row's top and bottom margins are shared: every cell takes the largest each side
            // declares across it, as the engine sets them (TableLayout.GetEffectivePadding). labels/10's
            // first column declares a 0 top where its neighbours declare 14.4pt, and Word sets all three
            // on one line; read per cell, the first column's text stood a margin high.
            var tablePadding = tableProperties.DefaultCellPadding;
            var (rowTop, rowBottom) = TableLayout.RowVerticalPadding(row, tableProperties);
            var padding = properties.Padding != null ||
                          ExceedsStylesheetPadding(tablePadding) ||
                          tableProperties.DefaultCellPaddingDeclared && NarrowsWordSides(tablePadding) ||
                          rowTop > tablePadding.Top + 0.01 ||
                          rowBottom > tablePadding.Bottom + 0.01
                ? TableLayout.GetEffectivePadding(properties, tableProperties, row)
                : null;
            if (padding != null)
            {
                parts.Add($"padding: {BoxShorthand(padding.Top, padding.Right, padding.Bottom, padding.Left)}");
            }

            // w:textDirection — btLr reads bottom-up along the left edge, tbRl top-down along the
            // right. Both are real CSS writing modes, so the browser wraps the vertical text itself.
            var writingMode = properties.TextDirection switch
            {
                CellTextDirection.BottomToTop => "writing-mode: sideways-lr",
                CellTextDirection.TopToBottom => "writing-mode: vertical-rl",
                _ => null
            };
            if (writingMode != null)
            {
                parts.Add(writingMode);
            }

            if (borders is {HasAnyBorder: true})
            {
                AppendBorders(parts, borders);
            }

            // w:tl2br / w:tr2bl — CSS has no diagonal border, but a corner-to-corner gradient band
            // draws the same line: the `to bottom left` gradient line's perpendicular through 50%
            // passes exactly through the top-left and bottom-right corners (and mirrored for the
            // other diagonal), so the coloured band is the diagonal at the declared width.
            if (properties.Diagonals is {HasAny: true} diagonals)
            {
                var lines = new List<string>();
                if (diagonals.Down.IsVisible)
                {
                    lines.Add(DiagonalGradient("to bottom left", diagonals.Down));
                }

                if (diagonals.Up.IsVisible)
                {
                    lines.Add(DiagonalGradient("to bottom right", diagonals.Up));
                }

                parts.Add($"background-image: {string.Join(", ", lines)}");
            }

            if (parts.Count == 0)
            {
                return null;
            }

            return string.Join(';', parts);
        }

        static string DiagonalGradient(string direction, BorderEdge edge)
        {
            var color = DocumentExportHelpers.NormalizeColor(edge.ColorHex) ?? "#000000";
            var half = Length(Math.Max(edge.WidthPoints, 0.5) / 2);
            return $"linear-gradient({direction}, transparent calc(50% - {half}), {color} calc(50% - {half}), {color} calc(50% + {half}), transparent calc(50% + {half}))";
        }

        // True when any edge of the table-wide cell margin visibly exceeds the stylesheet's
        // td/th padding (4pt vertical, 7pt horizontal).
        static bool ExceedsStylesheetPadding(CellSpacing padding) =>
            padding.Top > 4.05 || padding.Bottom > 4.05 || padding.Left > 7.05 || padding.Right > 7.05;

        // True when the table-wide cell margin sets either side visibly under Word's default 5.4pt.
        static bool NarrowsWordSides(CellSpacing padding) =>
            padding.Left < 5.35 || padding.Right < 5.35;

        // Emits the minimal CSS border declarations for a four-edge border set: a single shorthand
        // when all four edges are present and identical, otherwise one declaration per visible edge.
        static void AppendBorders(List<string> parts, CellBorders borders)
        {
            if (borders.Top.IsVisible &&
                borders.Right.IsVisible &&
                borders.Bottom.IsVisible &&
                borders.Left.IsVisible &&
                borders.Top == borders.Right &&
                borders.Right == borders.Bottom &&
                borders.Bottom == borders.Left)
            {
                parts.Add($"border: {BorderCss(borders.Top)}");
                return;
            }

            if (borders.Top.IsVisible)
            {
                parts.Add($"border-top: {BorderCss(borders.Top)}");
            }

            if (borders.Right.IsVisible)
            {
                parts.Add($"border-right: {BorderCss(borders.Right)}");
            }

            if (borders.Bottom.IsVisible)
            {
                parts.Add($"border-bottom: {BorderCss(borders.Bottom)}");
            }

            if (borders.Left.IsVisible)
            {
                parts.Add($"border-left: {BorderCss(borders.Left)}");
            }
        }

        public static string BorderCss(BorderEdge edge)
        {
            // CSS has no equivalent for OOXML's thin/thick pairs or the wave styles, so those map
            // to the nearest keyword: any multi-line style becomes `double`, any broken one
            // `dashed`/`dotted`. `groove`/`ridge`/`inset`/`outset` do exist in CSS and carry over.
            var style = edge.Style switch
            {
                BorderLineStyle.None => "none",
                BorderLineStyle.Dotted => "dotted",
                BorderLineStyle.Dashed or BorderLineStyle.DashSmallGap or BorderLineStyle.DashDotStroked or
                    BorderLineStyle.DotDash or BorderLineStyle.DotDotDash => "dashed",
                BorderLineStyle.Double or BorderLineStyle.Triple or BorderLineStyle.DoubleWave or
                    BorderLineStyle.ThinThickSmallGap or BorderLineStyle.ThickThinSmallGap or BorderLineStyle.ThinThickThinSmallGap or
                    BorderLineStyle.ThinThickMediumGap or BorderLineStyle.ThickThinMediumGap or BorderLineStyle.ThinThickThinMediumGap or
                    BorderLineStyle.ThinThickLargeGap or BorderLineStyle.ThickThinLargeGap or BorderLineStyle.ThinThickThinLargeGap => "double",
                BorderLineStyle.ThreeDEngrave => "groove",
                BorderLineStyle.ThreeDEmboss => "ridge",
                BorderLineStyle.Inset => "inset",
                BorderLineStyle.Outset => "outset",
                _ => "solid"
            };
            var color = DocumentExportHelpers.NormalizeColor(edge.ColorHex) ?? "#000000";

            // A CSS double's width is the whole three-band stack (line, gap, line in equal thirds),
            // while w:sz declares one LINE. Emitting the declared width gave the browser too little
            // room to draw two lines at all — "1.5pt double" is under the ~3px minimum and renders
            // as a single thin rule — so multi-line styles emit the stack the raster backends
            // actually reserve (BorderStroke.Extent), which the browser then divides back into
            // Word's two visible rules.
            var width = style == "double"
                ? BorderStroke.Extent(edge.Style, edge.WidthPoints, BorderStroke.Scope.Cell)
                : edge.WidthPoints;
            return $"{width.ToString("0.##", CultureInfo.InvariantCulture)}pt {style} {color}";
        }

        static int ComputeRowSpan(IReadOnlyList<TableRow> rows, int startRow, int gridColumn)
        {
            var span = 1;
            for (var rowIndex = startRow + 1; rowIndex < rows.Count; rowIndex++)
            {
                if (ColumnIsVerticalContinue(rows[rowIndex], gridColumn))
                {
                    span++;
                }
                else
                {
                    break;
                }
            }

            return span;
        }

        static bool ColumnIsVerticalContinue(TableRow row, int gridColumn)
        {
            var column = row.GridBefore;
            foreach (var cell in row.Cells)
            {
                if (column == gridColumn)
                {
                    return cell.Properties.VerticalMerge == VerticalMergeType.Continue;
                }

                column += Math.Max(1, cell.Properties.GridSpan);
            }

            return false;
        }

        // The single alignment shared by every non-blank, non-heading paragraph in the cell, as a
        // "text-align: ..." declaration — null when the cell has no such paragraphs, they disagree,
        // or they are left-aligned (the td default). Headings carry their own alignment already.
        static string? CommonCellAlignment(IReadOnlyList<DocumentElement> content)
        {
            TextAlignment? common = null;
            foreach (var element in content)
            {
                if (element is not ParagraphElement paragraph ||
                    IsBlankForHtml(paragraph) ||
                    DocumentExportHelpers.TryGetHeadingLevel(paragraph.Properties) != null)
                {
                    continue;
                }

                if (common == null)
                {
                    common = paragraph.Properties.Alignment;
                }
                else if (common != paragraph.Properties.Alignment)
                {
                    return null;
                }
            }

            return common switch
            {
                TextAlignment.Center => "text-align: center",
                TextAlignment.Right => "text-align: right",
                TextAlignment.Justify => "text-align: justify",
                _ => null
            };
        }

        // The width a cell's paragraphs are set in: its declared width less its side margins, or
        // the page's content width where the cell declares none (a percentage or an autofit
        // column, whose width only the browser will know).
        double CellMeasure(TableCellProperties properties, TableProperties tableProperties)
        {
            if (properties.WidthPoints is not > 0)
            {
                return pageSettings.ContentWidth;
            }

            var padding = properties.Padding ?? tableProperties.DefaultCellPadding;
            return Math.Max(0, properties.WidthPoints.Value - padding.Left - padding.Right);
        }

        void AppendCellContent(IReadOnlyList<DocumentElement> content, int depth, double measure, bool heightIsRows = false)
        {
            if (JoinsAny(content, 0, content.Count))
            {
                content = Joined(content, 0, content.Count);
            }

            // Cell paragraphs render inline (separated by <br />) except heading-styled ones, which
            // emit as real <hN> blocks — a heading inside a table cell stays a heading
            // ("<td><h1>SCHEDULE</h1></td>"). Headings being block-level also mean no <br /> is needed
            // either side of them. Nested tables and block images keep their content in the cell
            // instead of being dropped.
            var separatorPending = false;
            for (var index = 0; index < content.Count; index++)
            {
                var element = content[index];
                if (element is ParagraphElement withdrawn &&
                    Withdrawn(withdrawn))
                {
                    continue;
                }

                // A table of contents set in a cell (table_of_contents/03, brochures/05's panel) is a
                // <nav> as one in the flow is: block-level, so it needs no <br /> either side.
                if (!writingContents &&
                    IsContentsGroup(content, index))
                {
                    var entries = new List<DocumentElement>();
                    while (index < content.Count &&
                           DocumentExportHelpers.IsContentsEntry(content[index]))
                    {
                        entries.Add(content[index]);
                        index++;
                    }

                    index--;
                    builder.Append('\n');
                    Indent(depth + 1).Append("<nav aria-label=\"Table of contents\">\n");
                    if (contents is {Count: > 0})
                    {
                        WriteContents(contents, depth + 2, nested: false);
                    }
                    else
                    {
                        writingContents = true;
                        Indent(depth + 2);
                        AppendCellContent(entries, depth + 2, measure, heightIsRows);
                        builder.Append('\n');
                        writingContents = false;
                    }

                    Indent(depth + 1).Append("</nav>\n");
                    Indent(depth);
                    separatorPending = false;
                    continue;
                }

                // Consecutive numbered paragraphs become a real <ul>/<ol>, exactly as at body
                // level — a bulleted cell keeps its bullets. Lists are block-level, so like
                // headings they need no <br /> on either side.
                if (DocumentExportHelpers.IsListItem(element))
                {
                    var items = new List<ParagraphElement>();
                    while (index < content.Count &&
                           DocumentExportHelpers.IsListItem(content[index]) &&
                           !Withdrawn((ParagraphElement) content[index]))
                    {
                        items.Add((ParagraphElement) content[index]);
                        index++;
                    }

                    index--;
                    builder.Append('\n');
                    WriteList(DocumentExportHelpers.BuildListForest(SpacedItems(items)), depth + 1);
                    Indent(depth);
                    separatorPending = false;
                    continue;
                }

                switch (element)
                {
                    case ParagraphElement paragraph when !IsBlankForHtml(paragraph):
                        var level = DocumentExportHelpers.TryGetHeadingLevel(paragraph.Properties);
                        if (level != null)
                        {
                            borderGroupPrevious = index > 0 ? (content[index - 1] as ParagraphElement)?.Properties : null;
                            borderGroupNext = index + 1 < content.Count ? (content[index + 1] as ParagraphElement)?.Properties : null;
                            AppendHeading(paragraph, level.Value);
                            borderGroupPrevious = null;
                            borderGroupNext = null;
                            separatorPending = false;
                        }
                        else if (TryWriteTabbedParagraph(paragraph, depth, measure, inCell: true))
                        {
                            // A cell paragraph set against its own tab stops is a block of flex
                            // boxes like one in the flow. Joined inline with the rest of the cell
                            // each tab was a single space: table_of_contents/03's entries and the
                            // contents panels of brochures/05 and business-plans/13 ran their page
                            // numbers on after the titles, with no leader.
                            separatorPending = false;
                        }
                        else if (paragraph.Properties.SpacingBeforePoints > 0.01 ||
                                 paragraph.Properties.SpacingAfterPoints > 0.01 ||
                                 paragraph.Properties.Borders is {HasAnyBorder: true} ||
                                 DocumentExportHelpers.NormalizeColor(paragraph.Properties.BackgroundColorHex) != null ||
                                 HasIndent(paragraph.Properties))
                        {
                            // A cell paragraph that declares before/after spacing renders as a real
                            // block so the spacing survives — the <br /> join below drops it, which
                            // is how a letter template keeping its body in a cell and separating
                            // blocks with w:spacing (rather than empty paragraphs) read as one
                            // run-together mass (todo #35: cover-letters/05..12, letters/12,
                            // newsletters/03). Margins are explicit because the stylesheet's p rule
                            // would otherwise donate its own 8pt to every such paragraph. A bordered
                            // cell paragraph takes the same block form so its w:pBdr rules survive
                            // (resumes/08's separator rules above EXPERIENCE/ABOUT ME), with the
                            // border-group law applied against its paragraph siblings.
                            List<string> cellBlockParts =
                            [
                                $"margin: {Length(paragraph.Properties.SpacingBeforePoints)} 0 {Length(paragraph.Properties.SpacingAfterPoints)}"
                            ];

                            // An indented cell paragraph keeps its indents the same way: joined inline
                            // they were lost, and business/05's address, set in a Footer style indented
                            // 216pt and centred in what is left, centred on the whole cell instead.
                            AppendIndentStyle(cellBlockParts, paragraph.Properties);
                            borderGroupPrevious = index > 0 ? (content[index - 1] as ParagraphElement)?.Properties : null;
                            borderGroupNext = index + 1 < content.Count ? (content[index + 1] as ParagraphElement)?.Properties : null;
                            AppendParagraphBorderStyle(cellBlockParts, paragraph.Properties);
                            borderGroupPrevious = null;
                            borderGroupNext = null;

                            // Paragraph shading takes the block form too, as AppendParagraphStyle gives it
                            // in the flow: brochures/06's olive QuoteAlt/QuoteSource box exported as its
                            // outline alone, the white quote inside it invisible on the white page.
                            if (DocumentExportHelpers.NormalizeColor(paragraph.Properties.BackgroundColorHex) is { } cellShading)
                            {
                                cellBlockParts.Add($"background-color: {cellShading}");
                            }

                            builder
                                .Append("<p style=\"")
                                .Append(string.Join("; ", cellBlockParts))
                                .Append("\">");
                            AppendInline(paragraph.Runs);
                            builder.Append("</p>");
                            separatorPending = false;
                        }
                        else if (CellLineStyle(paragraph) is { } lineStyle)
                        {
                            // A line of one face and size is set on that face's own line, as Word
                            // sets it: joined inline it took the cell's line on the em, and
                            // wedding/02's "For their Bridal Shower!", 1.5 lines of Avenir Next, stood
                            // 11.9pt where Word's is 20, each card 8pt short.
                            builder
                                .Append("<div style=\"")
                                .Append(lineStyle)
                                .Append("\">");
                            AppendInline(paragraph.Runs);
                            builder.Append("</div>");
                            separatorPending = false;
                        }
                        else
                        {
                            if (separatorPending)
                            {
                                builder.Append("<br />");
                            }

                            AppendInline(paragraph.Runs);
                            separatorPending = true;
                        }

                        break;
                    case ParagraphElement:
                        // An empty cell paragraph is a blank line — Word's inter-line spacer inside
                        // the cell (a résumé's contact block, a letter body). Reserve it with a
                        // <br /> so "text / <empty> / text" keeps its gap instead of collapsing to a
                        // single break; the body path spaces the same empty paragraph with a
                        // one-line <p>. Left blank once (leading empty) contributes no break.
                        if (separatorPending)
                        {
                            builder.Append("<br />");
                        }

                        separatorPending = true;
                        break;
                    case TableElement nestedTable:
                        builder.Append('\n');
                        WriteTable(nestedTable, depth + 1);
                        Indent(depth);
                        separatorPending = false;
                        break;
                    case ImageElement image:
                        if (separatorPending)
                        {
                            builder.Append("<br />");
                        }

                        AppendLinePicture(Picture(image));
                        separatorPending = true;
                        break;
                    case FloatingImageElement anchoredImage:
                        if (separatorPending)
                        {
                            builder.Append("<br />");
                        }

                        AppendLinePicture(anchoredImage);
                        separatorPending = true;
                        break;
                    case ContentControlElement contentControl:
                        // A content control's text is a line of the cell as a paragraph's is — a
                        // template's fill-in fields (a name, a date, a contact block) live in
                        // cells, and fell off this switch with no output. CellParagraph is what
                        // the layout sets in a cell: the control's runs, its text, or its date.
                        if (contentControl.CellParagraph is { } controlParagraph)
                        {
                            AppendCellLine(() => AppendInline(controlParagraph.Runs));
                        }

                        break;
                    case TextFormFieldElement textField:
                        AppendCellLine(() => builder.Append(EncodeText(textField.Value.Length > 0 ? textField.Value : textField.DefaultText ?? "")));
                        break;
                    case DropDownFormFieldElement dropDown:
                        AppendCellLine(() => builder.Append(EncodeText(SelectedItem(dropDown))));
                        break;
                    case CheckBoxFormFieldElement checkBox:
                        AppendCellLine(() => builder.Append(checkBox.Checked ? "☑" : "☐"));
                        break;
                    case HorizontalRuleElement:
                        builder.Append("<hr />");
                        separatorPending = false;
                        break;
                    case PositionedFrameElement frame:
                        builder.Append('\n');
                        Indent(depth + 1).Append("<div>\n");
                        WriteElements(frame.Content, depth + 2);
                        Indent(depth + 1).Append("</div>\n");
                        Indent(depth);
                        separatorPending = false;
                        break;
                    case FloatingChartElement chart:
                        // The parser detaches pictures, shapes, text boxes and WordArt into the
                        // cell's floats, but not charts: one stays in the content and is drawn in
                        // the cell's flow, in its box.
                        AppendCellLine(() => AppendInlineChart(chart.Chart, chart.WidthPoints, chart.HeightPoints, chart.Scale));
                        break;
                    case PageBreakElement or ColumnBreakElement or SectionBreakElement or LineBreakElement:
                        break;
                    default:
                        options.OnWarning?.Invoke(
                            new(
                                WarningKind.UnsupportedElement,
                                $"{element.GetType().Name} in a table cell cannot be represented in the HTML export and was dropped."));
                        break;
                    case WordArtElement wordArt:
                        // A WordArt inside cell content fell off this switch with no output at
                        // all — wedding/08's circled "&" badge glyph, brochures/08's "Contoso
                        // Logo" frame. Written with its box chrome like the body path.
                        if (separatorPending)
                        {
                            builder.Append("<br />");
                        }

                        builder.Append('\n');
                        WriteInlineWordArt(wordArt, depth + 1);
                        Indent(depth);
                        separatorPending = false;
                        break;
                }
            }

            // The <br /> an empty paragraph leaves is only a line once something follows it, so a
            // cell that ENDS on an empty paragraph — or holds nothing else — lost that line, where
            // Word gives it one. wedding/02's cards are rows of empty cells under 70.9pt top
            // margins, and each card came out 35pt short, its florals spilling past the frame. Not
            // where the row decides the height: a row of exact height, whose empty line Word clips
            // to it (labels/09's tickets grew past their art), or a sheet's grid, whose empty cells
            // are the parser's rather than paragraphs of the book's.
            if (!heightIsRows &&
                content.Count > 0 &&
                content[^1] is ParagraphElement {Properties.Numbering: null, IsCollapsedCellMark: false} last &&
                IsBlankForHtml(last))
            {
                // A block of its own, at the paragraph mark's size and the paragraph's line spacing
                // (wedding/02's Normal sets 1.5), so a small mark sets a small line: inline, the
                // cell's own 11pt line held header_full_bleed_banner's 4pt banner rows open.
                List<string> parts = [];
                if ((last.Properties.ParagraphMarkFontSizePoints ?? (last.Runs.Count > 0 ? last.Runs[0].Properties.FontSizePoints : null)) is { } markSize)
                {
                    parts.Add($"font-size: {Length(markSize)}");
                }

                if (last.Properties.LineSpacingRule == LineSpacingRule.Auto)
                {
                    // In the mark face's own line, as a body spacer is (WriteParagraph).
                    var ems = FaceLineEms(last.Properties.ParagraphMarkFontFamily, last.Properties.ParagraphMarkRunProperties?.Bold ?? false) ?? 1;
                    parts.Add($"line-height: {Number(last.Properties.LineSpacingMultiplier * ems)}");
                }
                else if (last.Properties.LineSpacingPoints > 0.01)
                {
                    parts.Add($"line-height: {Length(last.Properties.LineSpacingPoints)}");
                }

                builder.Append(parts.Count == 0 ? "<div>&nbsp;</div>" : $"<div style=\"{string.Join("; ", parts)}\">&nbsp;</div>");
            }

            // A line of the cell joined to the one before it, as a plain cell paragraph is.
            void AppendCellLine(Action write)
            {
                if (separatorPending)
                {
                    builder.Append("<br />");
                }

                write();
                separatorPending = true;
            }
        }

        /// <summary>
        /// Emits a cell's anchored art. The DOCX parser DETACHES a float out of the cell's flow
        /// content into <see cref="TableCell.Floats"/> (so the cell measures without it), and the
        /// HTML export read only the content — so every cell-anchored drawing was silently dropped:
        /// the missing hexagon accents, corner graphics and banner blobs logged against labels/14,
        /// business/04-05, brochures/04/06/07, letters/13 and menus/06. They are placed against the
        /// cell, which Word also does (<c>wp:anchor@layoutInCell</c>, default true), and the cell
        /// carries <c>position: relative</c> for them.
        /// </summary>
        // A picture in a cell that the cell's text wraps around (square, tight, through) or that
        // stands between its lines (top and bottom), which fell through AppendCellFloats with no
        // output. It floats to the side of the cell its centre is on, with its wrap distances as
        // margins, as one in the body does (WriteFloatingImage); a top-and-bottom one is a block.
        void AppendCellWrappedImage(FloatingImageElement image, TableCell cell)
        {
            image = Softened(image);
            if (PictureSource(image) is not { } source)
            {
                return;
            }

            string style;
            if (image.WrapType == WrapType.TopAndBottom)
            {
                style = "display: block";
            }
            else
            {
                var side = image.WrapTextSide switch
                {
                    WrapTextSide.Left => "right",
                    WrapTextSide.Right => "left",
                    _ => cell.Properties.WidthPoints is { } cellWidth &&
                         image.HorizontalPositionPoints + image.WidthPoints / 2 > cellWidth / 2
                        ? "right"
                        : "left"
                };
                style = $"float: {side}; clear: {side}";
            }

            if (Math.Abs(image.WrapDistanceTopPoints) > 0.01 ||
                Math.Abs(image.WrapDistanceRightPoints) > 0.01 ||
                Math.Abs(image.WrapDistanceBottomPoints) > 0.01 ||
                Math.Abs(image.WrapDistanceLeftPoints) > 0.01)
            {
                style += $"; margin: {BoxShorthand(image.WrapDistanceTopPoints, image.WrapDistanceRightPoints, image.WrapDistanceBottomPoints, image.WrapDistanceLeftPoints)}";
            }

            AppendPicture(source, image, style);
        }

        void AppendCellFloats(TableCell cell)
        {
            foreach (var element in cell.Floats)
            {
                if (element is FloatingImageElement {WrapType: WrapType.None} anchored)
                {
                    var image = Softened(anchored);
                    if (PictureSource(image) is not { } source)
                    {
                        continue;
                    }

                    AppendPicture(source, image, $"position: absolute; left: {Length(image.HorizontalPositionPoints)}; top: {Length(image.VerticalPositionPoints)}; z-index: {(image.BehindText ? "-1" : "1")}");
                }
                else if (element is FloatingImageElement wrapped)
                {
                    AppendCellWrappedImage(wrapped, cell);
                }
                else if (element is FloatingShapeElement shape)
                {
                    WriteShape(shape, 0);
                }
                else if (element is FloatingTextBoxElement textBox)
                {
                    // The other half of the cell-float fix: a cell-anchored TEXT BOX fell off
                    // this dispatch with no output at all — brochures/06's quote text and
                    // attribution simply vanished from the export. Placed absolutely against
                    // the cell like the images and shapes above.
                    var turn = TextBoxTurn(textBox);
                    if (turn.Length > 0)
                    {
                        // It turns about its middle.
                        turn = textBox.Direction == TextBoxDirection.Horizontal
                            ? $"height: {Length(textBox.HeightPoints)}; {turn}"
                            : $"width: {Length(textBox.WidthPoints)}; {turn}";
                    }

                    var textBoxStyle = $"position: absolute; left: {Length(textBox.HorizontalPositionPoints)}; top: {Length(textBox.VerticalPositionPoints)}; {TextBoxLength(textBox)}; {turn}z-index: {(textBox.BehindText ? "-1" : "1")}";
                    builder.Append(TextBoxOpenTag(textBox, textBoxStyle)).Append('\n');
                    WriteElements(textBox.Content, 0);
                    builder.Append("</div>\n");
                }
                else if (element is FloatingWordArtElement wordArt)
                {
                    var wordArtStyle = $"position: absolute; left: {Length(wordArt.HorizontalPositionPoints)}; top: {Length(wordArt.VerticalPositionPoints)}; z-index: {(wordArt.BehindText ? "-1" : "1")}{Turn(wordArt)}";
                    AppendWordArtParagraph(wordArt, wordArtStyle);
                }
            }
        }

        void AppendInline(IReadOnlyList<Run> sourceRuns) =>
            AppendInline(sourceRuns, TextContext.Body);

        // The paragraphs' runs each anchor is written into, keyed by the list itself: that is what
        // survives the copies the writer makes of a paragraph (WithContextualSpacing). Names is
        // every anchor, for the heading ids to keep clear of; ByRuns loses each as it is written.
        sealed record LinkedAnchors(Dictionary<IReadOnlyList<Run>, List<string>> ByRuns, HashSet<string> Names);

        static LinkedAnchors? LinkedBookmarks(ParsedDocument? document)
        {
            if (document is not {Bookmarks.Count: > 0})
            {
                return null;
            }

            HeaderFooterContent?[] headersAndFooters =
            [
                document.Header, document.Footer, document.FirstPageHeader, document.FirstPageFooter,
                document.EvenPageHeader, document.EvenPageFooter
            ];
            var targets = new HashSet<string>(StringComparer.Ordinal);
            var linking = document.Elements
                .Concat(headersAndFooters.SelectMany(_ => _?.Elements ?? []));
            foreach (var paragraph in DocumentConverter.Flatten(linking))
            {
                foreach (var run in paragraph.Runs)
                {
                    if (run.HyperlinkUrl is ['#', _, ..] url)
                    {
                        targets.Add(url[1..]);
                    }
                }
            }

            LinkedAnchors? linked = null;
            foreach (var bookmark in document.Bookmarks)
            {
                if (bookmark.Paragraph is not { } paragraph ||
                    !targets.Contains(bookmark.Name))
                {
                    continue;
                }

                linked ??= new(new(ReferenceEqualityComparer.Instance), new(StringComparer.Ordinal));
                if (!linked.ByRuns.TryGetValue(paragraph.Runs, out var names))
                {
                    names = [];
                    linked.ByRuns[paragraph.Runs] = names;
                }

                names.Add(bookmark.Name);
                linked.Names.Add(bookmark.Name);
            }

            return linked;
        }

        // Takes the anchors of the paragraph whose runs these are, to be written at its first
        // inline content (WritePendingAnchors). Taken once: a paragraph written twice gets them the
        // first time.
        void TakeAnchors(IReadOnlyList<Run> runs)
        {
            if (linkedAnchors != null &&
                linkedAnchors.ByRuns.Remove(runs, out var names))
            {
                pendingAnchors ??= [];
                pendingAnchors.AddRange(names);
            }
        }

        void WritePendingAnchors()
        {
            if (pendingAnchors == null)
            {
                return;
            }

            foreach (var name in pendingAnchors)
            {
                builder.Append("<span id=\"").Append(EncodeAttribute(name)).Append("\"></span>");
            }

            pendingAnchors = null;
        }

        // Whether a heading's slug would take an id a bookmark's anchor has.
        bool IsAnchorName(string id) =>
            linkedAnchors?.Names.Contains(id) == true;

        void AppendInline(IReadOnlyList<Run> sourceRuns, TextContext context)
        {
            TakeAnchors(sourceRuns);
            WritePendingAnchors();
            var runs = DocumentExportHelpers.CoalesceRuns(sourceRuns, keepLanguages: true, keepFormControls: options.WriteFormControls, keepMath: options.WriteMathMl);
            var index = 0;
            Comment? open = null;
            while (index < runs.Count)
            {
                var run = runs[index];
                var comment = Commented(run);
                if (comment != open)
                {
                    CloseComment(open);
                    if (comment != null)
                    {
                        builder.Append("""<mark class="comment" style="background-color: #F8DCDD">""");
                    }

                    open = comment;
                }

                if (run.HyperlinkUrl is {Length: > 0} url)
                {
                    // The link's LOOK comes from the document's own runs — a Hyperlink-styled run
                    // resolved blue+underline at parse and its spans carry that; a plain-styled
                    // link (resumes/03's email, black and bare in Word) must not pick up the
                    // browser's default blue underline on top. A target that could run script
                    // (javascript:, data:) keeps its text and loses the link.
                    var linked = DocumentExportHelpers.IsSafeLink(url);
                    if (linked)
                    {
                        builder.Append($"""<a href="{EncodeAttribute(url)}" style="color: inherit; text-decoration: inherit">""");
                    }
                    else
                    {
                        DocumentExportHelpers.WarnUnsafeLink(options, url);
                    }

                    while (index < runs.Count &&
                           runs[index].HyperlinkUrl == url)
                    {
                        AppendRun(runs[index], context);
                        index++;
                    }

                    if (linked)
                    {
                        builder.Append("</a>");
                    }

                    continue;
                }

                AppendRun(run, context);
                index++;
            }

            CloseComment(open);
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

        // Ends a comment's highlight with a link to its text in the trailing comments section, as
        // Word's balloon follows its range. A range broken by other text links each piece.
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

            builder.Append($"""</mark><sup class="comment-ref"><a href="#comment-{comment.Number}">[{EncodeText(Label(comment))}]</a></sup>""");
        }

        static string Label(Comment comment) =>
            $"{comment.Initials}{comment.Number}";

        // Emits the trailing comments section: each comment whose range was written, as Word's balloon
        // reads ("Commented [R1]: …"), one paragraph of it per line. Nothing when none was.
        public void WriteCommentDefinitions()
        {
            if (commentsWritten.Count == 0)
            {
                return;
            }

            var written = commentsWritten.Select(_ => _.Id).ToHashSet(StringComparer.Ordinal);
            var repliesByParent = (comments ?? [])
                .Where(_ => _.ParentId != null)
                .GroupBy(_ => _.ParentId!, StringComparer.Ordinal)
                .ToDictionary(_ => _.Key, _ => _.ToList(), StringComparer.Ordinal);

            Indent(0).Append("<section class=\"comments\">\n");
            foreach (var comment in commentsWritten)
            {
                // A reply is written in its thread, under the comment it answers, when that one is.
                if (comment.ParentId is { } parentId && written.Contains(parentId))
                {
                    continue;
                }

                OpenComment(comment, "comment", 1);
                Indent(2)
                    .Append($"""<p><strong>Commented [{EncodeText(Label(comment))}]:</strong> {CommentBody(comment)}</p>""")
                    .Append('\n');
                AppendCommentByline(comment, 2);
                if (comment.ParentId == null &&
                    repliesByParent.TryGetValue(comment.Id, out var replies))
                {
                    foreach (var reply in replies)
                    {
                        OpenComment(reply, "comment-reply", 2);
                        var author = reply.Author is {Length: > 0} name ? EncodeText(name) : "Reply";
                        Indent(3)
                            .Append($"""<p><strong>{author}:</strong> {CommentBody(reply)}</p>""")
                            .Append('\n');
                        AppendCommentByline(reply, 3);
                        Indent(2).Append("</div>\n");
                    }
                }

                Indent(1).Append("</div>\n");
            }

            Indent(0).Append("</section>\n");
        }

        // A comment's block: its id where its range links to it, and who wrote it and when as data,
        // for a script or a stylesheet to use.
        void OpenComment(Comment comment, string cssClass, int depth)
        {
            var line = Indent(depth).Append("<div");
            if (comment.Number != null)
            {
                line.Append($" id=\"comment-{comment.Number}\"");
            }

            line.Append($" class=\"{cssClass}\"");
            if (comment.Author is {Length: > 0} author)
            {
                line.Append($" data-author=\"{EncodeAttribute(author)}\"");
            }

            if (comment.Initials is {Length: > 0} initials)
            {
                line.Append($" data-initials=\"{EncodeAttribute(initials)}\"");
            }

            if (comment.Date is { } date)
            {
                line.Append($" data-date=\"{CommentDate(date)}\"");
            }

            if (comment.Resolved)
            {
                line.Append(" data-resolved=\"true\"");
            }

            line.Append(">\n");
        }

        // Who wrote a comment and when, as Word's comments pane heads it; nothing when neither is known.
        void AppendCommentByline(Comment comment, int depth)
        {
            List<string> parts = [];
            if (comment.Author is {Length: > 0} author)
            {
                parts.Add(EncodeText(author));
            }

            if (comment.Date is { } date)
            {
                parts.Add($"""<time datetime="{CommentDate(date)}">{date.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)}</time>""");
            }

            if (comment.Resolved && comment.ParentId == null)
            {
                parts.Add("resolved");
            }

            if (parts.Count > 0)
            {
                Indent(depth).Append($"<p class=\"comment-byline\">{string.Join(", ", parts)}</p>\n");
            }
        }

        // Word writes a comment's time without an offset; it is written as it reads.
        static string CommentDate(DateTimeOffset date) =>
            date.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);

        static string CommentBody(Comment comment)
        {
            var paragraphs = comment.Paragraphs.Count > 0 ? comment.Paragraphs : [comment.Text];
            return string.Join("<br>", paragraphs.Select(EncodeText));
        }

        // A built-up fraction as a stack: the numerator over a bar over the denominator, centred on the
        // math axis, each level at the size it is set in.
        void AppendFraction(MathFraction fraction)
        {
            builder.Append("""<span class="fraction" style="display: inline-flex; flex-direction: column; vertical-align: middle; text-align: center; line-height: 1.1">""");
            AppendLevel(fraction.Numerator, fraction.HasBar ? "; border-bottom: 0.6pt solid currentColor" : "");
            AppendLevel(fraction.Denominator, "");
            builder.Append("</span>");

            void AppendLevel(IReadOnlyList<Run> level, string extra)
            {
                var size = level.Count > 0 ? level[0].Properties.FontSizePoints : 0;
                builder.Append($"<span style=\"font-size: {Length(size)}{extra}\">");
                foreach (var run in level)
                {
                    var text = EncodeText(run.Text);
                    if (run.Properties.Italic)
                    {
                        builder.Append("<em>").Append(text).Append("</em>");
                    }
                    else
                    {
                        builder.Append(text);
                    }
                }

                builder.Append("</span>");
            }
        }

        // A run, with text a tracked change inserted or deleted written as HtmlExportOptions.TrackedChanges
        // says: Word's printed markup, <ins>/<del>, or the text accepted or rejected.
        void AppendRun(Run run, TextContext context)
        {
            var revision = run.Properties.Revision;
            if (revision == TrackedRevision.None ||
                options.TrackedChanges == HtmlTrackedChanges.Printed)
            {
                AppendRunContent(run, context);
                return;
            }

            if (options.TrackedChanges == HtmlTrackedChanges.Accepted && revision == TrackedRevision.Deleted ||
                options.TrackedChanges == HtmlTrackedChanges.Rejected && revision == TrackedRevision.Inserted)
            {
                return;
            }

            var unmarked = run.WithProperties(run.Properties.WithoutRevisionMarkup());
            if (options.TrackedChanges != HtmlTrackedChanges.Markup)
            {
                AppendRunContent(unmarked, context);
                return;
            }

            var tag = revision == TrackedRevision.Inserted ? "ins" : "del";
            builder.Append('<').Append(tag).Append('>');
            AppendRunContent(unmarked, context);
            builder.Append("</").Append(tag).Append('>');
        }

        void AppendRunContent(Run run, TextContext context)
        {
            // An equation's runs are its linear text: the first writes its MathML, the rest nothing.
            if (options.WriteMathMl &&
                run.Math is { } equation)
            {
                if (!ReferenceEquals(equation, writtenEquation))
                {
                    // At the size of the equation's own runs and in Word's equation face: left to
                    // inherit, <math> took the body's size and the browser's own math face, and
                    // stood smaller than the text around it.
                    var mathStyle = $" style=\"font-family: 'Cambria Math', math; font-size: {Length(run.Properties.FontSizePoints)}\"";
                    builder.Append(equation.MathMl.Insert("<math".Length, mathStyle));
                    writtenEquation = equation;
                }

                return;
            }

            writtenEquation = null;

            // A form control's runs are its value: the first writes the control, the rest nothing.
            if (options.WriteFormControls &&
                run.FormControl is { } formControl &&
                CanWrite(formControl))
            {
                if (!ReferenceEquals(formControl, writtenFormControl))
                {
                    AppendFormControl(formControl);
                    writtenFormControl = formControl;
                }

                return;
            }

            writtenFormControl = null;
            if (run.InlineFraction is { } fraction)
            {
                AppendFraction(fraction);
                return;
            }

            if (run.InlineShapeGroup is { } shapeGroup)
            {
                AppendShapeGroup(shapeGroup, run.InlineImageWidthPoints, run.InlineImageHeightPoints, EdgeMargin(LineEdges(run)));
                return;
            }

            if (run.InlineChart is { } chart)
            {
                AppendInlineChart(chart, run.InlineImageWidthPoints, run.InlineImageHeightPoints, edges: LineEdges(run));
                return;
            }

            if (run.InlineImageData is { } imageData)
            {
                AppendLinePicture(Picture(run, imageData), LineEdges(run));
                return;
            }

            if (run.FootnoteReferenceId is { } footnoteId)
            {
                builder.Append(NoteMarker(run, footnoteId, endnote: false));
                return;
            }

            if (run.EndnoteReferenceId is { } endnoteId)
            {
                builder.Append(NoteMarker(run, endnoteId, endnote: true));
                return;
            }

            if (run.IsTab)
            {
                builder.Append(' ');
                return;
            }

            if (string.IsNullOrEmpty(run.Text))
            {
                return;
            }

            var properties = run.Properties;

            // A page-numbering field in a pageless export evaluates as a one-page document —
            // "Page 1 of 1" — rather than shipping whatever total the source cached ("Page 1 of
            // 3", or a header reading "Page 2 of 2"). The reflow really is one page. A PAGEREF keeps
            // Word's number: a contents entry reading "1" for every heading says nothing.
            var text = run.PageField is PageFieldKind.None or PageFieldKind.PageReference || pageFieldsPreEvaluated
                ? run.Text
                : options.PageFields switch
                {
                    HtmlPageFields.Cached => run.Text,
                    HtmlPageFields.Omitted => "",
                    _ => "1"
                };
            if (text.Length == 0)
            {
                return;
            }

            // w:w stretches or condenses the glyphs across. A transform does that, but CSS lays a
            // transformed box out at its unscaled width, and only an inline block takes one, which
            // a line cannot break inside: so each word is a block of its own, scaled, with the
            // width it gives back or takes (its measured width, less or more) as a margin, and the
            // spaces between are scaled by word-spacing.
            // A phonetic guide: the base text in <ruby>, the guide in its <rt>. Word marks neither (w:em).
            if (run.Ruby != null)
            {
                AppendRubyStart(run.Ruby.Alignment);
                properties = properties with
                {
                    EmphasisMark = EmphasisMark.None
                };
            }

            var size = properties.FontSizePoints > 0 ? properties.FontSizePoints : context.FontSizePoints;
            var scale = properties.CharacterScalePercent / 100;
            var scaled = Math.Abs(scale - 1) > 0.0001 &&
                         scale > 0 &&
                         ScaleMetrics(properties, context) != null;
            if (scaled)
            {
                var space = CanonicalTextMeasurer.MeasureWidthPoints(ScaleMetrics(properties, context)!, " ", size);
                builder.Append($"""<span style="word-spacing: {Length((scale - 1) * space)}">""");
            }

            var tags = AppendOpenTags(properties, context, text);

            // AllCaps is handled by CSS (text-transform: uppercase) on the wrapping span — see
            // InlineStyle — so the source text stays intact rather than being eagerly uppercased.
            var written = KeepSpaceRuns(SoftenNoBreakSpaces(text));
            if (tags.WordsUnderline != null ||
                scaled)
            {
                // w:u="words" underlines the words and not the spaces between them, which no
                // text-decoration says: each word takes its own <u>.
                foreach (var segment in Regex.Split(written, @"(\s+)"))
                {
                    if (segment.Length == 0)
                    {
                        continue;
                    }

                    if (char.IsWhiteSpace(segment[0]))
                    {
                        AppendEncodedWithBreaks(segment);
                        continue;
                    }

                    if (scaled)
                    {
                        var shown = properties.AllCaps ? segment.ToUpperInvariant() : segment;
                        var width = CanonicalTextMeasurer.MeasureWidthPoints(ScaleMetrics(properties, context)!, shown, size);
                        builder.Append($"""<span style="display: inline-block; transform: scaleX({Number(scale)}); transform-origin: 0 0; margin-right: {Length((scale - 1) * width)}">""");
                    }

                    if (tags.WordsUnderline is { } underline)
                    {
                        builder.Append(underline);
                        AppendEncodedWithBreaks(segment);
                        builder.Append("</u>");
                    }
                    else
                    {
                        AppendEncodedWithBreaks(segment);
                    }

                    if (scaled)
                    {
                        builder.Append("</span>");
                    }
                }
            }
            else
            {
                AppendEncodedWithBreaks(written);
            }

            AppendCloseTags(tags);
            if (scaled)
            {
                builder.Append("</span>");
            }

            if (run.Ruby is { } guide)
            {
                AppendRubyText(guide, context);
                builder.Append("</ruby>");
            }
        }

        // w:rubyAlign: space-around, which distributeSpace is, is what CSS has where nothing is said. It has
        // no word for a guide at the base's right end, nor for how far over the base one stands (w:hpsRaise).
        void AppendRubyStart(RubyAlignment alignment)
        {
            var style = alignment switch
            {
                RubyAlignment.Center => "ruby-align: center",
                RubyAlignment.DistributeLetter => "ruby-align: space-between",
                RubyAlignment.Left => "ruby-align: start",
                RubyAlignment.RightVertical => "ruby-position: inter-character",
                _ => null
            };
            builder.Append(style == null ? "<ruby>" : $"""<ruby style="{style}">""");
        }

        // The guide in its own look and size: a browser has an <rt> half as large as its base unless told.
        void AppendRubyText(RubyGuide guide, TextContext context)
        {
            var size = guide.Properties.FontSizePoints;
            var style = InlineStyle(
                guide.Properties,
                context with
                {
                    FontSizePoints = size
                },
                bodyFont);
            builder.Append($"""<rt style="font-size: {Length(size)}""");
            if (style != null)
            {
                builder.Append("; ").Append(style);
            }

            builder.Append("\">");
            AppendEncodedWithBreaks(guide.Text);
            builder.Append("</rt>");
        }

        // The face a scaled run is measured in, or null where none resolves.
        // A drop cap hung in the margin stands its own width left of the text: measured, as Word sets it,
        // from its runs' faces and sizes. Null when it is not one, or no face measures it.
        string? MarginDropCapStyle(ParagraphElement paragraph)
        {
            if (paragraph.Properties.DropCap != DropCapPosition.Margin)
            {
                return null;
            }

            var width = 0.0;
            foreach (var run in paragraph.Runs)
            {
                if (string.IsNullOrEmpty(run.Text))
                {
                    continue;
                }

                if (ScaleMetrics(run.Properties, TextContext.Body) is not { } metrics)
                {
                    return null;
                }

                width += CanonicalTextMeasurer.MeasureWidthPoints(metrics, run.Text, run.Properties.FontSizePoints);
            }

            if (width > 0)
            {
                return $"margin: 0 0 0 -{Length(width)}";
            }

            return null;
        }

        FontMetrics? ScaleMetrics(RunProperties properties, TextContext context)
        {
            var family = string.IsNullOrEmpty(properties.FontFamily) ? context.FontFamily ?? bodyFont : properties.FontFamily;
            if (string.IsNullOrEmpty(family))
            {
                return null;
            }

            try
            {
                return LineFonts.Resolve(family, properties.Bold || context.Bold, properties.Italic);
            }
            catch (InvalidOperationException)
            {
                return null;
            }
        }

        // Word draws every space of a run of them, where HTML collapses the run to one:
        // newsletters/06's letter-spaced masthead "S Y C A M O R E  N O T E S" parts its words with
        // two spaces and exported as "SYCAMORENOTES". Each space followed by another is written
        // no-break, so the run keeps its width and only its last space can wrap.
        static string KeepSpaceRuns(string text)
        {
            if (!text.Contains("  "))
            {
                return text;
            }

            var chars = text.ToCharArray();
            for (var i = 0; i < chars.Length - 1; i++)
            {
                if (chars[i] == ' ' &&
                    chars[i + 1] == ' ')
                {
                    chars[i] = ' ';
                }
            }

            return new(chars);
        }

        // A single no-break space BETWEEN words renders as an ordinary space — that is exactly what
        // Word draws, and what a browser draws in most faces. Kept as &#160; it is at the mercy of
        // the resolved font's own U+00A0 advance, and the fallback serif the render environment
        // substitutes for business-plans/05's Baskerville draws it visibly wider than a space
        // ("designed to  improve"). A no-break space that sits beside another space, or at a text
        // edge, keeps its entity — a plain space there could collapse or trim.
        static string SoftenNoBreakSpaces(string text)
        {
            if (!text.Contains('\u00A0'))
            {
                return text;
            }

            var chars = text.ToCharArray();
            for (var i = 1; i < chars.Length - 1; i++)
            {
                if (chars[i] != '\u00A0')
                {
                    continue;
                }

                if (chars[i - 1] is not (' ' or '\u00A0') &&
                    chars[i + 1] is not (' ' or '\u00A0'))
                {
                    chars[i] = ' ';
                }
            }

            return new(chars);
        }

        void AppendEncodedWithBreaks(string text)
        {
            if (!text.Contains('\n'))
            {
                builder.Append(EncodeText(text));
                return;
            }

            var segments = text.Split('\n');
            for (var index = 0; index < segments.Length; index++)
            {
                if (index > 0)
                {
                    builder.Append("<br />");
                }

                builder.Append(EncodeText(segments[index]));
            }
        }

        // WordsUnderline is the <u> a w:u="words" run opens round each of its words, which the run's
        // own tags leave out.
        readonly record struct RunTags(bool HasStyle, bool Strong, bool Em, bool U, bool S, bool Sup, bool Sub, string? WordsUnderline = null);

        // Opens the run's formatting tags directly into the output; the returned flags drive
        // AppendCloseTags (exact reverse order). Replaces a per-run pair of StringBuilders
        // that assembled the same fixed tag strings via Insert(0).
        RunTags AppendOpenTags(RunProperties properties, TextContext context, string text)
        {
            // A right-to-left run (w:rtl) says so, or a browser orders its characters as the
            // paragraph's direction has it. A run in another language than the document's says
            // which (w:lang, for the script its text is in), for screen readers, spelling and
            // hyphenation; Word stamps the document's own on most runs, which says nothing.
            var style = InlineStyle(properties, context, bodyFont);
            var language = source?.Metadata.Language is { } documentLanguage &&
                           properties.Languages?.For(text, properties.IsRightToLeft) is { } tag &&
                           !string.Equals(tag, documentLanguage, StringComparison.OrdinalIgnoreCase)
                ? tag
                : null;
            var span = style != null || properties.IsRightToLeft || language != null;
            if (span)
            {
                builder.Append("<span");
                if (language != null)
                {
                    builder.Append(" lang=\"").Append(EncodeAttribute(language)).Append('"');
                }

                if (properties.IsRightToLeft)
                {
                    builder.Append(" dir=\"rtl\"");
                }

                if (style != null)
                {
                    builder.Append(" style=\"").Append(style).Append('"');
                }

                builder.Append('>');
            }

            // A heading is bold by default — both the stylesheet's h1-h6 rule and every browser's
            // UA default — so a <strong> inside one is redundant and is skipped, mirroring the
            // Markdown exporter's heading bold suppression. A run that is explicitly non-bold in a
            // heading is still honoured: InlineStyle emits font-weight: normal for it.
            var strong = properties.Bold &&
                         !context.Bold &&
                         NamedWeight(properties, context, bodyFont) == null;
            if (strong)
            {
                builder.Append("<strong>");
            }

            var emphasis = properties.Italic && !context.Italic;
            if (emphasis)
            {
                builder.Append("<em>");
            }

            // w:u's style and w:u/@w:color ride on the <u> as text-decoration overrides; a plain
            // underline stays a bare tag.
            string? underline = null;
            if (properties.Underline)
            {
                var decorations = new List<string>();
                if (UnderlineDecorationStyle(properties.UnderlineStyle) is { } decorationStyle)
                {
                    decorations.Add($"text-decoration-style: {decorationStyle}");
                }

                if (properties.UnderlineStyle is UnderlineStyle.Thick or UnderlineStyle.DottedHeavy or UnderlineStyle.DashedHeavy or
                    UnderlineStyle.DashLongHeavy or UnderlineStyle.DashDotHeavy or UnderlineStyle.DashDotDotHeavy or UnderlineStyle.WavyHeavy)
                {
                    decorations.Add("text-decoration-thickness: 0.1em");
                }

                if (properties.UnderlineColorHex != null)
                {
                    decorations.Add($"text-decoration-color: {DocumentExportHelpers.NormalizeColor(properties.UnderlineColorHex)}");
                }

                underline = decorations.Count > 0 ? $"""<u style="{string.Join("; ", decorations)}">""" : "<u>";
            }

            var words = properties.UnderlineStyle == UnderlineStyle.Words ? underline : null;
            if (underline != null &&
                words == null)
            {
                builder.Append(underline);
            }

            // w:dstrike draws two strike rules, and alone when w:strike is on too.
            var strike = properties.Strikethrough || properties.DoubleStrikethrough;
            if (properties.DoubleStrikethrough)
            {
                builder.Append("""<s style="text-decoration-style: double">""");
            }
            else if (strike)
            {
                builder.Append("<s>");
            }

            var sup = properties.VerticalAlignment == VerticalRunAlignment.Superscript;
            var sub = properties.VerticalAlignment == VerticalRunAlignment.Subscript;
            if (sup)
            {
                builder.Append("<sup>");
            }
            else if (sub)
            {
                builder.Append("<sub>");
            }

            return new(span, strong, emphasis, underline != null && words == null, strike, sup, sub, words);
        }

        // The CSS line an underline style draws with: Word's dotted, dashed and wavy families as
        // CSS has them (dot-dash patterns as dashes), and null for a plain line.
        static string? UnderlineDecorationStyle(UnderlineStyle style) =>
            style switch
            {
                UnderlineStyle.Double => "double",
                UnderlineStyle.Dotted or UnderlineStyle.DottedHeavy => "dotted",
                UnderlineStyle.Dash or UnderlineStyle.DashedHeavy or UnderlineStyle.DashLong or UnderlineStyle.DashLongHeavy or
                    UnderlineStyle.DotDash or UnderlineStyle.DashDotHeavy or UnderlineStyle.DotDotDash or UnderlineStyle.DashDotDotHeavy => "dashed",
                UnderlineStyle.Wave or UnderlineStyle.WavyHeavy or UnderlineStyle.WavyDouble => "wavy",
                _ => null
            };

        void AppendCloseTags(RunTags tags)
        {
            if (tags.Sub)
            {
                builder.Append("</sub>");
            }
            else if (tags.Sup)
            {
                builder.Append("</sup>");
            }

            if (tags.S)
            {
                builder.Append("</s>");
            }

            if (tags.U)
            {
                builder.Append("</u>");
            }

            if (tags.Em)
            {
                builder.Append("</em>");
            }

            if (tags.Strong)
            {
                builder.Append("</strong>");
            }

            if (tags.HasStyle)
            {
                builder.Append("</span>");
            }
        }

        /// <summary>The weight a family names for itself ("… Light" is 300), or null.</summary>
        static int? NamedWeight(RunProperties properties, TextContext context, string? bodyFontFamily)
        {
            var family = NamedFamily(properties, context, bodyFontFamily);
            if (family == null)
            {
                return null;
            }

            return FontHelpers.InferWeightFromName(family);
        }

        /// <summary>The family a run is drawn in: its own, else its element's.</summary>
        static string? NamedFamily(RunProperties properties, TextContext context, string? bodyFontFamily)
        {
            if (string.IsNullOrEmpty(properties.FontFamily))
            {
                return context.FontFamily ?? bodyFontFamily;
            }

            return properties.FontFamily;
        }

        /// <summary>
        /// The weight a run inherits from its element: a heading's bold, else the weight the
        /// element's family names (the &lt;body&gt; carries its own, see Export), else normal.
        /// </summary>
        static int ElementWeight(TextContext context, string? bodyFontFamily)
        {
            if (context.Bold)
            {
                return FontHelpers.BoldWeight;
            }

            var family = context.FontFamily ?? bodyFontFamily;
            return (family == null ? null : FontHelpers.InferWeightFromName(family)) ?? 400;
        }

        static string? InlineStyle(RunProperties properties, TextContext context, string? bodyFontFamily)
        {
            // The element's own colour is what a run inherits — black unless a list item took its
            // marker's — so a run of that colour carries none, and a black run inside a coloured
            // item has to say so.
            var color = DocumentExportHelpers.NormalizeColor(properties.ColorHex) ?? "#000000";
            if (color == (context.Color ?? "#000000"))
            {
                color = null;
            }

            var background = DocumentExportHelpers.NormalizeColor(properties.BackgroundColorHex);

            // Only a run that deviates from the size its element already establishes needs an
            // inline size — 11pt from the body stylesheet in flow content, the heading's effective
            // size (stylesheet default or the lifted uniform run size) inside an <hN>.
            var hasFontSize = Math.Abs(properties.FontSizePoints - context.FontSizePoints) > 0.01 &&
                              properties.FontSizePoints > 0;

            // Headings are bold by default in the stylesheet; a non-bold run inside one (a "Prepared
            // for:" label styled Heading 2, say) must override back to normal weight to match Word.
            // A family that names its weight ("Avenir Next LT Pro Light") is drawn in that face
            // whether the run is bold or not, as the resolver picks it (FontHelpers.ResolveTargetWeight),
            // and bold only thickens that face's strokes. CSS bold would take the family's real Bold
            // instead — newsletters/10's bold Heading 3 in the theme's Light face drew heavy bold in
            // the export — so a bold run is written one weight step up: the face nearest a Light
            // face thickened is the Regular.
            var namedWeight = NamedWeight(properties, context, bodyFontFamily);
            var weight = namedWeight is { } named
                ? properties.Bold ? Math.Min(named + 100, 1000) : named
                : properties.Bold
                    ? FontHelpers.BoldWeight
                    : 400;
            var strong = properties.Bold &&
                         !context.Bold &&
                         namedWeight == null;
            var overrideWeight = !strong &&
                                 weight != ElementWeight(context, bodyFontFamily);

            // An item whose marker is slanted slants its text with it
            var upright = context.Italic && !properties.Italic;

            // Only a run whose font differs from the one its element sets — the document's <body>
            // font, or a list item's marker face — needs an inline family; the common case (run
            // matches the body font) inherits and stays clean.
            var fontFamily = properties.FontFamily;
            var hasFont = !string.IsNullOrEmpty(fontFamily) &&
                          !string.Equals(fontFamily, context.FontFamily ?? bodyFontFamily, StringComparison.OrdinalIgnoreCase);

            // That step up does not reach a browser that has the named face as a family of its own,
            // as Office installs Calibri Light: the family has that one face, so any weight short of
            // the 600 a browser emboldens at draws the face as it is, and a bold run came out light
            // (a form's bold Calibri Light table titles, 23916). So a bold run in a face lighter than
            // Medium is written in the family it is a weight of, whose face at that weight is the one
            // the step up means.
            if (properties.Bold &&
                namedWeight is { } lighter &&
                lighter + 100 < 600 &&
                NamedFamily(properties, context, bodyFontFamily) is { } drawnFamily &&
                FamilyOfWeight(drawnFamily) is { } weightOf)
            {
                fontFamily = weightOf;
                hasFont = true;
            }

            // Expanded / condensed tracking (w:spacing on the run) — template heading and body
            // styles lean on it heavily, and without it text wraps at a different measure than
            // Word. Zero is the default and stays clean.
            var hasLetterSpacing = Math.Abs(properties.CharacterSpacingPoints) > 0.01;

            var hasShift = Math.Abs(properties.BaselineShiftPoints) > 0.01;
            var border = properties.Border is {IsVisible: true} edge ? edge : null;

            // Word kerns a run only where w:kern asks, at that size and above; the stylesheet turns
            // the browser's own kerning off to match (CanonicalParagraphMeasurer.KerningEnabled).
            var kerns = CanonicalParagraphMeasurer.KerningEnabled(properties);
            var features = GlyphFeatures.Of(properties).ToCss();
            if (color == null &&
                background == null &&
                properties is {SmallCaps: false, AllCaps: false, OutlineOnly: false, Shadow: null, Outline: null, Glow: null, Gradient: null} &&
                !hasFontSize &&
                !overrideWeight &&
                !upright &&
                !hasFont &&
                !hasLetterSpacing &&
                !hasShift &&
                border == null &&
                !kerns &&
                features.Length == 0 &&
                properties.EmphasisMark == EmphasisMark.None &&
                !TextRelief.Applies(properties))
            {
                return null;
            }

            var style = new StringBuilder();
            if (kerns)
            {
                style.Append("font-kerning: normal; ");
            }

            if (overrideWeight)
            {
                style.Append($"font-weight: {CssWeight(weight)}; ");
            }

            if (upright)
            {
                style.Append("font-style: normal; ");
            }

            if (hasFont)
            {
                // Append a generic fallback (as the body font does) so a run whose specific font
                // isn't installed degrades to its kind of face (GenericFamily) rather than the
                // browser's default serif.
                style.Append($"font-family: {CssFontStack(fontFamily)}; ");
            }

            if (color != null)
            {
                style.Append($"color: {color}; ");
            }

            if (background != null)
            {
                style.Append($"background-color: {background}; ");
            }

            if (properties.Gradient is { } gradient)
            {
                style.Append(TextFillCss.Declarations(gradient, background != null));
            }

            if (hasFontSize)
            {
                style.Append($"font-size: {Length(properties.FontSizePoints)}; ");
            }

            if (hasLetterSpacing)
            {
                style.Append($"letter-spacing: {Length(properties.CharacterSpacingPoints)}; ");
            }

            // Emboss and imprint as TextRelief draws them, seen from the text: a black copy one
            // 1.2pt step up and left of it (emboss) or down and right (imprint), and a grey copy one
            // step the other way. The first shadow is drawn on top, as the black copy is.
            var shadows = new List<string>();
            if (TextRelief.Applies(properties))
            {
                var step = properties.Emboss ? -1.2 : 1.2;
                shadows.Add($"{Length(step)} {Length(step)} 0 #000000");
                shadows.Add($"{Length(-step)} {Length(-step)} 0 #999999");
            }
            else if (TextEffectGeometry.DrawnShadow(properties) is { } shadow &&
                     DocumentExportHelpers.NormalizeColor(shadow.ColorHex) is { } shadowColor)
            {
                // w14:shadow as the painters draw it (TextEffectGeometry): offset along its direction,
                // blurred by its radius.
                var (offsetX, offsetY) = TextEffectGeometry.ShadowOffset(shadow, properties.FontSizePoints);
                shadows.Add($"{Length(offsetX)} {Length(offsetY)} {Length(shadow.BlurPoints)} {Translucent(shadowColor, shadow.AlphaPercent)}");
            }

            // w14:glow: a halo of its radius all round the glyphs, drawn under any shadow.
            if (properties.Glow is { } glow &&
                DocumentExportHelpers.NormalizeColor(glow.ColorHex) is { } glowColor)
            {
                shadows.Add($"0 0 {Length(glow.RadiusPoints)} {Translucent(glowColor, glow.AlphaPercent)}");
            }

            if (shadows.Count > 0)
            {
                // A text shadow is drawn over the background a gradient's letters are cut from; a filter's is
                // drawn under both
                style.Append(properties.Gradient == null
                    ? $"text-shadow: {string.Join(", ", shadows)}; "
                    : $"filter: {string.Join(' ', shadows.Select(_ => $"drop-shadow({_})"))}; ");
            }

            // w14:textOutline: a stroke centred on the glyph outlines.
            if (properties.Outline is { } textOutline &&
                DocumentExportHelpers.NormalizeColor(textOutline.ColorHex) is { } outlineColor)
            {
                style.Append($"-webkit-text-stroke: {Length(textOutline.WidthPoints)} {outlineColor}; paint-order: stroke fill; ");
            }
            else if (properties.OutlineOnly)
            {
                // w:outline: the glyphs' outlines in the text's colour, and nothing inside them.
                style.Append($"-webkit-text-stroke: {Length(TextEffectGeometry.HollowStrokePoints)} currentColor; -webkit-text-fill-color: transparent; ");
            }

            // w:position raises or lowers the text without moving the line, as a relative
            // offset does.
            if (hasShift)
            {
                style.Append($"position: relative; top: {Length(-properties.BaselineShiftPoints)}; ");
            }

            // w:bdr: a box round the run, w:space clear of its text.
            if (border != null)
            {
                style.Append($"border: {BorderCss(border)}; ");
                if (border.SpacePoints > 0.01)
                {
                    style.Append($"padding: 0 {Length(border.SpacePoints)}; ");
                }
            }

            if (properties.SmallCaps)
            {
                style.Append("font-variant: small-caps; ");
            }

            if (properties.AllCaps)
            {
                style.Append("text-transform: uppercase; ");
            }

            if (features.Length > 0)
            {
                style.Append($"font-feature-settings: {features}; ");
            }

            // CSS marks a letter as w:em does, by shapes of the browser's own (EmphasisMarks)
            style.Append(
                properties.EmphasisMark switch
                {
                    EmphasisMark.Dot => "text-emphasis: filled dot; text-emphasis-position: over right; ",
                    EmphasisMark.Comma => "text-emphasis: filled sesame; text-emphasis-position: over right; ",
                    EmphasisMark.Circle => "text-emphasis: open circle; text-emphasis-position: over right; ",
                    EmphasisMark.UnderDot => "text-emphasis: filled dot; text-emphasis-position: under right; ",
                    _ => ""
                });

            return style.TrimmedToString();
        }

        // Maps embedded image bytes to an <img>/<image> source: a caller-supplied handler result, a
        // base64 data URI, or null when neither is available (the image is then dropped).
        // `crop` matters only to a metafile, drawn as SVG at the size of the WHOLE picture: a cropped
        // <img> is the whole picture inside a box the frame's size (AppendImageTag), and an SVG the
        // frame's size squeezed into it showed letters/10's signature as one stray glyph.
        string? ResolveImageSource(byte[] data, string? contentType, double widthPoints, double heightPoints, ImageCrop? crop = null, ImageRecolor? recolor = null)
        {
            if (recolor is {NeedsPixels: true} &&
                data.Length <= options.MaxImageBytes &&
                Recolored(data, recolor) is { } recolored)
            {
                data = recolored;
                contentType = "image/png";
            }

            if (data.Length > options.MaxImageBytes)
            {
                LimitExceeded($"An image of {data.Length} bytes was left out (HtmlExportOptions.MaxImageBytes is {options.MaxImageBytes}).");
                return null;
            }

            // Base64 writes four characters for every three bytes.
            if (options.ImageHandler == null &&
                options.EmbedImagesAsBase64 &&
                (OutputExceeded() || Written + data.Length / 3L * 4 > options.MaxOutputCharacters))
            {
                LimitExceeded("An image was left out: embedding it would pass HtmlExportOptions.MaxOutputCharacters.");
                return null;
            }

            if (handledImages != null)
            {
                return handledImages.Source(data, contentType, widthPoints, heightPoints);
            }

            if (options.EmbedImagesAsBase64)
            {
                // No browser draws a metafile, so one is embedded as the SVG of what it draws.
                var (_, _, fullWidth, fullHeight) = crop is {IsCropped: true} ? crop.Expand(0, 0, widthPoints, heightPoints) : (0, 0, widthPoints, heightPoints);

                // A picture repeated (a logo in every row, one image part cited many times) is the
                // same byte array each time; it is encoded once. A metafile is drawn at its size, so
                // the size is part of what it encodes to, as is a recolour no filter gives.
                var metafile = MetafileDrawing.IsMetafile(contentType);
                var inPixels = metafile && recolor is {NeedsPixels: true} ? recolor : null;
                var key = (contentType, metafile ? fullWidth : 0, metafile ? fullHeight : 0, inPixels);
                if (!encodedImages.TryGetValue(data, out var encodings))
                {
                    encodedImages[data] = encodings = [];
                }

                if (!encodings.TryGetValue(key, out var encoded))
                {
                    encodings[key] = encoded = EncodeImage(data, contentType, fullWidth, fullHeight, inPixels);
                }

                return encoded;
            }

            if (!imagesLeftOutReported)
            {
                imagesLeftOutReported = true;
                options.OnWarning?.Invoke(new(WarningKind.UnsupportedElement, "Images were left out: EmbedImagesAsBase64 is off and no ImageHandler is set."));
            }

            return null;
        }

        /// <summary>
        /// A shape with soft edges or a blur, drawn (<see cref="SoftPictures"/>) as the pages draw it, with its line,
        /// or null for one with neither, one no raster backend decodes, or with none deployed to draw it: it is then
        /// written as it is stored.
        /// </summary>
        PlacedImage? Soft(FloatingShapeElement shape, double widthPoints, double heightPoints) =>
            shape.Softening == null ||
            shape.ImageData?.Length > options.MaxImageBytes
                ? null
                : Soft(new(0, 0, (float) widthPoints, (float) heightPoints, null, Softening: shape.Softening, Shape: shape));

        PlacedImage? Soft(PlacedImage sharp)
        {
            softPictures ??= new(ImageEffectsFactory.TryGet(), SoftPictures.EmbeddedDpi);
            var soft = softPictures.Soften(sharp);
            return ReferenceEquals(soft, sharp) ? null : soft;
        }

        SoftPictures? softPictures;

        /// <summary>A picture with soft edges or a blur as a picture of itself drawn the same way, or as it is.</summary>
        FloatingImageElement Softened(FloatingImageElement image)
        {
            if (image.Softening == null ||
                image.ImageData.Length > options.MaxImageBytes)
            {
                return image;
            }

            var soft = Soft(new PlacedImage(
                0,
                0,
                (float) image.WidthPoints,
                (float) image.HeightPoints,
                image.ContentType == SvgDrawing.ContentType ? image.RasterFallbackData : image.ImageData,
                ClipToEllipse: image.ClipToEllipse,
                ClipSubpaths: image.ClipSubpaths,
                Crop: image.Crop,
                Recolor: image.Recolor,
                Opacity: image.Opacity,
                Outline: image.Outline,
                Vector: SvgDrawing.For(image.ImageData, image.ContentType),
                Softening: image.Softening)
            {
                ClipLayers = image.ClipLayers
            });
            return soft is {Data: { } drawn} ? image.Drawn(drawn, -soft.X, -soft.Y) : image;
        }

        // The room round a picture in a line: its edges, less what a blur puts outside it, which takes none of the line.
        static string LineMargin(FloatingImageElement image, FloatingImageElement softened, ImageEffectExtent? edges = null) =>
            EdgeMargin(edges, (image.WidthPoints - softened.WidthPoints) / 2, (image.HeightPoints - softened.HeightPoints) / 2);

        // The room the line keeps round a drawing in it, past its own size: the edges its effects are given, and
        // what a quarter turn makes of its box. A group a document of an old mode draws further in moves by as
        // much and takes no more of the line (InlineShapeGroup.DrawOffsetXPoints).
        static ImageEffectExtent? LineEdges(Run run)
        {
            var edges = run.InlineImageEffectExtent;
            if (run.InlineShapeGroup is not { } group)
            {
                return edges;
            }

            var (across, down) = (group.DrawOffsetXPoints, group.DrawOffsetYPoints);
            edges ??= new(0, 0, 0, 0);
            return new(edges.Left + across, edges.Top + down, edges.Right - across, edges.Bottom - down);
        }

        static string EdgeMargin(ImageEffectExtent? edges, double besides = 0, double above = 0)
        {
            var (left, top, right, bottom) = edges ?? new(0, 0, 0, 0);
            (left, top, right, bottom) = (left + besides, top + above, right + besides, bottom + above);
            return Math.Max(Math.Max(Math.Abs(left), Math.Abs(top)), Math.Max(Math.Abs(right), Math.Abs(bottom))) < 0.05
                ? ""
                : $"margin: {BoxShorthand(top, right, bottom, left)}";
        }

        /// <summary>
        /// The picture with its recolour in its pixels, for one no filter states: one colour made
        /// transparent, or black and white (<see cref="ImageRecolor.NeedsPixels"/>). Null where the
        /// picture cannot be decoded, or no raster backend is deployed to do it, and it is then written as
        /// it is stored.
        /// </summary>
        byte[]? Recolored(byte[] data, ImageRecolor recolor)
        {
            if (!recoloredImages.TryGetValue((data, recolor), out var recolored))
            {
                recoloredImages[(data, recolor)] = recolored = ImageEffectsFactory.TryGet()?.Bake(data, recolor, 1);
            }

            return recolored;
        }

        // By the picture's own array and by what is done to it, so one repeated is recoloured once.
        Dictionary<(byte[] Data, ImageRecolor Recolor), byte[]?> recoloredImages = [];

        // Each image's data URIs, by the array the parser read it into.
        Dictionary<byte[], Dictionary<(string? ContentType, double Width, double Height, ImageRecolor? Recolor), string>> encodedImages = new(ReferenceEqualityComparer.Instance);

        static string EncodeImage(byte[] data, string? contentType, double fullWidth, double fullHeight, ImageRecolor? recolor)
        {
            if (MetafileDrawing.For(data, contentType) is { } drawing &&
                MetafileSvg.Write(recolor == null ? drawing : drawing.Recolored(recolor) ?? drawing, fullWidth, fullHeight) is { } svg)
            {
                return $"data:image/svg+xml;base64,{Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))}";
            }

            if (contentType == SvgDrawing.ContentType &&
                SvgStretch.Apply(data) is { } stretched)
            {
                return $"data:image/svg+xml;base64,{Convert.ToBase64String(stretched)}";
            }

            var mime = string.IsNullOrEmpty(contentType) ? "image/png" : contentType;
            return $"data:{mime};base64,{Convert.ToBase64String(data)}";
        }

        /// <summary>The opening div of a text box, carrying its chrome — fill, frame and
        /// insets — plus an optional positioning prefix. The chrome is what makes a
        /// quote box or panel read as one.</summary>
        static string TextBoxOpenTag(FloatingTextBoxElement textBox, string? positionStyle)
        {
            var style = new StringBuilder();
            if (positionStyle != null)
            {
                style.Append(positionStyle).Append("; ");
            }

            var bare = style.Length;
            var border = AppendTextBoxLook(style, textBox);
            var chrome = style.Length > bare;

            // The insets hold the half of the line inside the box, where CSS draws its border whole: within the
            // box of a positioned one, and about the text of one in the flow, which takes the size of its text.
            if (positionStyle != null)
            {
                style.Append(TextBoxPadding(textBox, border));
            }
            else if (chrome)
            {
                style.Append($"padding: {Padding(textBox.Insets, border / 2)}; ");
            }

            if (textBox.NoWrap && positionStyle == null)
            {
                style.Append("white-space: nowrap; ");
            }

            if (style.Length == 0)
            {
                return "<div>";
            }

            style.Length -= 2;
            return $"""<div style="{style}">""";
        }

        /// <summary>One WordArt text as a styled paragraph — family, size, weight and fill colour
        /// kept (they exported as plain small black body text); the warp itself has no
        /// reflowable-HTML form and is deliberately not attempted.</summary>
        void AppendWordArtParagraph(IWordArtVisual wordArt, string? extraStyle)
        {
            if (wordArt.Transform != WordArtTransform.None &&
                AppendWordArtSvg(wordArt, extraStyle))
            {
                return;
            }

            var style = new StringBuilder();
            style.Append($"font-family: {CssString(wordArt.FontFamily)}, {GenericFamily(wordArt.FontFamily)}; font-size: {Number(wordArt.FontSizePoints)}pt; margin: 0; ");
            if (wordArt.Bold)
            {
                style.Append("font-weight: bold; ");
            }

            if (wordArt.Italic)
            {
                style.Append("font-style: italic; ");
            }

            if (DocumentExportHelpers.NormalizeColor(wordArt.FillColorHex) is { } fill)
            {
                style.Append($"color: {fill}; ");
            }

            if (extraStyle != null)
            {
                style.Append(extraStyle).Append("; ");
            }

            style.Length -= 2;
            builder.Append($"""<p style="{style}">{EncodeText(wordArt.Text)}</p>""").Append('\n');
        }

        // A warped WordArt as an SVG the size of its box. An arch or a circle places each glyph on its
        // ellipse as the painters do (WordArtArch.Place, the glyph advances read off the face); an
        // envelope warp bends the line's outline onto its envelope as the painters do (EnvelopePath),
        // and a face with no TrueType outlines has its text set straight across the box's text rect,
        // stretched to the rect's width and sized to its height.
        // The ink height the arch's scale is taken from is a capital's, 0.72 of the em, where the
        // painters measure the text's own ink. False when the face cannot be found or the box is
        // empty, and the text is then written flat as before.
        bool AppendWordArtSvg(IWordArtVisual wordArt, string? extraStyle)
        {
            var insets = wordArt.Insets;
            var textLeft = (float) insets.Left;
            var textTop = (float) insets.Top;
            var textWidth = (float) (wordArt.WidthPoints - insets.Left - insets.Right);
            var textHeight = (float) (wordArt.HeightPoints - insets.Top - insets.Bottom);
            FontMetrics? metrics;
            try
            {
                metrics = LineFonts.Resolve(wordArt.FontFamily, wordArt.Bold, wordArt.Italic);
            }
            catch (InvalidOperationException)
            {
                metrics = null;
            }

            if (textWidth <= 0 ||
                textHeight <= 0 ||
                metrics is not {UnitsPerEm: > 0} ||
                string.IsNullOrWhiteSpace(wordArt.Text))
            {
                return false;
            }

            const float capitalHeight = 0.72f;
            var fill = DocumentExportHelpers.NormalizeColor(wordArt.FillColorHex) ?? "#000000";
            var font = new StringBuilder();
            font.Append($"font-family=\"{EncodeAttribute(wordArt.FontFamily)}\" fill=\"{fill}\"");
            if (wordArt.Bold)
            {
                font.Append(" font-weight=\"bold\"");
            }

            if (wordArt.Italic)
            {
                font.Append(" font-style=\"italic\"");
            }

            if (DocumentExportHelpers.NormalizeColor(wordArt.OutlineColorHex) is { } outline &&
                wordArt.OutlineWidthPoints > 0)
            {
                font.Append($" stroke=\"{outline}\" stroke-width=\"{Number(wordArt.OutlineWidthPoints)}\"{wordArt.OutlineJoin.SvgAttributes}");
            }

            var style = extraStyle == null ? "display: block" : $"display: block; {extraStyle}";
            builder.Append($"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {Number(wordArt.WidthPoints)} {Number(wordArt.HeightPoints)}\" width=\"{Length(wordArt.WidthPoints)}\" height=\"{Length(wordArt.HeightPoints)}\" style=\"{style}\" overflow=\"visible\" role=\"img\" aria-label=\"{EncodeAttribute(wordArt.Text)}\">");
            if (WordArtArch.Covers(wordArt.Transform))
            {
                var inkHeight = (float) wordArt.FontSizePoints * capitalHeight;
                var scale = WordArtArch.Scale(WordArtArch.ScaleSide(wordArt.Transform, textWidth, textHeight), inkHeight);
                var size = (float) wordArt.FontSizePoints * scale;
                var glyphs = WordArtArch.Glyphs(wordArt.Text);
                // A face with no bold of its own is emboldened a pixel of Word's grid wider a glyph,
                // as the painters' arches are; the browser thickens the strokes itself.
                var widening = BoldSimulation.For(wordArt.Bold, metrics) == SyntheticBold.None ? 0 : (float) BoldSimulation.AdvancePoints;
                var advances = glyphs.Select(_ => (float) _.EnumerateRunes().Sum(rune => metrics.AdvanceUnits(rune.Value)) / metrics.UnitsPerEm * size + widening).ToList();
                var placements = WordArtArch.Place(
                    advances, textLeft, textTop, textWidth, textHeight, scale, WordArtArch.BaselineDepthEm(metrics) * size,
                    wordArt.TextAlignment, wordArt.Transform);
                for (var index = 0; index < glyphs.Count; index++)
                {
                    var (x, y, angle) = placements[index];
                    builder.Append($"<text x=\"{Number(x)}\" y=\"{Number(y)}\" font-size=\"{Number(size)}\" {font} transform=\"rotate({Number(angle)} {Number(x)} {Number(y)})\">{EncodeText(glyphs[index])}</text>");
                }
            }
            else if (WordArtEnvelope.Covers(wordArt.Transform) &&
                     EnvelopePath(wordArt, textLeft, textTop, textWidth, textHeight) is { } path)
            {
                builder.Append($"<path d=\"{path}\" {font} />");
            }
            else
            {
                // The face's whole height fits the rect, ascenders and descenders both: sized on a
                // capital the envelope words stood half again too tall and ran up into the box above.
                var ascent = metrics.WinAscent > 0 ? (float) metrics.WinAscent / metrics.UnitsPerEm : 0.8f;
                var descent = metrics.WinDescent > 0 ? (float) metrics.WinDescent / metrics.UnitsPerEm : 0.2f;
                var size = textHeight / (ascent + descent);
                builder.Append($"<text x=\"{Number(textLeft)}\" y=\"{Number(textTop + ascent * size)}\" font-size=\"{Number(size)}\" textLength=\"{Number(textWidth)}\" lengthAdjust=\"spacingAndGlyphs\" {font}>{EncodeText(wordArt.Text.Trim())}</text>");
            }

            builder.Append("</svg>\n");
            return true;
        }

        // The faces' glyph outlines, for the envelope warps. Built on first use.
        FontResolver<GlyphOutlines>? outlineFonts;

        // An envelope WordArt's text bent as the painters bend it: the line's outline, read off the
        // face, mapped onto the envelope in the text rect (WordArtEnvelope.Warp), as one path. Null
        // when the face has no TrueType outlines or the text no ink, and the text is then stretched
        // across the rect unbent.
        string? EnvelopePath(IWordArtVisual wordArt, float left, float top, float width, float height)
        {
            outlineFonts ??= LayoutFonts.CreateOutlineResolver(options.FontDirectory, options.FontFallback);
            GlyphOutlines outlines;
            try
            {
                outlines = outlineFonts.Resolve(wordArt.FontFamily, wordArt.Bold, wordArt.Italic);
            }
            catch (InvalidOperationException)
            {
                return null;
            }

            // The size only sets how finely the curves are cut against the box: the warp maps the
            // ink, whatever its size, onto the rect.
            var warped = WordArtEnvelope.Warp(outlines.TextContours(wordArt.Text, (float) wordArt.FontSizePoints), wordArt.Transform, wordArt.WarpAdjust, left, top, width, height);
            if (warped.Count == 0)
            {
                return null;
            }

            var path = new StringBuilder();
            foreach (var contour in warped)
            {
                path.Append('M');
                for (var index = 0; index < contour.Count; index++)
                {
                    if (index > 0)
                    {
                        path.Append('L');
                    }

                    path.Append(Number(contour[index].X)).Append(' ').Append(Number(contour[index].Y));
                }

                path.Append('Z');
            }

            return path.ToString();
        }

        void WriteInlineWordArt(WordArtElement wordArt, int depth)
        {
            Indent(depth);
            AppendWordArtParagraph(wordArt, null);
        }

        void WriteFloatingWordArt(FloatingWordArtElement wordArt, int depth)
        {
            // Same zero-height relative wrapper as WriteShape: the display text places at its
            // anchor offsets without consuming flow height.
            Indent(depth).Append("""<div style="position: relative">""").Append('\n');
            Indent(depth + 1);
            AppendWordArtParagraph(
                wordArt,
                $"position: absolute; left: {Length(wordArt.HorizontalPositionPoints)}; top: {Length(wordArt.VerticalPositionPoints)}; z-index: {(wordArt.BehindText ? "-1" : "1")}{Turn(wordArt)}");
            Indent(depth).Append("</div>\n");
        }

        // A VML WordArt's rotation (Word's watermark: 315deg), as CSS on its box: the box turns about its
        // centre, as Word turns the shape. Its fill opacity is in the fill colour (AARRGGBB, written as
        // rgba()), so it fades the fill and not the outline.
        static string Turn(FloatingWordArtElement wordArt)
        {
            if (wordArt.RotationDegrees % 360 == 0)
            {
                return "";
            }

            return $"; transform: rotate({Number(wordArt.RotationDegrees)}deg)";
        }

        // A background shape (w:drawing anchored behindDoc) becomes an absolutely-positioned inline
        // <svg> in the body's content-area coordinate space, drawn behind text via a negative
        // z-index. The vector data — solid/gradient/pattern/image fill, stroke, preset rect/ellipse or a
        // flattened custom polygon, plus rotation/flip — all map straight onto SVG primitives.
        /// <summary>Whether the body carries the page backdrop's colour (see Export), so the rectangles are left out.</summary>
        public bool BackdropOnBody { get; init; }

        /// <summary>
        /// A solid rectangle, unrotated and behind the text, that covers the whole page: what a
        /// template draws for a page colour without w:background.
        /// </summary>
        internal static bool IsPageBackdrop(FloatingShapeElement shape, PageSettings page)
        {
            if (shape is not {BehindText: true, Preset: PresetShape.Rect, Subpaths: null, Gradient: null, Pattern: null, ImageData: null, RotationDegrees: 0, FillAlpha: 1} ||
                DocumentExportHelpers.NormalizeColor(shape.FillColorHex) == null)
            {
                return false;
            }

            var (left, top, width, height) = ShapeBox(shape, page);
            return left <= 0.5 &&
                   top <= 0.5 &&
                   left + width >= page.WidthPoints - 0.5 &&
                   top + height >= page.HeightPoints - 0.5;
        }

        void WriteShape(FloatingShapeElement shape, int depth)
        {
            if (BackdropOnBody &&
                IsPageBackdrop(shape, pageSettings))
            {
                return;
            }

            var (pageLeft, pageTop, width, height) = ShapeBox(shape, pageSettings);
            var (left, top) = FloatOrigin(pageLeft, pageTop, shape.VerticalAnchor);
            var wrapper = FloatWrapper(shape, ref top);
            if (width <= 0.01 || height <= 0.01)
            {
                WriteLineShape(shape, depth, wrapper, left, top, width, height);
                return;
            }

            // overflow: visible because nothing in DrawingML clips a shape to its own box: an
            // outline is stroked centred on the geometry, so half of it lies outside, and a rotated
            // shape turns about its centre out of the box it was declared in. Clipped to the
            // viewport, agendas-minutes/08's 15pt ring lost its outer half and read as a rounded
            // square, and business-plans/08's accent rule (a 374pt bar turned a quarter) kept only
            // the 2pt of it that crossed its unrotated box.
            Indent(depth).Append(wrapper);
            builder.Append($"""<svg style="position: absolute; left: {Length(left)}; top: {Length(top)}; width: {Length(width)}; height: {Length(height)}; z-index: {(shape.BehindText ? "-1" : "1")}; overflow: visible{ShadowStyle(shape)}" viewBox="0 0 {Number(width)} {Number(height)}" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg">""");
            AppendShapeFigure(shape, pageLeft, pageTop, width, height);
            builder.Append("</svg></div>\n");
        }

        // A shape's shadow as a style to append, or nothing.
        static string ShadowStyle(FloatingShapeElement shape, double ground = 0) =>
            shape.Shadow is { } shadow
                ? $"; filter: {DropShadow(shadow, shadow.Thrown(shape.RotationDegrees, shape.FlipHorizontal, shape.FlipVertical, ground))}"
                : "";

        // The shadow of all that is drawn in the element it is a filter of. CSS has none that grows, so one that
        // does keeps the drawing's size, and it gives a blur by its bell curve's deviation.
        static string DropShadow(DrawingShadow shadow, (double X, double Y) thrown)
        {
            var alpha = shadow.Alpha < 0.999 ? ((int) Math.Round(shadow.Alpha * 255)).ToString("x2", CultureInfo.InvariantCulture) : "";
            var blur = shadow.BlurPoints > 0 ? $" {Length(ImageSoftening.Deviation(shadow.BlurPoints))}" : "";
            return $"drop-shadow({Length(thrown.X)} {Length(thrown.Y)}{blur} {DocumentExportHelpers.NormalizeColor(shadow.ColorHex)}{alpha})";
        }

        // What a shape draws in an <svg> of its box: its picture and outline, or each of its parts. One of a chart whose
        // picture is left out, as the document's are, is drawn in the colour it has besides: a 3-D bubble's.
        void AppendShapeFigure(FloatingShapeElement shape, double pageLeft, double pageTop, double width, double height, bool ofChart = false)
        {
            var shapeId = shapeIndex++;
            if (Soft(shape, width, height) is {Data: { } softData} soft &&
                ResolveImageSource(softData, "image/png", soft.Width, soft.Height) is { } softSource)
            {
                builder.Append($"""<image href="{EncodeAttribute(softSource)}" x="{Number(soft.X)}" y="{Number(soft.Y)}" width="{Number(soft.Width)}" height="{Number(soft.Height)}" preserveAspectRatio="none" />""");
                return;
            }

            if (shape.ImageData is {Length: > 0} imageData)
            {
                // A picture fill wins over a fill colour the shape also resolved (a style's
                // fillRef under an explicit a:blipFill), as it does in the layout engine: tested
                // the other way round, newsletters/08's cover photo, newsletters/13's arch and
                // newsletters/14's portrait each drew as a block of that colour.
                if (ResolveImageSource(imageData, shape.ImageContentType, width, height, recolor: shape.ImageRecolor) is { } source)
                {
                    AppendShapePicture(shape, source, width, height, shapeId);
                }
                else if (ofChart &&
                         DocumentExportHelpers.NormalizeColor(shape.FillColorHex) is { } color)
                {
                    AppendShapeGeometry(shape, width, height, color);
                    return;
                }

                foreach (var line in shape.Unfilled().Parts())
                {
                    if (ShapeStrokeAttributes(line) is { } outline)
                    {
                        AppendShapeOutline(line, width, height);
                        builder.Append(" fill=\"none\"").Append(outline).Append(ShapeTransformAttribute(line, width, height)).Append(" />");
                    }
                }
            }
            else
            {
                var first = true;
                foreach (var part in shape.Parts())
                {
                    string fill;
                    if (part.Gradient is { } gradient)
                    {
                        var gradientId = first ? shapeId : shapeIndex++;

                        // As the shape stands before its turn, since the transform turns its fill with it
                        var placed = GradientPlacement.Of(gradient, part, 0, 0, width, height, unturned: true);
                        if (placed is PlacedFanGradient fan)
                        {
                            AppendFan(part, fan, width, height, gradientId);
                            if (part.LineColorHex == null)
                            {
                                first = false;
                                continue;
                            }

                            fill = "none";
                        }
                        else
                        {
                            builder.Append("<defs>");
                            AppendGradient(placed, gradientId);
                            builder.Append("</defs>");
                            fill = $"url(#shape-grad-{gradientId})";
                        }
                    }
                    else if (part.Pattern is { } pattern)
                    {
                        var patternId = first ? shapeId : shapeIndex++;
                        AppendPattern(part, pattern, pageLeft, pageTop, width, height, patternId);
                        fill = $"url(#shape-pattern-{patternId})";
                    }
                    else
                    {
                        fill = DocumentExportHelpers.NormalizeColor(part.FillColorHex) ?? "none";
                    }

                    AppendShapeGeometry(part, width, height, fill);
                    first = false;
                }
            }
        }

        // A chart is composed as the layout composes it (ChartComposer) — its bars, slices, rules and
        // markers placed shapes, written as the shape writer writes a shape, each in a viewport of its
        // own box — and its labels set as text in the boxes the composer gives them. It is placed as
        // a floating shape is, absolutely at its anchor.
        void WriteChart(FloatingChartElement chart, int depth)
        {
            var width = chart.WidthPoints;
            var height = chart.HeightPoints;
            if (width <= 0.01 || height <= 0.01)
            {
                return;
            }

            var pageLeft = (chart.HorizontalAnchor == HorizontalAnchor.Page ? 0 : pageSettings.MarginLeft) + chart.HorizontalPositionPoints;
            var pageTop = (chart.VerticalAnchor == VerticalAnchor.Page ? 0 : pageSettings.MarginTop) + chart.VerticalPositionPoints;
            var (left, top) = FloatOrigin(pageLeft, pageTop, chart.VerticalAnchor);
            var wrapper = FloatWrapper(chart, ref top);

            Indent(depth).Append(wrapper);
            builder.Append($"""<svg style="position: absolute; left: {Length(left)}; top: {Length(top)}; width: {Length(width)}; height: {Length(height)}; z-index: 1; overflow: visible" viewBox="0 0 {Number(width)} {Number(height)}" xmlns="http://www.w3.org/2000/svg">""");
            AppendChart(chart.Chart, width, height, chart.Scale, pageLeft, pageTop);
            builder.Append("</svg></div>\n");
        }

        // A chart in a run (Run.InlineChart) sits on the line in the box the run reserves, as an
        // inline picture does.
        void AppendInlineChart(ChartModel chart, double width, double height, double scale = 1, ImageEffectExtent? edges = null)
        {
            if (width <= 0.01 || height <= 0.01)
            {
                return;
            }

            var margin = EdgeMargin(edges);
            builder.Append($"""<svg style="width: {Length(width)}; height: {Length(height)}; {(margin == "" ? "" : $"{margin}; ")}overflow: visible" viewBox="0 0 {Number(width)} {Number(height)}" xmlns="http://www.w3.org/2000/svg">""");
            AppendChart(chart, width, height, scale);
            builder.Append("</svg>");
        }

        // The inside of a chart's <svg>, its viewBox the chart's box in points, which stands here on the page.
        void AppendChart(ChartModel chart, double width, double height, double scale, double pageLeft = 0, double pageTop = 0)
        {
            List<(IReadOnlyList<DocumentElement> Content, float X, float Y, float Width, float Height, CellVerticalAlignment Alignment)> labels = [];
            var measurer = LayoutFonts.Measurer(LineFonts, DefaultFontSettings.FontWidthScale);
            var composer = new ChartComposer(measurer, (content, x, y, boxWidth, boxHeight, alignment) =>
            {
                labels.Add((content, x, y, boxWidth, boxHeight, alignment));
                return [];
            });
            var items = composer.Compose(chart, 0, 0, (float) width, (float) height, scale);

            // A turned label is given the box it stands in before it is turned
            var turned = items
                .OfType<PlacedRotatedGroup>()
                .DistinctBy(_ => (_.X, _.Y, _.Width, _.Height))
                .ToDictionary(_ => (_.X, _.Y, _.Width, _.Height), _ => _.RotationDegrees);

            AppendItems(items);

            void AppendItems(IEnumerable<PlacedItem> drawn)
            {
                foreach (var item in drawn)
                {
                    if (item is PlacedClipGroup clip)
                    {
                        // Its viewBox is its own box, so what is in it keeps the chart's coordinates
                        var box = $"{Number(clip.X)} {Number(clip.Y)} {Number(clip.Width)} {Number(clip.Height)}";
                        builder.Append($"""<svg x="{Number(clip.X)}" y="{Number(clip.Y)}" width="{Number(clip.Width)}" height="{Number(clip.Height)}" viewBox="{box}" preserveAspectRatio="none" overflow="hidden">""");
                        AppendItems(clip.Items);
                        builder.Append("</svg>");
                    }
                    else if (item is PlacedRotatedGroup {Items.Count: > 0} group)
                    {
                        // The box behind a turned title or label, whose text is set below
                        builder.Append(Turning(group.RotationDegrees, group.X, group.Y, group.Width, group.Height));
                        AppendItems(group.Items);
                        builder.Append("</g>");
                    }
                    else if (item is PlacedShape placed)
                    {
                        var shapeWidth = Math.Max(placed.Width, 0.01);
                        var shapeHeight = Math.Max(placed.Height, 0.01);
                        builder.Append($"""<svg x="{Number(placed.X)}" y="{Number(placed.Y)}" width="{Number(shapeWidth)}" height="{Number(shapeHeight)}" viewBox="0 0 {Number(shapeWidth)} {Number(shapeHeight)}" preserveAspectRatio="none" overflow="visible">""");
                        if (placed.Shape is {Gradient: null, Pattern: null, ImageData: null})
                        {
                            AppendShapeGeometry(placed.Shape, shapeWidth, shapeHeight, DocumentExportHelpers.NormalizeColor(placed.Shape.FillColorHex) ?? "none");
                        }
                        else
                        {
                            AppendShapeFigure(placed.Shape, pageLeft + placed.X, pageTop + placed.Y, shapeWidth, shapeHeight, ofChart: true);
                        }

                        builder.Append("</svg>");
                    }
                }
            }

            foreach (var (content, x, y, boxWidth, boxHeight, alignment) in labels)
            {
                foreach (var paragraph in content.OfType<ParagraphElement>())
                {
                    var text = string.Concat(paragraph.Runs.Select(_ => _.Text));
                    var justify = paragraph.Properties.Alignment switch
                    {
                        TextAlignment.Center => "center",
                        TextAlignment.Right => "flex-end",
                        _ => "flex-start"
                    };
                    var align = alignment switch
                    {
                        CellVerticalAlignment.Center => "center",
                        CellVerticalAlignment.Bottom => "flex-end",
                        _ => "flex-start"
                    };

                    // A label of two lines has its break kept, and each line set as the label is. One given
                    // the height of the lines it wraps to wraps.
                    var breaks = text.Count('\n');
                    var lines = (breaks > 0, Wraps(paragraph, boxWidth, boxHeight, breaks + 1)) switch
                    {
                        (true, true) => "pre-wrap",
                        (true, false) => "pre",
                        (false, true) => "normal",
                        _ => null
                    };
                    var wrap = lines == null ? "nowrap" : $"{lines}; text-align: {paragraph.Properties.Alignment.ToString().ToLowerInvariant()}";
                    var isTurned = turned.TryGetValue((x, y, boxWidth, boxHeight), out var degrees);
                    if (isTurned)
                    {
                        builder.Append(Turning(degrees, x, y, boxWidth, boxHeight));
                    }

                    builder.Append($"""<foreignObject x="{Number(x)}" y="{Number(y)}" width="{Number(boxWidth)}" height="{Number(boxHeight)}" overflow="visible"><div xmlns="http://www.w3.org/1999/xhtml" style="display: flex; width: 100%; height: 100%; justify-content: {justify}; align-items: {align}; white-space: {wrap}; line-height: 1.2""");
                    if (paragraph.Runs is [var only])
                    {
                        builder.Append("; ").Append(Look(only.Properties)).Append("\">").Append(EncodeText(text));
                    }
                    else
                    {
                        // Each stretch in a look of its own, within one box the flex container sets as a whole
                        builder.Append("\"><div>");
                        foreach (var run in paragraph.Runs)
                        {
                            builder.Append($"""<span style="{Look(run.Properties)}">""").Append(EncodeText(run.Text)).Append("</span>");
                        }

                        builder.Append("</div>");
                    }

                    builder.Append("</div></foreignObject>");
                    if (isTurned)
                    {
                        builder.Append("</g>");
                    }
                }
            }

            static string Turning(double degrees, float x, float y, float width, float height) =>
                $"""<g transform="rotate({Number(degrees)} {Number(x + width / 2)} {Number(y + height / 2)})">""";

            static string Look(RunProperties properties)
            {
                var declarations = new List<string>();
                if (properties.FontFamily is { } family)
                {
                    declarations.Add("font-family: " + EncodeAttribute(CssFontFamily(family)));
                }

                // The chart's unit is the point, and in it a browser takes a px for one unit and a pt for 4/3
                declarations.Add($"font-size: {Number(properties.FontSizePoints)}px");
                if (DocumentExportHelpers.NormalizeColor(properties.ColorHex) is { } color)
                {
                    declarations.Add("color: " + color);
                }

                if (properties.Bold)
                {
                    declarations.Add("font-weight: bold");
                }

                if (properties.Italic)
                {
                    declarations.Add("font-style: italic");
                }

                if (properties.Underline)
                {
                    declarations.Add("text-decoration: underline");
                }

                return string.Join("; ", declarations);
            }

            bool Wraps(ParagraphElement paragraph, float boxWidth, float boxHeight, int broken)
            {
                var lines = measurer.LayoutLines(paragraph, boxWidth);
                return lines.Count > broken &&
                       lines.Sum(_ => _.Height) < boxHeight + 0.5f;
            }
        }

        // A shape with no extent on one axis is a line connector: the parser keeps the line's
        // length on the other axis and its a:ln as the stroke, and the painters stroke that
        // degenerate box. An <svg> with a zero width or height renders nothing at all, so the
        // line gets a viewport as thick as its own stroke, centred on where the line runs. They
        // were dropped whole, which is every fold, cut and tear guide of the card and label
        // sheets (cards/01, cards/12, cards/18, labels/03), cards/06's divider between the two
        // halves of an invitation and agendas-minutes/14's 10pt stripes.
        void WriteLineShape(FloatingShapeElement shape, int depth, string wrapper, double left, double top, double width, double height)
        {
            var horizontal = width > 0.01;
            if (horizontal == height > 0.01 ||
                ShapeStrokeAttributes(shape) is not { } stroke)
            {
                return;
            }

            var thickness = ShapeStroke.WidthPoints(shape.LineWidthPoints);
            var length = horizontal ? width : height;
            var (boxLeft, boxTop, boxWidth, boxHeight) = horizontal
                ? (left, top - thickness / 2, length, thickness)
                : (left - thickness / 2, top, thickness, length);
            var (startX, startY, endX, endY) = horizontal
                ? (0.0, thickness / 2, length, thickness / 2)
                : (thickness / 2, 0.0, thickness / 2, length);

            Indent(depth).Append(wrapper);
            builder.Append($"""<svg style="position: absolute; left: {Length(boxLeft)}; top: {Length(boxTop)}; width: {Length(boxWidth)}; height: {Length(boxHeight)}; z-index: {(shape.BehindText ? "-1" : "1")}; overflow: visible" viewBox="0 0 {Number(boxWidth)} {Number(boxHeight)}" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg">""");
            builder.Append("<line x1=\"").Append(Number(startX)).Append("\" y1=\"").Append(Number(startY))
                .Append("\" x2=\"").Append(Number(endX)).Append("\" y2=\"").Append(Number(endY)).Append('"')
                .Append(stroke)
                .Append(" /></svg></div>\n");
        }

        // DrawingML states a preset dash in multiples of the line's width; SVG wants lengths.
        static string? DashArray(IReadOnlyList<double>? pattern, double thickness)
        {
            if (pattern is not {Count: > 0})
            {
                return null;
            }

            return string.Join(' ', pattern.Select(_ => Number(_ * thickness)));
        }

        // The stroke attributes of a shape's outline, or null when it has none. The width follows
        // the painters (ShapeStroke): an outline that declares no width takes DrawingML's default
        // and one that declares zero is a hairline, where requiring a positive width here drew
        // neither.
        static string? ShapeStrokeAttributes(FloatingShapeElement shape)
        {
            if (DocumentExportHelpers.NormalizeColor(shape.LineColorHex) is not { } stroke)
            {
                return null;
            }

            var thickness = ShapeStroke.WidthPoints(shape.LineWidthPoints);
            var attributes = new StringBuilder();
            attributes.Append(" stroke=\"").Append(stroke)
                .Append("\" stroke-width=\"").Append(Number(thickness)).Append('"')
                .Append(shape.Stroked().SvgLineJoin);
            if (shape.LineAlpha < 0.999)
            {
                attributes.Append(" stroke-opacity=\"").Append(Number(shape.LineAlpha)).Append('"');
            }

            if (DashArray(shape.LineDashPattern, thickness) is { } dashes)
            {
                attributes.Append(" stroke-dasharray=\"").Append(dashes).Append('"');
            }

            if (shape.RoundCap)
            {
                attributes.Append(" stroke-linecap=\"round\"");
            }

            return attributes.ToString();
        }

        // A picture-filled shape is the picture cut to the shape, as Fragmenter.ShapeImage hands
        // it to the painters: the part of the picture the fill shows (a:srcRect folded with
        // a:fillRect) stretched over the box, or the picture repeated at its own size (a:tile),
        // and the shape's contours or its ellipse as the clip. Drawn as the whole bitmap squeezed
        // into the box, a photo cut to an arch or a freeform came out as a rectangle. Each path the
        // shape fills is filled by itself, as much lighter or darker as it is, by the even-odd rule.
        void AppendShapePicture(FloatingShapeElement shape, string source, double width, double height, int shapeId)
        {
            IReadOnlyList<(FloatingShapeElement Outline, double Shade)> parts = shape.Layers is { } layers
                ? [.. layers.Where(_ => _.Filled).Select(_ => (Outline(_), _.Shade))]
                : [(shape, 0)];
            if (parts.Count == 0)
            {
                return;
            }

            var translucent = shape.ImageOpacity < 1
                ? $" opacity=\"{Number(Math.Clamp(shape.ImageOpacity, 0, 1))}\""
                : "";
            var recolored = RecolorStyle(shape.ImageRecolor);
            var transform = ShapeTransformAttribute(shape, width, height);
            if (shape.ImageTile is {WidthPoints: > 0, HeightPoints: > 0} tile)
            {
                var (originX, originY) = tile.Origin(width, height);
                builder.Append($"""<defs><pattern id="shape-tile-{shapeId}" patternUnits="userSpaceOnUse" x="{Number(originX)}" y="{Number(originY)}" width="{Number(tile.WidthPoints)}" height="{Number(tile.HeightPoints)}"><image href="{EncodeAttribute(source)}" width="{Number(tile.WidthPoints)}" height="{Number(tile.HeightPoints)}" preserveAspectRatio="none"{recolored} /></pattern></defs>""");
                foreach (var (outline, shade) in parts)
                {
                    AppendShapeOutline(outline, width, height);
                    builder.Append($""" fill="url(#shape-tile-{shapeId})"{EvenOdd("fill", outline)}{translucent}{Shaded(shade)}{transform} />""");
                }

                return;
            }

            var box = shape.ImageCrop?.Expand(0, 0, width, height) ?? (0, 0, width, height);
            var picture = $"""<image href="{EncodeAttribute(source)}" x="{Number(box.X)}" y="{Number(box.Y)}" width="{Number(box.Width)}" height="{Number(box.Height)}" preserveAspectRatio="none"{recolored}""";
            if (parts is [var only])
            {
                AppendCut(only.Outline, shapeId, $"{picture}{translucent}", only.Shade);
                return;
            }

            // Written once however many paths show some of it, each of which is then a <use>
            builder.Append($"""<defs>{picture} id="shape-image-{shapeId}" /></defs>""");
            for (var index = 0; index < parts.Count; index++)
            {
                AppendCut(parts[index].Outline, index == 0 ? shapeId : shapeIndex++, $"""<use href="#shape-image-{shapeId}"{translucent}""", parts[index].Shade);
            }

            // The element, left open, cut to an outline and shaded. One that fills the box needs no cut.
            void AppendCut(FloatingShapeElement outline, int clipId, string element, double shade)
            {
                var shading = Shaded(shade);
                if (box == (0, 0, width, height) &&
                    shading == "" &&
                    outline.Subpaths is not {Count: > 0} &&
                    outline.Preset != PresetShape.Ellipse)
                {
                    builder.Append(element).Append(transform).Append(" />");
                    return;
                }

                builder.Append($"""<defs><clipPath id="shape-clip-{clipId}">""");
                AppendShapeOutline(outline, width, height);
                builder.Append($"""{EvenOdd("clip", outline)} /></clipPath></defs><g clip-path="url(#shape-clip-{clipId})"{shading}{transform}>{element} /></g>""");
            }

            FloatingShapeElement Outline(ShapeLayer layer) =>
                new()
                {
                    WidthPoints = shape.WidthPoints,
                    HeightPoints = shape.HeightPoints,
                    Subpaths = layer.Subpaths
                };

            string Shaded(double shade) => RecolorStyle(ImageRecolor.Shaded(null, shade));

            static string EvenOdd(string paint, FloatingShapeElement outline) =>
                outline.Subpaths is {Count: > 0} ? $" {paint}-rule=\"evenodd\"" : "";
        }

        void AppendShapeGeometry(FloatingShapeElement shape, double width, double height, string fill)
        {
            AppendShapeOutline(shape, width, height);
            builder.Append(" fill=\"").Append(fill).Append('"');
            if (shape.EvenOdd)
            {
                builder.Append(" fill-rule=\"evenodd\"");
            }

            if (shape.FillAlpha < 0.999)
            {
                builder.Append(" fill-opacity=\"").Append(Number(shape.FillAlpha)).Append('"');
            }

            builder.Append(ShapeStrokeAttributes(shape)).Append(ShapeTransformAttribute(shape, width, height)).Append(" />");
        }

        // The shape's outline as an SVG element left open, like AppendGroupGeometry, so the
        // caller appends the paint: its contours, its ellipse, or its box.
        void AppendShapeOutline(FloatingShapeElement shape, double width, double height)
        {
            if (shape.Subpaths is {Count: > 0} subpaths)
            {
                // One SVG sub-path (M…L…Z) per contour; the default nonzero fill-rule matches
                // SkiaSharp/DrawingML so disjoint pieces and holes stay separate. SVG fills a sub-path
                // left open as if it were closed, and strokes it open.
                builder.Append("<path d=\"");
                for (var contourIndex = 0; contourIndex < subpaths.Count; contourIndex++)
                {
                    var contour = subpaths[contourIndex];
                    if (contour.Count == 0)
                    {
                        continue;
                    }

                    if (contourIndex > 0)
                    {
                        builder.Append(' ');
                    }

                    for (var index = 0; index < contour.Count; index++)
                    {
                        if (index > 0)
                        {
                            builder.Append(' ');
                        }

                        builder.Append(index == 0 ? 'M' : 'L')
                            .Append(Number(contour[index].X * width)).Append(',').Append(Number(contour[index].Y * height));
                    }

                    // Two points are a line, whose ends would be corners if it went back
                    if (!shape.OpenOutline &&
                        contour.Count > 2)
                    {
                        builder.Append(" Z");
                    }
                }

                builder.Append('"');
            }
            else if (shape.Preset == PresetShape.Ellipse)
            {
                builder.Append("<ellipse cx=\"").Append(Number(width / 2))
                    .Append("\" cy=\"").Append(Number(height / 2))
                    .Append("\" rx=\"").Append(Number(width / 2))
                    .Append("\" ry=\"").Append(Number(height / 2)).Append('"');
            }
            else
            {
                builder.Append("<rect x=\"0\" y=\"0\" width=\"").Append(Number(width))
                    .Append("\" height=\"").Append(Number(height)).Append('"');
            }
        }

        // A gradient of one piece where the painters draw it, in the units of the shape's viewBox.
        void AppendGradient(PlacedGradient gradient, int shapeId)
        {
            if (gradient is PlacedRadialGradient radial)
            {
                builder.Append($"""<radialGradient id="shape-grad-{shapeId}" gradientUnits="userSpaceOnUse" cx="{Number(radial.Centre.X)}" cy="{Number(radial.Centre.Y)}" r="{Number(radial.Radius)}" fx="{Fine(radial.Focus.X)}" fy="{Fine(radial.Focus.Y)}"{TransformAttribute("gradientTransform", radial.Shape)}>""");
                AppendStops(gradient.Stops);
                builder.Append("</radialGradient>");
                return;
            }

            var linear = (PlacedLinearGradient) gradient;
            builder.Append($"""<linearGradient id="shape-grad-{shapeId}" {Axis(linear.Start, linear.End)}>""");
            AppendStops(gradient.Stops);
            builder.Append("</linearGradient>");
        }

        void AppendStops(IReadOnlyList<GradientStop> stops)
        {
            foreach (var stop in stops)
            {
                var color = DocumentExportHelpers.NormalizeColor(stop.ColorHex) ?? "#000000";
                var opacity = stop.Alpha < 1 ? $" stop-opacity=\"{Number(stop.Alpha)}\"" : "";
                builder.Append($"""<stop offset="{Fine(stop.Position)}" stop-color="{color}"{opacity} />""");
            }
        }

        static string Axis((double X, double Y) start, (double X, double Y) end) =>
            $"gradientUnits=\"userSpaceOnUse\" x1=\"{Number(start.X)}\" y1=\"{Number(start.Y)}\" x2=\"{Number(end.X)}\" y2=\"{Number(end.Y)}\"";

        // The pieces of a gradient that runs out to an outline's edges, inside that outline and unsmoothed
        // where they meet. They share one list of stops.
        void AppendFan(FloatingShapeElement shape, PlacedFanGradient fan, double width, double height, int shapeId)
        {
            builder.Append($"""<defs><clipPath id="shape-clip-{shapeId}">""");
            AppendShapeOutline(shape, width, height);
            builder.Append(shape.EvenOdd ? " clip-rule=\"evenodd\"" : "");
            builder.Append($""" /></clipPath><linearGradient id="shape-grad-{shapeId}">""");
            AppendStops(fan.Stops);
            builder.Append($"""</linearGradient></defs><g{ShapeTransformAttribute(shape, width, height)}><g clip-path="url(#shape-clip-{shapeId})" shape-rendering="crispEdges">""");
            for (var index = 0; index < fan.Pieces.Count; index++)
            {
                var piece = fan.Pieces[index];
                var points = string.Join(' ', piece.Outline.Select(_ => $"{Number(_.X)},{Number(_.Y)}"));
                builder.Append($"""<linearGradient id="shape-grad-{shapeId}-{index}" {Axis(piece.Start, piece.End)} href="#shape-grad-{shapeId}" /><polygon points="{points}" fill="url(#shape-grad-{shapeId}-{index})" />""");
            }

            builder.Append("</g></g>");
        }

        // A pattern's cell, laid from the page's corner and level whatever way the shape stands.
        void AppendPattern(FloatingShapeElement shape, PatternFill pattern, double pageLeft, double pageTop, double width, double height, int shapeId)
        {
            const double cell = PatternFill.CellPoints;
            Matrix3x2.Invert(GradientPlacement.Turn(shape, 0, 0, width, height), out var level);
            builder.Append($"""<defs><pattern id="shape-pattern-{shapeId}" patternUnits="userSpaceOnUse" x="{Number(-(pageLeft % cell))}" y="{Number(-(pageTop % cell))}" width="{Number(cell)}" height="{Number(cell)}"{TransformAttribute("patternTransform", level)}>""");
            foreach (var (colorHex, alpha, rectangles) in pattern.Layers())
            {
                const double side = PatternFill.PixelPoints;
                var path = string.Concat(rectangles.Select(_ => $"M{Number(_.X * side)},{Number(_.Y * side)}h{Number(_.Width * side)}v{Number(_.Height * side)}h{Number(-_.Width * side)}z"));
                var opacity = alpha < 1 ? $" fill-opacity=\"{Number(alpha)}\"" : "";
                builder.Append($"""<path d="{path}" fill="{DocumentExportHelpers.NormalizeColor(colorHex) ?? "#000000"}"{opacity} />""");
            }

            builder.Append("</pattern></defs>");
        }

        static string TransformAttribute(string name, Matrix3x2 matrix) =>
            matrix.IsIdentity
                ? ""
                : $" {name}=\"matrix({Fine(matrix.M11)} {Fine(matrix.M12)} {Fine(matrix.M21)} {Fine(matrix.M22)} {Fine(matrix.M31)} {Fine(matrix.M32)})\"";

        static string Fine(double value) =>
            value.ToString("0.####", CultureInfo.InvariantCulture);

        static string ShapeTransformAttribute(FloatingShapeElement shape, double width, double height)
        {
            var transforms = new List<string>();
            if (Math.Abs(shape.RotationDegrees) > 0.01)
            {
                transforms.Add($"rotate({Number(shape.RotationDegrees)} {Number(width / 2)} {Number(height / 2)})");
            }

            if (shape.FlipHorizontal)
            {
                transforms.Add($"translate({Number(width)} 0) scale(-1 1)");
            }

            if (shape.FlipVertical)
            {
                transforms.Add($"translate(0 {Number(height)}) scale(1 -1)");
            }

            if (transforms.Count == 0)
            {
                return "";
            }

            return $" transform=\"{string.Join(' ', transforms)}\"";
        }

        // Resolves a shape's box into page coordinates. The body's padding equals the page margins,
        // and CSS resolves absolutely-positioned children against the padding box, so the
        // positioning origin is the page origin and shapes place at their raw page position.
        static (double left, double top, double width, double height) ShapeBox(FloatingShapeElement shape, PageSettings page)
        {
            var contentWidth = page.ContentWidth;
            var contentHeight = page.HeightPoints - page.MarginTop - page.MarginBottom;

            var width = shape.WidthPercent is { } widthPercent
                ? widthPercent * (shape.WidthRelativeFrom == SizeRelativeFrom.Page ? page.WidthPoints : contentWidth)
                : shape.WidthPoints;
            var height = shape.HeightPercent is { } heightPercent
                ? heightPercent * (shape.HeightRelativeFrom == SizeRelativeFrom.Page ? page.HeightPoints : contentHeight)
                : shape.HeightPoints;

            var baseX = shape.HorizontalAnchor == HorizontalAnchor.Page ? 0.0 : page.MarginLeft;
            var pageX = shape.HorizontalPositionPercent is { } horizontalPercent
                ? baseX + horizontalPercent * (shape.HorizontalAnchor == HorizontalAnchor.Page ? page.WidthPoints : contentWidth)
                : baseX + shape.HorizontalPositionPoints;

            var baseY = shape.VerticalAnchor == VerticalAnchor.Page ? 0.0 : page.MarginTop;
            var pageY = shape.VerticalPositionPercent is { } verticalPercent
                ? baseY + verticalPercent * (shape.VerticalAnchor == VerticalAnchor.Page ? page.HeightPoints : contentHeight)
                : baseY + shape.VerticalPositionPoints;

            return (pageX, pageY, width, height);
        }

        // An inline wpg:wgp group becomes an inline <svg> whose viewBox IS the group's child
        // coordinate space, so every shape keeps its authored geometry and the browser scales the
        // whole thing into the run's box. preserveAspectRatio="none" matches the raster backends,
        // which scale x and y independently. Stroke widths ride out of that scale on
        // vector-effect="non-scaling-stroke": a:ln/@w is absolute EMU and the child coordinate
        // space is not always EMU (see docs/floating-art-pipeline.md).
        void AppendShapeGroup(InlineShapeGroup group, double widthPoints, double heightPoints, string margin)
        {
            var style = margin == "" ? "overflow: visible" : $"{margin}; overflow: visible";
            if (group.Members.Count > 0)
            {
                AppendDrawing(group, style);
                return;
            }

            var (extentX, extentY) = (group.ChildExtentX, group.ChildExtentY);

            // A rule has no height, or no width, and a browser draws nothing in a box of none: it has its stroke's
            if (widthPoints <= 0 != heightPoints <= 0 &&
                group.Shapes.Count > 0)
            {
                var stroke = group.Shapes.Max(_ => _.LineWidthEmu) / OoxmlUnits.EmusPerPoint;
                if (heightPoints <= 0)
                {
                    (heightPoints, extentY) = (stroke, stroke * extentX / widthPoints);
                }
                else
                {
                    (widthPoints, extentX) = (stroke, stroke * extentY / heightPoints);
                }
            }

            if (widthPoints <= 0 ||
                heightPoints <= 0 ||
                extentX <= 0 ||
                extentY <= 0)
            {
                return;
            }

            // overflow: visible because a stroke sits centred on its geometry — a zero-height
            // connector's rule would otherwise be half-clipped by the viewport. The raster
            // backends don't clip the group either.
            builder.Append("<svg width=\"").Append(ToPixels(widthPoints))
                .Append("\" height=\"").Append(ToPixels(heightPoints))
                .Append("\" viewBox=\"0 0 ").Append(Number(extentX)).Append(' ').Append(Number(extentY))
                .Append("\" preserveAspectRatio=\"none\" style=\"").Append(style).Append("\" xmlns=\"http://www.w3.org/2000/svg\">");

            var rotated = group.RotationDegrees != 0;
            if (rotated)
            {
                builder.Append("<g transform=\"rotate(").Append(Number(group.RotationDegrees))
                    .Append(' ').Append(Number(group.ChildExtentX * group.PivotX))
                    .Append(' ').Append(Number(group.ChildExtentY * group.PivotY))
                    .Append(")\">");
            }

            foreach (var shape in group.Shapes)
            {
                AppendGroupShape(shape, group, widthPoints, heightPoints);
            }

            if (rotated)
            {
                builder.Append("</g>");
            }

            builder.Append("</svg>");
        }

        // A drawing in a line of text some of whose members are placed as what floats is one <svg>, as any is:
        // its shapes in their own space within it, and each text box's text HTML in a <foreignObject>, which a
        // paragraph can hold. Its unit is the px, so that a length in points within the text is as long as one outside it.
        // The browser cannot size the drawing to its text, which keeps the size the file states.
        void AppendDrawing(InlineShapeGroup drawing, string style)
        {
            const double unit = 96.0 / 72.0;
            var (width, height) = drawing.Box;
            builder.Append($"""<svg style="width: {Length(width)}; height: {Length(height)}; {style}" viewBox="0 0 {Number(width * unit)} {Number(height * unit)}" xmlns="http://www.w3.org/2000/svg">""");
            var turned = drawing.RotationDegrees != 0;
            if (turned)
            {
                builder.Append($"""<g transform="rotate({Number(drawing.RotationDegrees)} {Number(width * drawing.PivotX * unit)} {Number(height * drawing.PivotY * unit)})">""");
            }

            var written = 0;
            foreach (var member in drawing.Members)
            {
                AppendShapes(member.After);
                switch (member.Element)
                {
                    case FloatingShapeElement shape:
                        AppendShape(shape);
                        break;
                    case FloatingImageElement picture:
                        AppendPicture(Softened(picture));
                        break;
                    case FloatingTextBoxElement textBox:
                        AppendTextBox(textBox);
                        break;
                }
            }

            AppendShapes(drawing.Shapes.Count);
            if (turned)
            {
                builder.Append("</g>");
            }

            builder.Append("</svg>");

            void AppendShapes(int until)
            {
                if (until <= written)
                {
                    return;
                }

                builder.Append($"""<svg width="{Number(width * unit)}" height="{Number(height * unit)}" viewBox="0 0 {Number(drawing.ChildExtentX)} {Number(drawing.ChildExtentY)}" preserveAspectRatio="none" overflow="visible">""");
                for (; written < until; written++)
                {
                    AppendGroupShape(drawing.Shapes[written], drawing, width, height);
                }

                builder.Append("</svg>");
            }

            void AppendPicture(FloatingImageElement picture)
            {
                var shape = FilledWith(picture);
                AppendMember(shape, picture.Description, () => AppendPictureFigure(picture, shape, PictureSource(picture)));
            }

            void AppendShape(FloatingShapeElement shape) =>
                AppendMember(shape, null, () => AppendShapeFigure(shape, 0, 0, shape.WidthPoints, shape.HeightPoints));

            void AppendMember(FloatingShapeElement shape, string? description, Action append)
            {
                var shadow = ShadowStyle(shape, drawing.RotationDegrees);
                if (shadow != "")
                {
                    builder.Append($"""<g style="{shadow[2..]}">""");
                }

                builder.Append($"""<svg{Place(shape.HorizontalPositionPoints, shape.VerticalPositionPoints, shape.WidthPoints, shape.HeightPoints)} viewBox="0 0 {Number(shape.WidthPoints)} {Number(shape.HeightPoints)}" preserveAspectRatio="none" overflow="visible">""");
                if (description is {Length: > 0})
                {
                    builder.Append($"<title>{EncodeText(description)}</title>");
                }

                append();
                builder.Append("</svg>");
                if (shadow != "")
                {
                    builder.Append("</g>");
                }
            }

            void AppendTextBox(FloatingTextBoxElement textBox)
            {
                var chrome = TextBoxShape(textBox);
                if (IsPainted(chrome))
                {
                    AppendShape(chrome);
                }

                if (textBox.Content.All(_ => _ is ParagraphElement paragraph &&
                                             IsBlankForHtml(paragraph)))
                {
                    return;
                }

                // What the paragraph the drawing stands in sets for its own text is not the box's
                var weight = bodyFont == null ? 400 : FontHelpers.InferWeightFromName(bodyFont) ?? 400;
                var style = new StringBuilder($"font-size: {Length(defaultBodyFontSizePoints)}; font-weight: {CssWeight(weight)}; line-height: {Number(defaultLineHeightMultiplier)}; text-align: left; text-indent: 0; white-space: normal; ");
                AppendTextBoxBody(style, textBox, fits: false);
                style.Length -= 2;
                builder.Append($"""<foreignObject{Place(textBox.HorizontalPositionPoints, textBox.VerticalPositionPoints, textBox.WidthPoints, textBox.HeightPoints)} overflow="visible"><div xmlns="http://www.w3.org/1999/xhtml" style="{style}">""").Append('\n');
                WriteElements(textBox.Content, 1);
                builder.Append("</div></foreignObject>");
            }

            static string Place(double x, double y, double width, double height) =>
                $""" x="{Number(x * unit)}" y="{Number(y * unit)}" width="{Number(width * unit)}" height="{Number(height * unit)}" """.TrimEnd();
        }

        void AppendGroupShape(GroupShape shape, InlineShapeGroup group, double widthPoints, double heightPoints)
        {
            if (shape.Geometry == GroupShapeGeometry.Line)
            {
                var (startX, endX) = shape.FlipHorizontal ? (shape.X + shape.Width, shape.X) : (shape.X, shape.X + shape.Width);
                var (startY, endY) = shape.FlipVertical ? (shape.Y + shape.Height, shape.Y) : (shape.Y, shape.Y + shape.Height);
                builder.Append("<line x1=\"").Append(Number(startX)).Append("\" y1=\"").Append(Number(startY))
                    .Append("\" x2=\"").Append(Number(endX)).Append("\" y2=\"").Append(Number(endY)).Append('"');
                // Default to 0.75pt when the shape carries no explicit a:ln/@w, as the raster
                // backends do. Widths stay in EMU — the same space as the viewBox.
                AppendStroke(shape, shape.LineWidthEmu > 0 ? shape.LineWidthEmu : 0.75 * OoxmlUnits.EmusPerPoint);
                builder.Append(" />");
                return;
            }

            var isEllipse = shape.Geometry == GroupShapeGeometry.Ellipse;

            if (shape.ImageData is { } imageData)
            {
                // The handler sees the picture's own rendered size, not the group's.
                var pictureWidth = shape.Width / group.ChildExtentX * widthPoints;
                var pictureHeight = shape.Height / group.ChildExtentY * heightPoints;
                if (ResolveImageSource(imageData, shape.ImageContentType, pictureWidth, pictureHeight, recolor: shape.ImageRecolor) is { } source)
                {
                    // An a:srcRect crop is drawn by enlarging the picture so its visible
                    // sub-rectangle covers the shape's box; SVG's <image> has no source rectangle.
                    var box = shape.ImageCrop?.Expand(shape.X, shape.Y, shape.Width, shape.Height)
                              ?? (shape.X, shape.Y, shape.Width, shape.Height);
                    var cropped = box != (shape.X, shape.Y, shape.Width, shape.Height);

                    // Word crops the picture to its pic:spPr geometry. A rect only needs a clip once
                    // the picture overflows it.
                    string? clipId = null;
                    if (isEllipse || cropped)
                    {
                        clipId = $"group-clip-{shapeIndex++}";
                        builder.Append("<defs><clipPath id=\"").Append(clipId).Append("\">");
                        AppendGroupGeometry(shape, isEllipse);
                        builder.Append(" /></clipPath></defs>");
                    }

                    builder.Append("<image href=\"").Append(EncodeAttribute(source)).Append('"')
                        .Append(" x=\"").Append(Number(box.X)).Append("\" y=\"").Append(Number(box.Y))
                        .Append("\" width=\"").Append(Number(box.Width)).Append("\" height=\"").Append(Number(box.Height)).Append('"')
                        .Append(" preserveAspectRatio=\"none\"")
                        .Append(RecolorStyle(shape.ImageRecolor));
                    if (shape.ImageOpacity < 1)
                    {
                        builder.Append(" opacity=\"").Append(Number(Math.Clamp(shape.ImageOpacity, 0, 1))).Append('"');
                    }

                    if (clipId != null)
                    {
                        builder.Append(" clip-path=\"url(#").Append(clipId).Append(")\"");
                    }

                    if (shape.ImageDescription is {Length: > 0} description)
                    {
                        builder.Append("><title>").Append(EncodeText(description)).Append("</title></image>");
                    }
                    else
                    {
                        builder.Append(" />");
                    }
                }

                // The picture already filled its box, so its a:ln — the ring Word draws around a
                // circular photo — strokes as a separate unfilled shape on top.
                if (shape.LineWidthEmu > 0)
                {
                    AppendGroupGeometry(shape, isEllipse);
                    builder.Append(" fill=\"none\"");
                    AppendStroke(shape, shape.LineWidthEmu);
                    builder.Append(" />");
                }

                return;
            }

            AppendGroupGeometry(shape, isEllipse);
            builder
                .Append(" fill=\"")
                .Append(DocumentExportHelpers.NormalizeColor(shape.FillColorHex) ?? "none").Append('"');
            if (shape is
                {
                    FillColorHex: not null,
                    FillAlpha: < 0.999
                })
            {
                builder.Append(" fill-opacity=\"").Append(Number(shape.FillAlpha)).Append('"');
            }

            AppendStroke(shape, shape.LineWidthEmu);
            builder.Append(" />");
        }

        void AppendGroupGeometry(GroupShape shape, bool isEllipse, double offsetX = 0, double offsetY = 0)
        {
            // Contours (custGeom or a built preset like hexagon/roundRect) take precedence over the
            // Geometry primitive; even-odd fill keeps ring shapes (frame) hollow. The element is
            // left open like <rect>/<ellipse> so callers can append fill/stroke attributes.
            if (shape.Subpaths != null)
            {
                builder.Append("<path fill-rule=\"evenodd\" d=\"");
                foreach (var contour in shape.Subpaths)
                {
                    if (contour.Count < (shape.OpenOutline ? 2 : 3))
                    {
                        continue;
                    }

                    for (var index = 0; index < contour.Count; index++)
                    {
                        var (pointX, pointY) = contour[index];
                        var unitX = shape.FlipHorizontal ? 1 - pointX : pointX;
                        var unitY = shape.FlipVertical ? 1 - pointY : pointY;
                        builder.Append(index == 0 ? 'M' : 'L')
                            .Append(Number(shape.X + offsetX + unitX * shape.Width)).Append(' ')
                            .Append(Number(shape.Y + offsetY + unitY * shape.Height));
                    }

                    // SVG fills an open path as if closed and strokes it open — DrawingML's reading of
                    // a custGeom with no a:close.
                    if (!shape.OpenOutline)
                    {
                        builder.Append('Z');
                    }
                }

                builder.Append('"');
                return;
            }

            if (isEllipse)
            {
                AppendEllipseGeometry(shape, offsetX, offsetY);
                return;
            }

            builder.Append("<rect");
            AppendBox(shape, offsetX, offsetY);
        }

        void AppendBox(GroupShape shape, double offsetX = 0, double offsetY = 0) =>
            builder.Append(" x=\"").Append(Number(shape.X + offsetX)).Append("\" y=\"").Append(Number(shape.Y + offsetY))
                .Append("\" width=\"").Append(Number(shape.Width)).Append("\" height=\"").Append(Number(shape.Height)).Append('"');

        void AppendEllipseGeometry(GroupShape shape, double offsetX = 0, double offsetY = 0) =>
            builder.Append("<ellipse cx=\"").Append(Number(shape.X + offsetX + shape.Width / 2))
                .Append("\" cy=\"").Append(Number(shape.Y + offsetY + shape.Height / 2))
                .Append("\" rx=\"").Append(Number(shape.Width / 2))
                .Append("\" ry=\"").Append(Number(shape.Height / 2)).Append('"');

        // Stroke widths are given in CSS pixels and pinned with vector-effect, NOT in the viewBox's
        // EMU: SVG scales a stroke by sqrt(|det(CTM)|), which under this viewBox's non-uniform (and,
        // for a zero-height connector, near-degenerate) scale bears no relation to the width Word
        // asked for. A 0.5pt divider rule would come out ~65px thick.
        void AppendStroke(GroupShape shape, double lineWidthEmu)
        {
            if (lineWidthEmu <= 0)
            {
                return;
            }

            builder.Append(" stroke=\"").Append(DocumentExportHelpers.NormalizeColor(shape.ColorHex) ?? "#000000").Append('"')
                .Append(" stroke-width=\"").Append(Number(lineWidthEmu / OoxmlUnits.EmusPerPoint * 96.0 / 72.0)).Append('"')
                .Append(" vector-effect=\"non-scaling-stroke\"")
                .Append(shape.SvgLineJoin);
            if (shape.LineAlpha < 0.999)
            {
                builder.Append(" stroke-opacity=\"").Append(Number(shape.LineAlpha)).Append('"');
            }

            // Flat unless the line declares a cap (GroupShape.SquareCap), a square one not of its dashes
            if (shape.RoundCap ||
                shape is {SquareCap: true, LineDashPattern: null})
            {
                builder.Append(shape.RoundCap ? " stroke-linecap=\"round\"" : " stroke-linecap=\"square\"");
            }
        }

        static FloatingImageElement Picture(ImageElement image) =>
            new()
            {
                ImageData = image.ImageData,
                ContentType = image.ContentType,
                RasterFallbackData = image.RasterFallbackData,
                Description = image.Description,
                WidthPoints = image.WidthPoints,
                HeightPoints = image.HeightPoints,
                RotationDegrees = image.RotationDegrees,
                FlipHorizontal = image.FlipHorizontal,
                FlipVertical = image.FlipVertical,
                Crop = image.Crop,
                Recolor = image.Recolor,
                Opacity = image.Opacity,
                Softening = image.Softening
            };

        static FloatingImageElement Picture(Run run, byte[] data) =>
            new()
            {
                ImageData = data,
                ContentType = run.InlineImageContentType,
                RasterFallbackData = run.InlineImageRasterFallbackData,
                Description = run.InlineImageDescription,
                WidthPoints = run.InlineImageWidthPoints,
                HeightPoints = run.InlineImageHeightPoints,
                RotationDegrees = run.InlineImageRotationDegrees,
                FlipHorizontal = run.InlineImageFlipHorizontal,
                FlipVertical = run.InlineImageFlipVertical,
                Crop = run.InlineImageCrop,
                Recolor = run.InlineImageRecolor,
                Opacity = run.InlineImageOpacity,
                Outline = run.InlineImageOutline,
                ClipToEllipse = run.InlineImageClipToEllipse,
                ClipSubpaths = run.InlineImageClipSubpaths,
                ClipLayers = run.InlineImageClipLayers,
                Softening = run.InlineImageSoftening,
                Shadow = run.InlineImageShadow
            };

        // The picture's source, or null with no handler and embedding disabled: no element is written for it then,
        // and what is round it (the paragraph it sits in) still is, so the rest of the content remains.
        string? PictureSource(FloatingImageElement picture) =>
            ResolveImageSource(picture.ImageData, picture.ContentType, picture.WidthPoints, picture.HeightPoints, picture.Crop, picture.Recolor);

        // A picture as part of a line of text, with the room the line keeps round it.
        void AppendLinePicture(FloatingImageElement image, ImageEffectExtent? edges = null)
        {
            var picture = Softened(image);
            if (PictureSource(picture) is { } source)
            {
                AppendPicture(source, picture, LineMargin(image, picture, edges));
            }
        }

        // A picture placed by a style, cut to its outline and with its line round it.
        void AppendPicture(string source, FloatingImageElement picture, string placement)
        {
            if (IsDrawn(picture))
            {
                AppendDrawnPicture(source, picture, placement);
                return;
            }

            var style = placement + PictureClip(picture.ClipToEllipse, picture.ClipSubpaths, picture.Outline);
            AppendImageTag(
                source,
                picture.WidthPoints,
                picture.HeightPoints,
                picture.Description,
                style switch
                {
                    "" => null,
                    [';', ..] => style[2..],
                    _ => style
                },
                picture.Crop,
                picture.RotationDegrees,
                picture.FlipHorizontal,
                picture.FlipVertical,
                picture.Recolor,
                picture.Opacity,
                picture.Shadow);
        }

        // Whether a picture is cut or lined as no <img> is, whose style has a polygon to cut it to and a line round
        // its box or its ellipse (PictureClip): cut to paths of several shades, or to more than its box holds; cut to
        // a polygon, with a line or a shadow, which that would cut off too; or with a line of dashes, or of corners
        // that are not square. No one can tell the corners of a line of a point and a half.
        static bool IsDrawn(FloatingImageElement picture)
        {
            if (picture.ClipLayers != null)
            {
                return true;
            }

            if (picture.ClipSubpaths is { } contours)
            {
                return picture.Outline != null ||
                       picture.Shadow != null ||
                       !contours.Any(_ => _.Count > 2) ||
                       contours.Any(contour => contour.Any(_ => _ is not {X: > -0.001 and < 1.001, Y: > -0.001 and < 1.001}));
            }

            return picture.Outline is { } line &&
                   (line.Dashes != null ||
                    !picture.ClipToEllipse && line.WidthPoints > 1.5 && line.Join.SvgBoxAttributes != "");
        }

        // The same as an <svg>, which has a picture's name for one that has it and otherwise says nothing, as an <img> does.
        void AppendDrawnPicture(string source, FloatingImageElement picture, string placement)
        {
            var (width, height) = (picture.WidthPoints, picture.HeightPoints);
            var shape = FilledWith(picture);
            var name = picture.Description is {Length: > 0} description
                ? $" role=\"img\" aria-label=\"{EncodeAttribute(description)}\""
                : " aria-hidden=\"true\"";
            builder.Append($"""<svg{name} style="{placement}{(placement == "" ? "" : "; ")}width: {Length(width)}; height: {Length(height)}; overflow: visible{ShadowStyle(shape)}" viewBox="0 0 {Number(width)} {Number(height)}" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg">""");
            AppendPictureFigure(picture, shape, source);
            builder.Append("</svg>");
        }

        // What a picture is drawn as in an <svg> of its box: the shape it fills, and over it the line round it, as the
        // pages draw them (Fragmenter.PlacePicture).
        void AppendPictureFigure(FloatingImageElement picture, FloatingShapeElement shape, string? source)
        {
            if (source != null)
            {
                AppendShapePicture(shape, source, shape.WidthPoints, shape.HeightPoints, shapeIndex++);
            }

            if (picture.Outline is not { } outline)
            {
                return;
            }

            var line = CutPictureLine.Of(
                picture.WidthPoints, picture.HeightPoints, outline, picture.ClipToEllipse, picture.ClipSubpaths, picture.ClipLayers,
                picture.RotationDegrees, picture.FlipHorizontal, picture.FlipVertical);
            var moved = line.HorizontalPositionPoints != 0;
            if (moved)
            {
                builder.Append($"""<g transform="translate({Number(line.HorizontalPositionPoints)} {Number(line.VerticalPositionPoints)})">""");
            }

            AppendShapeFigure(line, 0, 0, line.WidthPoints, line.HeightPoints);
            if (moved)
            {
                builder.Append("</g>");
            }
        }

        // The shape a picture is that is cut to an outline: one of that outline, filled with it.
        static FloatingShapeElement FilledWith(FloatingImageElement picture) =>
            new()
            {
                WidthPoints = picture.WidthPoints,
                HeightPoints = picture.HeightPoints,
                HorizontalPositionPoints = picture.HorizontalPositionPoints,
                VerticalPositionPoints = picture.VerticalPositionPoints,
                Preset = picture.ClipToEllipse ? PresetShape.Ellipse : PresetShape.Rect,
                Subpaths = picture.ClipSubpaths,
                Layers = picture.ClipLayers,
                ImageData = picture.ImageData,
                ImageContentType = picture.ContentType,
                ImageCrop = picture.Crop,
                ImageRecolor = picture.Recolor,
                ImageOpacity = picture.Opacity,
                Shadow = picture.Shadow,
                RotationDegrees = picture.RotationDegrees,
                FlipHorizontal = picture.FlipHorizontal,
                FlipVertical = picture.FlipVertical
            };

        // Word's Recolor transforms have no CSS equivalent — filter: grayscale() covers one of
        // the three and nothing covers a duotone ramp — so each becomes an SVG colour matrix the
        // <img> references by id. The matrix is the shared recipe's rows verbatim, in the same
        // row-per-output-channel order feColorMatrix takes.
        string RecolorFilterId(ImageRecolor recolor)
        {
            var index = recolorFilters.IndexOf(recolor);
            if (index < 0)
            {
                index = recolorFilters.Count;
                recolorFilters.Add(recolor);
            }

            return $"morph-recolor-{index}";
        }

        // The same on an SVG <image>, for the picture of a shape; one its source has already is not filtered.
        string RecolorStyle(ImageRecolor? recolor) =>
            recolor is {NeedsPixels: false}
                ? $" style=\"filter: url(#{RecolorFilterId(recolor)})\""
                : "";

        /// <summary>
        /// Emits the SVG filter definitions the exported images reference, or nothing when no image
        /// carried a recolour. The element is zero-sized and hidden from assistive technology: it
        /// exists only to be referenced. Filters resolve by id wherever they sit in the document,
        /// so this can be written after the content that uses it.
        /// </summary>
        public void WriteRecolorFilters()
        {
            if (recolorFilters.Count == 0)
            {
                return;
            }

            // SVG filters interpolate in linearRGB by default, which would lighten every ramp;
            // sRGB is the space the recipe's weights are stated in.
            builder.Append("<svg width=\"0\" height=\"0\" style=\"position: absolute\" aria-hidden=\"true\">\n");
            for (var index = 0; index < recolorFilters.Count; index++)
            {
                builder.Append("<filter id=\"morph-recolor-").Append(index).Append("\" color-interpolation-filters=\"sRGB\">");
                foreach (var (red, green, blue) in recolorFilters[index].Matrices)
                {
                    builder
                        .Append("<feColorMatrix type=\"matrix\" values=\"")
                        .Append(Matrix(red)).Append(' ')
                        .Append(Matrix(green)).Append(' ')
                        .Append(Matrix(blue)).Append(' ')
                        .Append("0 0 0 1 0")
                        .Append("\" />");
                }

                builder.Append("</filter>\n");
            }

            builder.Append("</svg>\n");

            static string Matrix(ImageColorRow row) =>
                $"{Coefficient(row.Red)} {Coefficient(row.Green)} {Coefficient(row.Blue)} 0 {Coefficient(row.Offset)}";

            // Five decimals rather than the two HtmlExporter.Number formats to: a colour matrix
            // weight is a luminance coefficient, and rounding 0.2126 to 0.21 visibly shifts a ramp.
            static string Coefficient(float value) => value.ToString("0.#####", CultureInfo.InvariantCulture);
        }

        // Flip before rotation, matching DrawingML: a:xfrm's rotation applies to the already
        // flipped picture. CSS transform lists apply right-to-left, so the scale goes last.
        static string? ImageTransform(double rotationDegrees, bool flipHorizontal, bool flipVertical)
        {
            var transforms = new List<string>();
            if (Math.Abs(rotationDegrees) > 0.01)
            {
                transforms.Add($"rotate({Number(rotationDegrees)}deg)");
            }

            if (flipHorizontal || flipVertical)
            {
                transforms.Add($"scale({(flipHorizontal ? "-1" : "1")}, {(flipVertical ? "-1" : "1")})");
            }

            if (transforms.Count == 0)
            {
                return null;
            }

            return $"transform: {string.Join(' ', transforms)}";
        }

        void AppendImageTag(
            string source,
            double widthPoints,
            double heightPoints,
            string? alt,
            string? style = null,
            ImageCrop? crop = null,
            double rotationDegrees = 0,
            bool flipHorizontal = false,
            bool flipVertical = false,
            ImageRecolor? recolor = null,
            double opacity = 1,
            DrawingShadow? shadow = null)
        {
            var transform = ImageTransform(rotationDegrees, flipHorizontal, flipVertical);
            var cast = shadow == null ? null : DropShadow(shadow, shadow.Within(rotationDegrees, flipHorizontal, flipVertical));

            // a:srcRect — draw the full image at the enlarged rectangle its crop implies and clip
            // back to the frame: a hidden-overflow box the frame's size, the full image inside it
            // offset by the cropped-away edges. The transform (and any float/absolute placement
            // style) rides on the box, since it is the frame that Word rotates and positions.
            if (crop is {IsCropped: true} &&
                widthPoints > 0 &&
                heightPoints > 0)
            {
                var (offsetX, offsetY, fullWidth, fullHeight) = crop.Expand(0, 0, widthPoints, heightPoints);
                if (Math.Abs(fullWidth - widthPoints) > 0.01 ||
                    Math.Abs(fullHeight - heightPoints) > 0.01 ||
                    Math.Abs(offsetX) > 0.01 ||
                    Math.Abs(offsetY) > 0.01)
                {
                    var boxStyle = $"display: inline-block; overflow: hidden; width: {ToPixels(widthPoints)}px; height: {ToPixels(heightPoints)}px";
                    if (transform != null)
                    {
                        boxStyle += $"; {transform}";
                    }

                    if (style != null)
                    {
                        boxStyle += $"; {style}";
                    }

                    if (cast != null)
                    {
                        boxStyle += $"; filter: {cast}";
                    }

                    builder.Append("<span style=\"").Append(boxStyle).Append("\">");
                    var imageStyle = $"margin: {Length(offsetY)} 0 0 {Length(offsetX)}";
                    AppendImageTag(source, fullWidth, fullHeight, alt, imageStyle, recolor: recolor, opacity: opacity);
                    builder.Append("</span>");
                    return;
                }
            }

            if (transform != null)
            {
                style = style == null ? transform : $"{style}; {transform}";
            }

            // The recolour rides on the <img> rather than any crop wrapper around it, so a cropped
            // picture is filtered and its clipping box is not.
            if (recolor is {NeedsPixels: false})
            {
                cast = $"url(#{RecolorFilterId(recolor)}) {cast}".TrimEnd();
            }

            if (cast != null)
            {
                style = style == null ? $"filter: {cast}" : $"{style}; filter: {cast}";
            }

            // a:alphaModFix — CSS opacity composites the whole element against what is behind it,
            // which is what Word does with a translucent picture. The multiplier may legally exceed
            // 100%, which on an opaque source means no change.
            if (opacity < 1)
            {
                var translucent = $"opacity: {Number(Math.Clamp(opacity, 0, 1))}";
                style = style == null ? translucent : $"{style}; {translucent}";
            }

            builder.Append("<img src=\"").Append(EncodeAttribute(source)).Append('"');
            if (widthPoints > 0)
            {
                builder.Append(" width=\"").Append(ToPixels(widthPoints)).Append('"');
            }

            if (heightPoints > 0)
            {
                builder.Append(" height=\"").Append(ToPixels(heightPoints)).Append('"');
            }

            if (style != null)
            {
                builder.Append(" style=\"").Append(style).Append('"');
            }

            builder.Append(" alt=\"").Append(EncodeAttribute(alt ?? "")).Append("\" />");
        }

        string UniqueHeadingId(string text)
        {
            var slug = Slug(text);
            if (slug.Length == 0)
            {
                return "";
            }

            var candidate = slug;
            var suffix = 1;
            while (IsExporterId(candidate) || !usedHeadingIds.Add(candidate) || IsAnchorName(candidate))
            {
                candidate = $"{slug}-{suffix}";
                suffix++;
            }

            return candidate;
        }

        // The ids the exporter writes for itself: the notes and their references, the comments, and
        // a shape's tile, clip, picture, pattern and gradient. A heading titled "fn 1" or "Comment 2" would slug to one.
        static bool IsExporterId(string candidate)
        {
            foreach (var prefix in (ReadOnlySpan<string>) ["fn-", "fnref-", "en-", "enref-", "comment-", "shape-tile-", "shape-clip-", "shape-image-", "shape-pattern-", "shape-grad-"])
            {
                if (candidate.Length > prefix.Length &&
                    candidate.StartsWith(prefix, StringComparison.Ordinal) &&
                    !candidate.AsSpan(prefix.Length).ContainsAnyExceptInRange('0', '9'))
                {
                    return true;
                }
            }

            return false;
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

        StringBuilder Indent(int depth)
        {
            if (options.PrettyFormat)
            {
                return builder.Append(' ', depth * 2);
            }

            return builder;
        }

        static int ToPixels(double points) => (int) Math.Round(points * 96.0 / 72.0);

        static string EncodeText(string text) => WebUtility.HtmlEncode(text);

        static string EncodeAttribute(string text) => WebUtility.HtmlEncode(text);

        static string PlainText(IReadOnlyList<Run> runs)
        {
            var text = new StringBuilder();
            foreach (var run in runs)
            {
                if (run.Properties.Hidden || run.InlineImageData != null)
                {
                    continue;
                }

                text.Append(run.IsTab ? " " : run.Text);
            }

            return text.ToString();
        }

        static string Slug(string text)
        {
            var slug = new StringBuilder();
            var pendingHyphen = false;
            foreach (var character in text)
            {
                if (char.IsLetterOrDigit(character))
                {
                    if (pendingHyphen &&
                        slug.Length > 0)
                    {
                        slug.Append('-');
                    }

                    pendingHyphen = false;
                    slug.Append(char.ToLowerInvariant(character));
                }
                else if (character is ' ' or '-' or '_')
                {
                    pendingHyphen = true;
                }
            }

            return slug.ToString();
        }
    }
}
