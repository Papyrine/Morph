/// <summary>
/// Parses HTML content embedded in DOCX via AltChunk.
/// </summary>
sealed class HtmlParser
{
    // The size of HTML text (see HtmlTextDefaults).
    const double defaultFontSizePoints = HtmlTextDefaults.FontSizePoints;

    readonly HtmlTextDefaults defaults;

    HtmlParser(HtmlTextDefaults defaults) =>
        this.defaults = defaults;

    /// <summary>
    /// What every paragraph built here starts from: single line spacing. The model's own default
    /// multiple is 1.08, Word's for a document with no styles, and an HTML paragraph, list item or
    /// cell is set on its font's own line (<see cref="HtmlTextDefaults.FontSizePoints"/> has the probe: list
    /// items 14.4pt apart at 12pt).
    /// </summary>
    static ParagraphProperties BlockProperties { get; } = new()
    {
        LineSpacingMultiplier = 1.0
    };

    RunProperties DefaultRunProps() =>
        defaults.Text;

    public static List<DocumentElement> Parse(string html) =>
        Parse(html, "Times New Roman");

    // AngleSharp's parser is reusable (each ParseDocument call builds its own context);
    // constructing one per Parse call re-created its options and factories every time.
    static readonly AngleSharp.Html.Parser.HtmlParser angleSharpParser = new();

    // CSS pixels to points, for the HTML attributes that count pixels (img width/height,
    // cellpadding, border).
    const double pixelsToPoints = 0.75;

    // A table's cellpadding and cellspacing attributes are the pixels Word does not take at 0.75pt;
    // HTML's defaults for them, 1px and 2px, it does (ParseTable).
    const double tableAttributePixelsToPoints = 0.6;

    // The grey Word rules a legacy border="n" table with. Measured off a Word probe at 150 DPI:
    // each rule lays 120 units of ink over two anti-aliased pixel rows, which at 0.75pt is a solid
    // value of ~B2. Not black — that is a browser's rendering of the attribute, not Word's.
    const string htmlTableBorderColor = "B2B2B2";

    public static List<DocumentElement> Parse(string html, string defaultFontFamily) =>
        Parse(html, HtmlTextDefaults.Of(defaultFontFamily));

    // underBlock: whether the HTML goes in under something else (see CollapseDeclaredMargins).
    public static List<DocumentElement> Parse(string html, HtmlTextDefaults defaults, bool underBlock = false)
    {
        var instance = new HtmlParser(defaults);
        var elements = new List<DocumentElement>();
        var document = angleSharpParser.ParseDocument(html);

        var body = document.Body;
        if (body == null)
        {
            return elements;
        }

        HtmlHiddenElements.Remove(body);
        instance.ParseNodes(body.ChildNodes, elements);
        instance.CollapseDeclaredMargins(elements, underBlock);
        return elements;
    }

    // Word collapses adjacent vertical margins the way a browser does: the gap between two
    // paragraphs is the LARGER of the first's bottom and the second's top, an undeclared margin
    // counting as the ~14pt NormalWeb auto spacing (probed 2026-08-24: a `margin: 0` paragraph
    // followed by an unstyled one still renders Word's full auto gap). The layout engine already
    // takes max(spacing-after, next spacing-before), which reproduces every case except a DECLARED
    // bottom smaller than an UNDECLARED neighbour top — that neighbour's Before is 0 in this
    // model, its auto living in the default spacing-after — so lift exactly those Afters to the
    // successor's auto. Two paragraphs BOTH declaring their facing margins keep the true
    // collapsed value (a `margin: 0` pair packs tight, like the paragraphs of a padded div).
    readonly Dictionary<ParagraphElement, double> declaredBottomMargins = [];
    readonly HashSet<ParagraphElement> declaredTopMargins = [];

    void CollapseDeclaredMargins(List<DocumentElement> elements, bool underBlock)
    {
        // Embedded in a document under a paragraph or a table of it, the first paragraph opens its auto
        // spacing under that as well, which collapses into a larger spacing-after there: Word sets the
        // first line of a chunk 14pt below a paragraph with none after it, and 30pt below one with 30
        // (n-after0, n-after30: a paragraph, a heading and a list alike, in the body, a cell and a header,
        // 2026-12-24). At the top of a cell, a header or a document it has none.
        if (underBlock &&
            elements is [ParagraphElement first, ..] &&
            !declaredTopMargins.Contains(first))
        {
            elements[0] = OpenedByAutoSpacing(first);
        }

        for (var i = 0; i < elements.Count - 1; i++)
        {
            // A table leaves no spacing-after for the auto top of the block under it to collapse
            // into, so that auto is the block's own Before. html_complex's "3. Lists" heading
            // opened flush against the data table above it, where Word's XPS sets its line 14.0pt
            // below the table (2026-10-28), an 18pt heading taking the full 14 here.
            if (elements[i] is TableElement &&
                elements[i + 1] is ParagraphElement afterTable &&
                !declaredTopMargins.Contains(afterTable))
            {
                elements[i + 1] = OpenedByAutoSpacing(afterTable);
                continue;
            }

            if (elements[i] is not ParagraphElement para ||
                !declaredBottomMargins.TryGetValue(para, out var bottom) ||
                elements[i + 1] is not ParagraphElement next ||
                declaredTopMargins.Contains(next))
            {
                continue;
            }

            const double auto = 14;
            if (auto <= bottom)
            {
                continue;
            }

            elements[i] = new ParagraphElement
            {
                Runs = para.Runs,
                Properties = para.Properties with
                {
                    SpacingAfterPoints = auto
                },
                IsAnchorOnlyMark = para.IsAnchorOnlyMark,
                IsSectionBreakMark = para.IsSectionBreakMark,
                IsCollapsedCellMark = para.IsCollapsedCellMark
            };
        }
    }

    ParagraphElement OpenedByAutoSpacing(ParagraphElement paragraph)
    {
        var opened = new ParagraphElement
        {
            Runs = paragraph.Runs,
            Properties = paragraph.Properties with
            {
                SpacingBeforePoints = 14
            },
            IsAnchorOnlyMark = paragraph.IsAnchorOnlyMark,
            IsSectionBreakMark = paragraph.IsSectionBreakMark,
            IsCollapsedCellMark = paragraph.IsCollapsedCellMark
        };

        // What it declares of the space under it is still to collapse with the block after it.
        if (declaredBottomMargins.Remove(paragraph, out var bottom))
        {
            declaredBottomMargins[opened] = bottom;
        }

        return opened;
    }

    /// <summary>
    /// Async version of Parse. Currently delegates to the sync implementation,
    /// but will support async image fetching in the future.
    /// </summary>
    public static Task<List<DocumentElement>> Parse(string html, Cancel cancel) =>
        Parse(html, "Times New Roman", cancel);

    public static Task<List<DocumentElement>> Parse(string html, string defaultFontFamily, Cancel cancel)
    {
        cancel.ThrowIfCancellationRequested();
        return Task.FromResult(Parse(html, defaultFontFamily));
    }

    void ParseNodes(INodeList nodes, List<DocumentElement> elements)
    {
        foreach (var node in nodes)
        {
            ParseNode(node, elements);
        }
    }

    void ParseNode(INode node, List<DocumentElement> elements)
    {
        switch (node)
        {
            case IText textNode:
                if (textNode.TextContent.TryTrim(out var text))
                {
                    elements.Add(
                        new ParagraphElement
                        {
                            Properties = BlockProperties,
                            Runs =
                            [
                                new()
                                {
                                    Text = text,
                                    Properties = DefaultRunProps()
                                }
                            ]
                        });
                }

                break;

            case IElement element:
                ParseElement(element, elements);
                break;
        }
    }

    void ParseElement(IElement element, List<DocumentElement> elements)
    {
        switch (element.LocalName)
        {
            case "h1":
            case "h2":
            case "h3":
            case "h4":
            case "h5":
            case "h6":
                var level = int.Parse(element.TagName.AsSpan(1));
                var headingStyle = ParseInlineStyle(element);
                var headingPara = CreateParagraph(element, GetHeadingFontSize(level), true, headingStyle, styleId: $"Heading{level}");
                elements.Add(headingPara);
                break;

            case "p":
                // Word drops an EMPTY <p> outright — the reference shows a normal single
                // paragraph gap between its neighbours, not the blank line an empty paragraph
                // element would take (html_paragraphs). Whitespace-only counts as empty, but a
                // no-break space is real content (Word renders <p>&nbsp;</p> as a blank line),
                // as is any embedded image or explicit break.
                if (IsEmptyParagraph(element))
                {
                    break;
                }

                var style = ParseInlineStyle(element);
                var para = CreateParagraph(element, defaultFontSizePoints, false, style);
                elements.Add(para);
                break;

            case "ul":
                var bulletListStart = elements.Count;
                ParseList(element, elements);
                EndListBlock(elements, bulletListStart);
                break;

            case "ol":
                var numberListStart = elements.Count;
                ParseOrderedList(element, elements);
                EndListBlock(elements, numberListStart);
                break;

            case "table":
                var table = ParseTable(element);
                if (table != null)
                {
                    elements.Add(table);
                }

                break;

            case "br":
                elements.Add(
                    new ParagraphElement
                    {
                        Runs =
                        [
                            new()
                            {
                                Text = "",
                                Properties = DefaultRunProps()
                            }
                        ],
                        Properties = BlockProperties with
                        {
                            SpacingAfterPoints = 0
                        }
                    });
                break;

            case "blockquote":
                var bqElements = new List<DocumentElement>();
                ParseNodes(element.ChildNodes, bqElements);
                foreach (var el in bqElements)
                {
                    if (el is ParagraphElement p)
                    {
                        elements.Add(
                            new ParagraphElement
                            {
                                Runs = p.Runs,
                                Properties = p.Properties with
                                {
                                    LeftIndentPoints = p.Properties.LeftIndentPoints + 36
                                }
                            });
                    }
                    else
                    {
                        elements.Add(el);
                    }
                }

                break;

            case "pre":
                elements.Add(
                    new ParagraphElement
                    {
                        Runs =
                        [
                            new()
                            {
                                Text = element.TextContent,
                                Properties = new()
                                {
                                    FontFamily = "Courier New"
                                }
                            }
                        ],
                        Properties = BlockProperties with
                        {
                            SpacingAfterPoints = 8
                        }
                    });
                break;

            case "hr":
                elements.Add(new HorizontalRuleElement());
                break;

            case "dl":
                ParseDefinitionList(element, elements);
                break;

            case "figure":
                foreach (var child in element.ChildNodes)
                {
                    if (child is IElement childEl &&
                        childEl.TagName.Equals("figcaption", StringComparison.OrdinalIgnoreCase))
                    {
                        var captionRuns = ParseInlineElements(
                            childEl,
                            DefaultRunProps() with
                            {
                                FontSizePoints = defaultFontSizePoints,
                                Italic = true
                            });
                        elements.Add(
                            new ParagraphElement
                            {
                                Runs = captionRuns.Count > 0
                                    ? captionRuns
                                    :
                                    [
                                        new()
                                        {
                                            Text = "",
                                            Properties = DefaultRunProps() with
                                            {
                                                FontSizePoints = defaultFontSizePoints,
                                                Italic = true
                                            }
                                        }
                                    ],
                                Properties = BlockProperties with
                                {
                                    SpacingAfterPoints = 8
                                }
                            });
                    }
                    else
                    {
                        ParseNode(child, elements);
                    }
                }

                break;

            case "figcaption":
                var figRuns = ParseInlineElements(
                    element,
                    DefaultRunProps() with
                    {
                        FontSizePoints = defaultFontSizePoints,
                        Italic = true
                    });
                elements.Add(
                    new ParagraphElement
                    {
                        Runs = figRuns.Count > 0
                            ? figRuns
                            :
                            [
                                new()
                                {
                                    Text = "",
                                    Properties = DefaultRunProps() with
                                    {
                                        FontSizePoints = defaultFontSizePoints,
                                        Italic = true
                                    }
                                }
                            ],
                        Properties = BlockProperties with
                        {
                            SpacingAfterPoints = 8
                        }
                    });
                break;

            case "img":
                var imgElement = ParseImgElement(element);
                if (imgElement != null)
                {
                    elements.Add(imgElement);
                }

                break;

            case "div":
            case "section":
            case "article":
            case "main":
            case "header":
            case "footer":
            case "nav":
            case "aside":
                // Container elements - process children
                ParseContainer(element, elements);
                break;

            default:
                // For other elements, try to extract content
                if (!string.IsNullOrWhiteSpace(element.TextContent))
                {
                    var defaultPara = CreateParagraph(element, defaultFontSizePoints, false);
                    elements.Add(defaultPara);
                }

                break;
        }
    }

    static bool IsEmptyParagraph(IElement element)
    {
        if (element.QuerySelector("img, br") != null)
        {
            return false;
        }

        foreach (var ch in element.TextContent)
        {
            // Only ordinary inter-word whitespace is ignorable; U+00A0 (&nbsp;) and anything
            // else is content.
            if (ch is not (' ' or '\t' or '\r' or '\n'))
            {
                return false;
            }
        }

        return true;
    }

    void ParseContainer(IElement element, List<DocumentElement> elements)
    {
        var style = ParseInlineStyle(element);
        if (style == null ||
            (style.BackgroundColor == null &&
             style.Borders == null &&
             style.MarginTopPoints == null &&
             style.MarginBottomPoints == null))
        {
            ParseNodes(element.ChildNodes, elements);
            return;
        }

        // A container carrying its own background-color (e.g. <div style="background-color:#E0E0E0">)
        // is paragraph shading in Word — a full-width band behind everything it wraps — and a
        // container border/padding is Word's w:divBdr, rendered exactly like a w:pBdr around the
        // div's paragraphs (probed 2026-08-24: an amplified bordered div and an identically
        // bordered <p> render pixel-identical boxes, and a two-paragraph div gets ONE contiguous
        // box). Morph has no block-box model, so push the fill and the box onto each child
        // paragraph that doesn't declare its own; identical border records then group into a
        // single box through SharesBorderGroupWith. The div's vertical margins are space outside
        // the box: spacing before on the first paragraph, after on the last.
        var children = new List<DocumentElement>();
        ParseNodes(element.ChildNodes, children);
        var lastParagraph = children.OfType<ParagraphElement>().LastOrDefault();
        var seenFirstParagraph = false;
        foreach (var child in children)
        {
            if (child is not ParagraphElement para)
            {
                elements.Add(child);
                continue;
            }

            var props = para.Properties;
            if (style.BackgroundColor != null &&
                props.BackgroundColorHex == null)
            {
                props = props with
                {
                    BackgroundColorHex = style.BackgroundColor
                };
            }

            if (style.Borders != null &&
                props.Borders == null)
            {
                props = props with
                {
                    Borders = style.Borders,
                    BorderTopSpacePoints = style.BorderTopSpacePoints,
                    BorderBottomSpacePoints = style.BorderBottomSpacePoints,
                    BorderLeftSpacePoints = style.BorderLeftSpacePoints,
                    BorderRightSpacePoints = style.BorderRightSpacePoints
                };
            }

            var declaredTop = declaredTopMargins.Remove(para);
            var declaredBottom = declaredBottomMargins.Remove(para, out var bottomValue);
            if (!seenFirstParagraph)
            {
                seenFirstParagraph = true;
                if (style.MarginTopPoints is { } marginTop)
                {
                    props = props with
                    {
                        SpacingBeforePoints = marginTop
                    };
                    declaredTop = true;
                }
            }

            if (ReferenceEquals(para, lastParagraph) &&
                style.MarginBottomPoints is { } marginBottom)
            {
                props = props with
                {
                    SpacingAfterPoints = marginBottom
                };
                declaredBottom = true;
                bottomValue = marginBottom;
            }

            var clone = new ParagraphElement
            {
                Runs = para.Runs,
                Properties = props,
                IsAnchorOnlyMark = para.IsAnchorOnlyMark,
                IsSectionBreakMark = para.IsSectionBreakMark,
                IsCollapsedCellMark = para.IsCollapsedCellMark
            };
            if (declaredTop)
            {
                declaredTopMargins.Add(clone);
            }

            if (declaredBottom)
            {
                declaredBottomMargins[clone] = bottomValue;
            }

            elements.Add(clone);
        }
    }

    ParagraphElement CreateParagraph(IElement element, double fontSize, bool bold, InlineStyle? style = null, string? styleId = null)
    {
        // Base run props: the heading size/bold, then the block element's OWN inline character
        // styles (font-size, font-family, font-weight/style, text-decoration, color) applied on
        // top — <p style="font-size:18pt"> is a block element, so those declarations never reach
        // the character path that only fires for <span>/<font>. Its background-color becomes
        // full-width paragraph shading below, so it is cleared here to avoid a redundant
        // glyph-tight highlight painted on top of the band.
        var baseProps = ParseSpanStyle(
                element,
                DefaultRunProps() with
                {
                    FontSizePoints = fontSize,
                    Bold = bold || defaults.Text.Bold
                }) with
            {
                BackgroundColorHex = null
            };

        var runs = ParseInlineElements(element, baseProps);

        var paragraph = new ParagraphElement
        {
            Runs = runs.Count > 0
                ? runs
                :
                [
                    new()
                    {
                        Text = "",
                        Properties = baseProps
                    }
                ],
            Properties = new()
            {
                Alignment = style?.Alignment ?? TextAlignment.Left,
                // Word's AltChunk HTML import spaces block paragraphs ~14pt apart (measured
                // <p> pitch ≈ 57px at 150 DPI vs a ~29px line box); 8pt packed them ~6pt too
                // tight, so every band/line drifted up the page. Headings take the same 14pt: a
                // probe of every heading level against paragraphs and against each other set every
                // gap 14pt (±1pt of whole-pixel line metrics) below the line before; the 12pt
                // headings had here left each heading's successor ~1.8pt high
                // (_probe_htmlheadings, 2026-10-30). A declared vertical margin replaces the default outright (`margin: 0` packs
                // paragraphs tight, exactly as Word's import zeroes their w:spacing).
                SpacingBeforePoints = style?.MarginTopPoints ?? 0,
                SpacingAfterPoints = style?.MarginBottomPoints ?? 14,
                FirstLineIndentPoints = style?.TextIndent ?? 0,
                LeftIndentPoints = style?.MarginLeftPoints ?? 0,
                RightIndentPoints = style?.MarginRightPoints ?? 0,
                // Single spacing: Word's two-line HTML paragraph sets its baselines 13.8pt apart,
                // 12pt Times New Roman's own line (_probe_htmlsize).
                LineSpacingMultiplier = style?.LineHeight ?? 1.0,
                BackgroundColorHex = style?.BackgroundColor,
                Borders = style?.Borders,
                BorderTopSpacePoints = style?.BorderTopSpacePoints ?? 0,
                BorderBottomSpacePoints = style?.BorderBottomSpacePoints ?? 0,
                BorderLeftSpacePoints = style?.BorderLeftSpacePoints ?? 0,
                BorderRightSpacePoints = style?.BorderRightSpacePoints ?? 0,
                StyleId = styleId
            }
        };

        if (style?.MarginBottomPoints is { } declaredBottom)
        {
            declaredBottomMargins[paragraph] = declaredBottom;
        }

        if (style?.MarginTopPoints != null)
        {
            declaredTopMargins.Add(paragraph);
        }

        return paragraph;
    }

    static List<Run> ParseInlineElements(IElement element, RunProperties baseProps)
    {
        var runs = new List<Run>();
        ParseInlineNodes(element.ChildNodes, runs, baseProps);
        TrimEdgeWhitespace(runs);
        return runs;
    }

    /// <summary>Sheds whitespace at the very start and end of a block's inline content — source
    /// indentation like <c>&lt;p style="…"&gt;\n    text\n&lt;/p&gt;</c>, which neither a browser
    /// nor Word renders. The literal newlines otherwise become soft line breaks and each takes a
    /// line box (a bordered box grew two blank lines taller than Word's). INTERNAL whitespace is
    /// deliberately untouched — see docs/html-import.md.</summary>
    static void TrimEdgeWhitespace(List<Run> runs)
    {
        while (runs.Count > 0 &&
               runs[0] is {InlineImageData: null, InlineShapeGroup: null, IsTab: false} first)
        {
            var trimmed = first.Text.TrimStart(' ', '\t', '\r', '\n');
            if (trimmed.Length == first.Text.Length)
            {
                break;
            }

            if (trimmed.Length == 0)
            {
                runs.RemoveAt(0);
                continue;
            }

            runs[0] = first.WithText(trimmed);
            break;
        }

        while (runs.Count > 0 &&
               runs[^1] is {InlineImageData: null, InlineShapeGroup: null, IsTab: false} last)
        {
            var trimmed = last.Text.TrimEnd(' ', '\t', '\r', '\n');
            if (trimmed.Length == last.Text.Length)
            {
                break;
            }

            if (trimmed.Length == 0)
            {
                runs.RemoveAt(runs.Count - 1);
                continue;
            }

            runs[^1] = last.WithText(trimmed);
            break;
        }
    }

    static void ParseInlineNodes(INodeList nodes, List<Run> runs, RunProperties props)
    {
        foreach (var node in nodes)
        {
            switch (node)
            {
                case IText textNode:
                    var text = PreservesWhitespace(textNode)
                        ? textNode.TextContent
                        : CollapseWhitespace(textNode.TextContent, runs);
                    if (!string.IsNullOrEmpty(text))
                    {
                        runs.Add(
                            new()
                            {
                                Text = text,
                                Properties = props
                            });
                    }

                    break;

                case IElement element:
                    ParseInlineElement(element, runs, props);
                    break;
            }
        }
    }

    /// <summary>
    /// HTML's own whitespace rule for running text: any run of spaces, tabs and line ends is ONE
    /// space, and none at all where the text before it already ended in one. The source's line
    /// ends are how the markup was typed, not breaks in the paragraph — Word and every browser set
    /// two words typed on two source lines as two words on one line. Left in, each line end became
    /// a break of its own, and html_complex's two-line intro (typed over three source lines) took
    /// three.
    /// </summary>
    static string CollapseWhitespace(string text, List<Run> runs)
    {
        // A text node that follows one ending in a space opens after that space.
        var afterSpace = runs.Count > 0 &&
                         runs[^1] is {InlineImageData: null, InlineShapeGroup: null, IsTab: false, Text.Length: > 0} previous &&
                         previous.Text[^1] == ' ';
        var builder = new StringBuilder(text.Length);
        foreach (var character in text)
        {
            if (character is ' ' or '\t' or '\r' or '\n' or '\f')
            {
                if (!afterSpace)
                {
                    builder.Append(' ');
                }

                afterSpace = true;
                continue;
            }

            builder.Append(character);
            afterSpace = false;
        }

        return builder.ToString();
    }

    /// <summary>Whether a text node stands inside an element that keeps its whitespace as typed.</summary>
    static bool PreservesWhitespace(INode node)
    {
        for (var parent = node.ParentElement; parent != null; parent = parent.ParentElement)
        {
            if (parent.LocalName is "pre" or "textarea" or "listing" or "xmp")
            {
                return true;
            }

            var style = parent.GetAttribute("style");
            if (style != null &&
                style.Contains("white-space", StringComparison.OrdinalIgnoreCase))
            {
                return style.Contains("pre", StringComparison.OrdinalIgnoreCase);
            }
        }

        return false;
    }

    static void ParseInlineElement(IElement element, List<Run> runs, RunProperties props)
    {
        switch (element.LocalName)
        {
            case "b":
            case "strong":
                ParseInlineNodes(element.ChildNodes, runs, props with
                {
                    Bold = true
                });
                break;

            case "i":
            case "em":
                ParseInlineNodes(element.ChildNodes, runs, props with
                {
                    Italic = true
                });
                break;

            case "u":
                ParseInlineNodes(element.ChildNodes, runs, props with
                {
                    Underline = true
                });
                break;

            case "s":
            case "strike":
            case "del":
                ParseInlineNodes(element.ChildNodes, runs, props with
                {
                    Strikethrough = true
                });
                break;

            case "font":
                var fontProps = ParseFontElement(element, props);
                ParseInlineNodes(element.ChildNodes, runs, fontProps);
                break;

            case "span":
                var spanProps = ParseSpanStyle(element, props);
                ParseInlineNodes(element.ChildNodes, runs, spanProps);
                break;

            case "a":
                var firstLinked = runs.Count;
                ParseInlineNodes(element.ChildNodes, runs, AnchorLook(element, props));
                if (LinkTarget(element) is { } target)
                {
                    for (var index = firstLinked; index < runs.Count; index++)
                    {
                        runs[index] = runs[index].WithHyperlink(target);
                    }
                }

                break;

            case "br":
                runs.Add(
                    new()
                    {
                        Text = "\n",
                        Properties = props
                    });
                break;

            case "sub":
            case "sup":
                // Render sub/sup as smaller text
                ParseInlineNodes(
                    element.ChildNodes,
                    runs,
                    props with
                    {
                        FontSizePoints = props.FontSizePoints * 0.7
                    });
                break;

            case "mark":
                ParseInlineNodes(
                    element.ChildNodes,
                    runs,
                    props with
                    {
                        BackgroundColorHex = "FFFF00"
                    });
                break;

            case "small":
                ParseInlineNodes(
                    element.ChildNodes,
                    runs,
                    props with
                    {
                        FontSizePoints = props.FontSizePoints * 0.8
                    });
                break;

            case "code":
                ParseInlineNodes(
                    element.ChildNodes,
                    runs,
                    props with
                    {
                        FontFamily = "Courier New"
                    });
                break;

            case "img":
                var (imgData, imgContentType) = ParseDataUri(element.GetAttribute("src") ?? "");
                if (imgData != null)
                {
                    var (imgWidth, imgHeight) = ImageSize(element, imgData);
                    runs.Add(
                        new()
                        {
                            Text = "",
                            Properties = props,
                            InlineImageData = imgData,
                            InlineImageWidthPoints = imgWidth,
                            InlineImageHeightPoints = imgHeight,
                            InlineImageContentType = imgContentType
                        });
                }

                break;

            default:
                // Process children for unknown inline elements
                ParseInlineNodes(element.ChildNodes, runs, props);
                break;
        }
    }

    // A link is blue and underlined whatever is around it, and its own style is over that, as in Word's
    // import (2026-12-24: a red span's link is blue, one whose style is green and undecorated is that). An
    // <a> that goes nowhere, the target of a link, is text.
    static RunProperties AnchorLook(IElement anchor, RunProperties outer)
    {
        if (!anchor.HasAttribute("href"))
        {
            return ParseSpanStyle(anchor, outer);
        }

        var look = ParseSpanStyle(
            anchor,
            outer with
            {
                ColorHex = "0000FF",
                Underline = true
            });
        if (anchor.GetAttribute("style") is { } style &&
            ParseStyleAttribute(style).TryGetValue("text-decoration", out var decoration) &&
            decoration.Contains("none", StringComparison.OrdinalIgnoreCase))
        {
            return look with
            {
                Underline = outer.Underline
            };
        }

        return look;
    }

    // Where a link goes, null for one the exporters would not write (javascript: and the like). White space
    // around an address is not of it.
    static string? LinkTarget(IElement anchor)
    {
        var address = anchor.GetAttribute("href")?.Trim();
        if (string.IsNullOrEmpty(address) ||
            !DocumentExportHelpers.IsSafeLink(address))
        {
            return null;
        }

        return address;
    }

    static RunProperties ParseFontElement(IElement element, RunProperties baseProps)
    {
        var props = baseProps;

        var face = element.GetAttribute("face");
        if (!string.IsNullOrEmpty(face))
        {
            props = props with
            {
                FontFamily = face
            };
        }

        var color = element.GetAttribute("color");
        if (!string.IsNullOrEmpty(color))
        {
            props = props with
            {
                ColorHex = NormalizeColor(color)
            };
        }

        var size = element.GetAttribute("size");
        if (!string.IsNullOrEmpty(size) &&
            int.TryParse(size, out var sizeValue))
        {
            double[] fontSizes = [8, 10, 12, 14, 18, 24, 36];
            var idx = Math.Clamp(sizeValue - 1, 0, 6);
            props = props with
            {
                FontSizePoints = fontSizes[idx]
            };
        }

        return props;
    }

    static RunProperties ParseSpanStyle(IElement element, RunProperties baseProps)
    {
        var style = element.GetAttribute("style");
        if (string.IsNullOrEmpty(style))
        {
            return baseProps;
        }

        return ApplyStyleToRunProps(style, baseProps);
    }

    // CSS font-family is a comma-separated fallback list whose names may be quoted, e.g.
    // 'Times New Roman', serif. Take the first family and strip the quotes — handing the whole
    // list to the font loader throws (it treats "Times New Roman', serif" as one missing name).
    static string FirstFontFamily(string value)
    {
        var first = value.AsSpan();
        var comma = first.IndexOf(',');
        if (comma >= 0)
        {
            first = first[..comma];
        }

        return first.Trim().Trim("'\"").Trim().ToString();
    }

    static RunProperties ApplyStyleToRunProps(string style, RunProperties props)
    {
        var styles = ParseStyleAttribute(style);

        if (styles.TryGetValue("color", out var color))
        {
            props = props with
            {
                ColorHex = NormalizeColor(color)
            };
        }

        if (styles.TryGetValue("font-family", out var fontFamily))
        {
            props = props with
            {
                FontFamily = FirstFontFamily(fontFamily)
            };
        }

        if (styles.TryGetValue("font-size", out var fontSize))
        {
            if (TryParseCssDimension(fontSize, out var size))
            {
                props = props with
                {
                    FontSizePoints = size
                };
            }
        }

        if (styles.TryGetValue("font-weight", out var fontWeight))
        {
            if (fontWeight.Contains("bold", StringComparison.OrdinalIgnoreCase) || fontWeight == "700")
            {
                props = props with
                {
                    Bold = true
                };
            }
        }

        if (styles.TryGetValue("font-style", out var fontStyle))
        {
            if (fontStyle.Contains("italic", StringComparison.OrdinalIgnoreCase))
            {
                props = props with
                {
                    Italic = true
                };
            }
        }

        if (styles.TryGetValue("text-decoration", out var textDecoration))
        {
            if (textDecoration.Contains("underline", StringComparison.OrdinalIgnoreCase))
            {
                props = props with
                {
                    Underline = true
                };
            }

            if (textDecoration.Contains("line-through", StringComparison.OrdinalIgnoreCase))
            {
                props = props with
                {
                    Strikethrough = true
                };
            }
        }

        if (styles.TryGetValue("background-color", out var bgColor))
        {
            props = props with
            {
                BackgroundColorHex = NormalizeColor(bgColor)
            };
        }

        return props;
    }

    static InlineStyle? ParseInlineStyle(IElement element)
    {
        var style = element.GetAttribute("style");
        if (string.IsNullOrEmpty(style))
        {
            return null;
        }

        var styles = ParseStyleAttribute(style);
        var result = new InlineStyle();

        if (styles.TryGetValue("text-align", out var textAlign))
        {
            result.Alignment = textAlign.ToLowerInvariant() switch
            {
                "center" => TextAlignment.Center,
                "right" => TextAlignment.Right,
                "justify" => TextAlignment.Justify,
                _ => TextAlignment.Left
            };
        }

        if (styles.TryGetValue("color", out var color))
        {
            result.Color = NormalizeColor(color);
        }

        // A block element's background-color (e.g. <p style="background-color:#FFFFCC">) is
        // Word's paragraph shading (w:shd) — a full-width band behind the whole paragraph, not
        // the glyph-tight run highlight a <span> background produces.
        if (styles.TryGetValue("background-color", out var backgroundColor))
        {
            result.BackgroundColor = NormalizeColor(backgroundColor);
        }

        if (styles.TryGetValue("text-indent", out var textIndent))
        {
            if (TryParseCssDimension(textIndent, out var indentValue))
            {
                result.TextIndent = indentValue;
            }
        }

        // Margins map exactly as Word imports them (probed by round-tripping a fixture through
        // Word, 2026-08-24: `margin: 60px` → w:ind left/right 900tw plus w:spacing before/after
        // 900tw): the horizontal margins indent the paragraph at the 0.75pt/px rule the image and
        // width attributes use — a 50px left margin renders 37.5pt in (measured 78px at 150 DPI) —
        // and the vertical margins become spacing before/after, replacing the NormalWeb-style
        // defaults only where declared.
        var margins = ParseCssBoxLengths(styles, "margin");
        result.MarginLeftPoints = margins.Left;
        result.MarginRightPoints = margins.Right;
        result.MarginTopPoints = margins.Top;
        result.MarginBottomPoints = margins.Bottom;

        // The border box, following Word's own HTML import (probed the same way): the box is the
        // w:pBdr model — the text stays at the margin and each border outdents by its space +
        // width — with the CSS padding becoming each bordered edge's w:space in whole points
        // (20px → w:space 15, 5px → 4). Padding on a borderless edge is dropped entirely: Word
        // renders a padded, borderless <p> or <div> as a plain unpadded band.
        var top = default(BorderEdge);
        var right = default(BorderEdge);
        var bottom = default(BorderEdge);
        var left = default(BorderEdge);
        if (styles.TryGetValue("border", out var borderShorthand))
        {
            top = right = bottom = left = ParseCssBorderEdge(borderShorthand);
        }

        if (styles.TryGetValue("border-top", out var borderTop))
        {
            top = ParseCssBorderEdge(borderTop);
        }

        if (styles.TryGetValue("border-right", out var borderRight))
        {
            right = ParseCssBorderEdge(borderRight);
        }

        if (styles.TryGetValue("border-bottom", out var borderBottom))
        {
            bottom = ParseCssBorderEdge(borderBottom);
        }

        if (styles.TryGetValue("border-left", out var borderLeft))
        {
            left = ParseCssBorderEdge(borderLeft);
        }

        if (top != null || right != null || bottom != null || left != null)
        {
            result.Borders = new()
            {
                Top = top ?? BorderEdge.None,
                Right = right ?? BorderEdge.None,
                Bottom = bottom ?? BorderEdge.None,
                Left = left ?? BorderEdge.None
            };

            var padding = ParseCssBoxLengths(styles, "padding");
            if (top != null &&
                padding.Top is { } paddingTop)
            {
                result.BorderTopSpacePoints = Math.Round(paddingTop);
            }

            if (right != null &&
                padding.Right is { } paddingRight)
            {
                result.BorderRightSpacePoints = Math.Round(paddingRight);
            }

            if (bottom != null &&
                padding.Bottom is { } paddingBottom)
            {
                result.BorderBottomSpacePoints = Math.Round(paddingBottom);
            }

            if (left != null &&
                padding.Left is { } paddingLeft)
            {
                result.BorderLeftSpacePoints = Math.Round(paddingLeft);
            }
        }

        if (styles.TryGetValue("line-height", out var lineHeight))
        {
            if (TryParseCssDimension(lineHeight, out var lhValue))
            {
                result.LineHeight = lhValue;
            }
        }

        return result;
    }

    internal static Dictionary<string, string> ParseStyleAttribute(string style)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var remaining = style.AsSpan();

        while (!remaining.IsEmpty)
        {
            CharSpan declaration;
            var semicolon = remaining.IndexOf(';');
            if (semicolon < 0)
            {
                declaration = remaining;
                remaining = default;
            }
            else
            {
                declaration = remaining[..semicolon];
                remaining = remaining[(semicolon + 1)..];
            }

            var colonIndex = declaration.IndexOf(':');
            if (colonIndex > 0)
            {
                var property = declaration[..colonIndex].Trim();
                var value = declaration[(colonIndex + 1)..].Trim();
                result[property.ToString()] = value.ToString();
            }
        }

        return result;
    }

    // Word closes a top-level list block with the ordinary block-paragraph gap: the item pitch is
    // the bare line box (items carry NO after-spacing — measured 30.5px/row at 150 DPI against the
    // line's own ~30px, where a 4pt item spacing overshot to 38.5), and only the LAST item of the
    // outermost list carries the 14pt block pitch, giving the ~42px gap the reference shows before
    // whatever follows. A nested list's last item gets nothing — the pitch runs uniform straight
    // through every nesting level (html_nested_lists' six items land on one 30.5px grid).
    static void EndListBlock(List<DocumentElement> elements, int firstItemIndex)
    {
        if (elements.Count <= firstItemIndex ||
            elements[^1] is not ParagraphElement {Properties.Numbering: not null} lastItem)
        {
            return;
        }

        elements[^1] = new ParagraphElement
        {
            Runs = lastItem.Runs,
            Properties = lastItem.Properties with
            {
                SpacingAfterPoints = 14
            },
            IsAnchorOnlyMark = lastItem.IsAnchorOnlyMark,
            IsCollapsedCellMark = lastItem.IsCollapsedCellMark
        };
    }

    void ParseList(IElement listElement, List<DocumentElement> elements, int level = 0)
    {
        foreach (var child in listElement.Children)
        {
            if (!child.TagName.Equals("li", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var (itemText, nestedList) = SplitListItem(child);
            if (!string.IsNullOrEmpty(itemText))
            {
                // Word's own HTML import cycles three bullet glyphs by depth \u2014 filled round, open
                // round, filled square \u2014 and repeats from there. Stopping at the open bullet drew
                // html_nested_lists' third level (Item 1.2.1 / 1.2.2) as hollow circles where Word
                // shows small filled squares.
                elements.Add(ListItemParagraph(itemText, BulletForLevel(level), level));
            }

            if (nestedList != null)
            {
                ParseNestedList(nestedList, elements, level + 1);
            }
        }
    }

    // •  U+2022 filled round, ◦ U+25E6 open round, ▪ U+25AA filled square — Word's HTML-import
    // bullet cycle, repeating every three levels.
    static string BulletForLevel(int level) => (level % 3) switch
    {
        0 => "•",
        1 => "◦",
        _ => "▪"
    };

    void ParseOrderedList(IElement listElement, List<DocumentElement> elements, int level = 0)
    {
        // <ol start="5"> shifts the first ordinal; absent or invalid values start at 1.
        var number = 1;
        if (int.TryParse(listElement.GetAttribute("start"), out var start))
        {
            number = start;
        }

        foreach (var child in listElement.Children)
        {
            if (!child.TagName.Equals("li", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var (itemText, nestedList) = SplitListItem(child);
            if (!string.IsNullOrEmpty(itemText))
            {
                elements.Add(ListItemParagraph(itemText, $"{number}.", level));
                number++;
            }

            if (nestedList != null)
            {
                ParseNestedList(nestedList, elements, level + 1);
            }
        }
    }

    void ParseNestedList(IElement nestedList, List<DocumentElement> elements, int level)
    {
        if (nestedList.TagName.Equals("ul", StringComparison.OrdinalIgnoreCase))
        {
            ParseList(nestedList, elements, level);
        }
        else
        {
            ParseOrderedList(nestedList, elements, level);
        }
    }

    /// <summary>
    /// Splits an <c>&lt;li&gt;</c> into its own text and the trailing nested list element (if
    /// any), so nested <c>&lt;ul&gt;</c>/<c>&lt;ol&gt;</c> content becomes child items instead
    /// of being flattened into the parent item's text.
    /// </summary>
    static (string Text, IElement? NestedList) SplitListItem(IElement listItem)
    {
        var textContent = new List<string>();
        IElement? nestedList = null;

        foreach (var node in listItem.ChildNodes)
        {
            if (node is IElement childElement &&
                (childElement.TagName.Equals("ul", StringComparison.OrdinalIgnoreCase) ||
                 childElement.TagName.Equals("ol", StringComparison.OrdinalIgnoreCase)))
            {
                nestedList = childElement;
            }
            else
            {
                if (node.TextContent.TryTrim(out var text))
                {
                    textContent.Add(text);
                }
            }
        }

        return (string.Join(' ', textContent), nestedList);
    }

    /// <summary>
    /// A list-item paragraph with real <see cref="NumberingInfo"/> \u2014 marker text, w:ilvl-style
    /// level and Word's standard list geometry (text at 36pt per level, marker hanging 18pt to
    /// its left). Modelling the marker as numbering rather than baking it into the run text lets
    /// the HTML/Markdown exporters reconstruct genuine lists and matches how Word itself imports
    /// HTML list content.
    /// </summary>
    ParagraphElement ListItemParagraph(string text, string marker, int level)
    {
        var textIndent = 36 * (level + 1);
        const double hangingIndent = 18;
        return new()
        {
            Runs =
            [
                new()
                {
                    Text = text,
                    Properties = defaults.ListItem
                }
            ],
            Properties = BlockProperties with
            {
                LeftIndentPoints = textIndent,
                HangingIndentPoints = hangingIndent,
                // Zero, not a small value: Word's imported list rows measure the bare line box
                // (30.5px at 150 DPI) — see EndListBlock for the block-closing gap.
                SpacingAfterPoints = 0,
                Numbering = new()
                {
                    Text = marker,
                    Level = level,
                    IndentPoints = textIndent,
                    HangingIndentPoints = hangingIndent
                }
            }
        };
    }

    TableElement? ParseTable(IElement tableElement)
    {
        var rows = new List<TableRow>();

        // Parse table-level cellpadding. The attribute counts CSS PIXELS, like the img width and
        // height attributes, so it converts at 0.75 the same way — read as points it inset cell
        // text by a third too much (cellpadding=15 measured 33px against Word's 27 at 150 DPI).
        // Applied below, once it is known whether the table fills its container.
        CellSpacing? defaultCellPadding = null;
        double? cellPaddingPixels = null;
        var cellpadding = tableElement.GetAttribute("cellpadding");
        if (!string.IsNullOrEmpty(cellpadding) &&
            double.TryParse(cellpadding, out var padding))
        {
            cellPaddingPixels = padding;
            defaultCellPadding = new(padding);
        }

        // No border attribute means NO rules — an HTML table is borderless unless it asks for
        // borders, and Word honours that. Probed with a filled table carrying no `border`: the cell
        // fills render with the usual cellspacing gaps between them and not one rule is drawn,
        // grey or otherwise. Defaulting to CellBorders.All drew an outer box around every
        // borderless HTML table (`html_table`).
        var defaultBorders = new CellBorders();
        var borderWidthPoints = 0.0;
        var hasBorderAttribute = false;
        var borderAttribute = tableElement.GetAttribute("border");
        if (!string.IsNullOrEmpty(borderAttribute) &&
            double.TryParse(borderAttribute, out var borderWidth))
        {
            if (borderWidth > 0)
            {
                var borderPt = borderWidth * pixelsToPoints;
                borderWidthPoints = borderPt;
                hasBorderAttribute = true;
                var edge = new BorderEdge
                {
                    IsVisible = true,
                    WidthPoints = borderPt,
                    ColorHex = htmlTableBorderColor
                };
                defaultBorders = new()
                {
                    Top = edge,
                    Right = edge,
                    Bottom = edge,
                    Left = edge
                };
            }
            else
            {
                defaultBorders = new();
            }
        }

        // HTML cellspacing (HTML4 §11.3.3, default 2 CSS px) is the visible gap between cell
        // boxes. Word's import maps it onto the DETACHED border model, where the stored
        // w:tblCellSpacing is HALF the gap (every drawn gap is 2 × spacing). Probed with the
        // `border` amplified to 8px and cellspacing at absent/0/12 (`_probe_htmlborders`,
        // measured at 150 DPI): a colored header row renders as SEPARATE per-cell boxes —
        // fills split by a white gap of exactly the cellspacing (3 device px at the default,
        // 18 at cellspacing=12) — with every cell carrying its own 1-CSS-px grey rule on all
        // four edges, while the `border` attribute's width draws only on the table FRAME.
        // `border-collapse: collapse` (or cellspacing=0) collapses the boxes: the fills abut
        // and the rules become shared inside edges.
        var cellSpacingPixels = 2.0;
        var cellSpacingDeclared = false;
        var cellspacingAttribute = tableElement.GetAttribute("cellspacing");
        if (!string.IsNullOrEmpty(cellspacingAttribute) &&
            double.TryParse(cellspacingAttribute, out var spacingPx))
        {
            cellSpacingPixels = Math.Max(0, spacingPx);
            cellSpacingDeclared = true;
        }

        // Parse table-level style for padding, border and width CSS
        double? preferredWidthPoints = null;
        var fillContainer = false;
        var tableStyle = tableElement.GetAttribute("style");
        if (!string.IsNullOrEmpty(tableStyle))
        {
            var tableStyles = ParseStyleAttribute(tableStyle);
            var tablePadding = ParseCssSpacing(tableStyles, "padding");
            if (tablePadding != null)
            {
                defaultCellPadding = tablePadding;
            }

            if (tableStyles.TryGetValue("border", out var cssBorder))
            {
                var parsed = ParseCssBorderShorthand(cssBorder);
                if (parsed != null)
                {
                    defaultBorders = parsed;
                    borderWidthPoints = parsed.Left.WidthPoints;
                }
            }

            if (tableStyles.TryGetValue("border-collapse", out var borderCollapse) &&
                borderCollapse.AsSpan().Trim().Equals("collapse", StringComparison.OrdinalIgnoreCase))
            {
                cellSpacingPixels = 0;
            }

            // width: 100% fills the container (drives the autofit scale-up); a px/pt width
            // becomes the preferred width. Fractional percentages have no table-level model
            // slot, so any near-full percentage maps to fill-the-container.
            if (tableStyles.TryGetValue("width", out var cssWidth))
            {
                var widthValue = cssWidth.AsSpan().Trim();
                if (widthValue.EndsWith('%'))
                {
                    if (double.TryParse(widthValue[..^1], out var percent) &&
                        percent >= 99)
                    {
                        fillContainer = true;
                    }
                }
                else if (TryParseCssLengthToPoints(widthValue, out var widthPoints))
                {
                    preferredWidthPoints = widthPoints;
                }
            }
        }

        // The per-cell chrome of a `border` table (probe above): with detached spacing every
        // cell is its own box ruled 1 CSS px grey on all four edges; collapsed, the same rule
        // becomes the shared inside edges instead. CSS-shorthand borders keep the old
        // frame-only footing — the probe covered the attribute form.
        var cellRule = new BorderEdge
        {
            IsVisible = true,
            WidthPoints = pixelsToPoints,
            ColorHex = htmlTableBorderColor
        };
        var cellBoxBorders = hasBorderAttribute &&
                             cellSpacingPixels > 0
            ? new CellBorders
            {
                Top = cellRule,
                Right = cellRule,
                Bottom = cellRule,
                Left = cellRule
            }
            : null;
        var insideRule = hasBorderAttribute &&
                         cellSpacingPixels <= 0
            ? cellRule
            : null;

        // A table framed by CSS keeps the room of that rule round each detached cell
        // (DetachedCellRule) but draws none: html_css_margin_padding's `border: 1px solid` table
        // stands 127px at 150 dpi in Word, its cell's padding, spacing and a 1 CSS px rule each
        // side, with no box round the cell. Left to the detached cascade the cells drew the frame.
        var frameOnlyCellBorders = !hasBorderAttribute &&
                                   cellSpacingPixels > 0 &&
                                   defaultBorders.HasAnyBorder
            ? new CellBorders()
            : null;

        // Track active rowspans: column index -> remaining rows
        var activeRowspans = new Dictionary<int, int>();

        // The first row's first cell's own left padding, which the table hangs into the margin by.
        double? firstCellPaddingLeft = null;
        var firstRow = true;

        // A side of the table's padding before its CSS is known: the attribute's pixels, or HTML's
        // default of 1px, which converts at its own rate (see the default below the rows).
        double PaddingPoints()
        {
            if (cellPaddingPixels is { } declaredPixels)
            {
                return declaredPixels * tableAttributePixelsToPoints;
            }

            return pixelsToPoints;
        }

        foreach (var tr in DirectRows(tableElement))
        {
            var cells = new List<TableCell>();
            List<List<DocumentElement>> rowContents = [];
            var rowMarginBottom = 0.0;
            var newRowspans = new Dictionary<int, int>();
            var colIndex = 0;

            // Row-level style cascades onto the row's cells: <tr style="background-color: ...;
            // color: ..."> is how HTML tables paint header fills and zebra striping.
            string? rowBackgroundColor = null;
            string? rowTextColor = null;

            // A cell stands its text where its own vertical-align or valign says, else where its row's
            // does, else in the middle, as a browser does: Word's import keeps all three
            // (_probe_valign, 2026-11-01, beside a six-line cell — "baseline" stands at the top). A row
            // is at least as tall as a height on it or on any of its cells, a CSS one at 0.75pt a
            // pixel and the attribute at the table attributes' 0.6 (_probe_rowheight2: a cell's fill
            // stood 76.3 and 226.6pt at 100 and 300px through `style`, 61.4 and 181.4pt through
            // `height`). The fill is the height and 1.3pt more, where the engine sets the spacing's
            // gaps inside a row: the row is the height and four of the half-spacings Word keeps.
            var rowVerticalAlignment = VerticalAlignmentOf(tr.GetAttribute("valign"));
            var rowHeight = AttributeHeight(tr);
            var rowStyleAttribute = tr.GetAttribute("style");
            if (!string.IsNullOrEmpty(rowStyleAttribute))
            {
                var rowStyles = ParseStyleAttribute(rowStyleAttribute);
                if (rowStyles.TryGetValue("vertical-align", out var rowAlign))
                {
                    rowVerticalAlignment = VerticalAlignmentOf(rowAlign) ?? rowVerticalAlignment;
                }

                rowHeight = Taller(rowHeight, CssHeight(rowStyles));
                if (rowStyles.TryGetValue("background-color", out var rowBg))
                {
                    rowBackgroundColor = NormalizeColor(rowBg);
                }

                if (rowStyles.TryGetValue("color", out var rowFg))
                {
                    rowTextColor = NormalizeColor(rowFg);
                }
            }

            foreach (var cell in tr.Children)
            {
                if (!cell.TagName.Equals("td", StringComparison.OrdinalIgnoreCase) &&
                    !cell.TagName.Equals("th", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                // Insert Continue cells for active rowspans
                while (activeRowspans.ContainsKey(colIndex))
                {
                    cells.Add(
                        new()
                        {
                            Content = [],
                            Properties = new()
                            {
                                VerticalMerge = VerticalMergeType.Continue
                            }
                        });
                    colIndex++;
                }

                var isHeader = cell.TagName.Equals("th", StringComparison.OrdinalIgnoreCase);

                CellSpacing? cellPadding = null;
                CellBorders? cellCssBorders = null;
                var cellBgColor = rowBackgroundColor;
                var cellTextColor = rowTextColor;
                // A header cell centres its text unless its style says otherwise, as a browser's does:
                // html_table's three <th>s each stand 18px in from where a left-aligned cell starts
                TextAlignment? cellAlignment = isHeader ? TextAlignment.Center : null;
                var cellVerticalAlignment = VerticalAlignmentOf(cell.GetAttribute("valign"));
                rowHeight = Taller(rowHeight, AttributeHeight(cell));
                double? cellWidthPoints = null;
                double? cellWidthFraction = null;
                var cellStyle = cell.GetAttribute("style");
                if (!string.IsNullOrEmpty(cellStyle))
                {
                    var cellStyles = ParseStyleAttribute(cellStyle);
                    // CSS cell padding becomes the cell's margins at 0.75pt a pixel (_probe_pad: 40px of
                    // top padding dropped the text 30pt, 80px 60pt), unlike the table's cellpadding.
                    cellPadding = ParseCssSpacingPoints(cellStyles, "padding");

                    if (firstRow &&
                        cells.Count == 0)
                    {
                        firstCellPaddingLeft = cellPadding?.Left;
                    }

                    // A cell's CSS margin is more of its margins, at 0.75pt a pixel: Word sets the
                    // text in by the margin and the padding together and leaves the cell's box where
                    // its neighbours' are, and a row's cells share the top and bottom as they share
                    // any cell margin (TableLayout.GetEffectivePadding). html_table_cell_margin_css's
                    // `margin: 10px; padding: 5px` cell has its text 25px in from its border at 150
                    // dpi, its `margin-left: 20px` cell 35px, and both cells of its `margin-top: 15px`
                    // row their text 40px under the row's top. Read as a gap outside the border, in
                    // pixels as points, the boxes stood apart and the text 1px in.
                    if (ParseCssSpacingPoints(cellStyles, "margin") is { } margin)
                    {
                        var below = cellPadding ?? defaultCellPadding ?? new CellSpacing(PaddingPoints());
                        cellPadding = below with
                        {
                            Top = below.Top + margin.Top,
                            Right = below.Right + margin.Right,
                            Bottom = below.Bottom + margin.Bottom,
                            Left = below.Left + margin.Left
                        };
                        rowMarginBottom = Math.Max(rowMarginBottom, cellPadding.Bottom);
                    }

                    // A cell's own CSS border becomes its w:tcBorders, overriding the table
                    // chrome for that cell — Word's import maps it with the same width law as
                    // paragraph borders (probed 2026-08-24: 8px → w:sz 48, 2px gray → w:sz 12
                    // color 808080).
                    if (cellStyles.TryGetValue("border", out var cellBorder))
                    {
                        cellCssBorders = ParseCssBorderShorthand(cellBorder);
                    }

                    if (cellStyles.TryGetValue("background-color", out var bg))
                    {
                        cellBgColor = NormalizeColor(bg);
                    }

                    if (cellStyles.TryGetValue("color", out var fg))
                    {
                        cellTextColor = NormalizeColor(fg);
                    }

                    if (cellStyles.TryGetValue("vertical-align", out var verticalAlign))
                    {
                        cellVerticalAlignment = VerticalAlignmentOf(verticalAlign) ?? cellVerticalAlignment;
                    }

                    rowHeight = Taller(rowHeight, CssHeight(cellStyles));

                    if (cellStyles.TryGetValue("text-align", out var textAlign))
                    {
                        cellAlignment = textAlign.ToLowerInvariant() switch
                        {
                            "center" => TextAlignment.Center,
                            "right" => TextAlignment.Right,
                            "justify" => TextAlignment.Justify,
                            _ => TextAlignment.Left
                        };
                    }

                    if (cellStyles.TryGetValue("width", out var cssWidth))
                    {
                        var widthValue = cssWidth.AsSpan().Trim();
                        if (widthValue.EndsWith('%'))
                        {
                            if (double.TryParse(widthValue[..^1], out var percent) &&
                                percent > 0)
                            {
                                cellWidthFraction = percent / 100;
                            }
                        }
                        else if (TryParseCssLengthToPoints(widthValue, out var widthPoints))
                        {
                            cellWidthPoints = widthPoints;
                        }
                    }
                }

                // Legacy <td width="..."> attribute: a bare number is pixels.
                if (cellWidthPoints == null &&
                    cellWidthFraction == null &&
                    cell.GetAttribute("width") is {Length: > 0} widthAttribute)
                {
                    var attributeValue = widthAttribute.AsSpan().Trim();
                    if (attributeValue.EndsWith('%'))
                    {
                        if (double.TryParse(attributeValue[..^1], out var percent) &&
                            percent > 0)
                        {
                            cellWidthFraction = percent / 100;
                        }
                    }
                    else if (double.TryParse(attributeValue, out var widthPx) &&
                             widthPx > 0)
                    {
                        cellWidthPoints = widthPx * 0.75;
                    }
                }

                // A cell's CSS width is its content box, as in a browser: Word adds the cell's side
                // padding to it. html_table_styled's 100px and 200px columns of a 400px table stand
                // 161px and 315px at 150 dpi in Word against 156 and 312 declared, and the flexible
                // third column 146px; taken as the whole cell it ran 156px.
                if (cellWidthPoints is { } contentWidth)
                {
                    cellWidthPoints = contentWidth + (cellPadding != null
                        ? cellPadding.Left + cellPadding.Right
                        : defaultCellPadding != null && cellPaddingPixels == null
                            ? defaultCellPadding.Left + defaultCellPadding.Right
                            : 2 * (fillContainer ? cellPaddingPixels ?? 1 : PaddingPoints()));
                }

                // Handle colspan
                var gridSpan = 1;
                var colspanAttribute = cell.GetAttribute("colspan");
                if (!string.IsNullOrEmpty(colspanAttribute) &&
                    int.TryParse(colspanAttribute, out var cs) &&
                    cs > 1)
                {
                    // Ceiling the span as the DOCX path does: an unbounded colspan flows through
                    // GetColumnCount into float[colCount] allocations, so a crafted value would
                    // exhaust memory. 1000 sits far above any real table.
                    gridSpan = Math.Min(cs, 1000);
                }

                // Handle rowspan
                var verticalMerge = VerticalMergeType.None;
                var rowspanAttribute = cell.GetAttribute("rowspan");
                if (!string.IsNullOrEmpty(rowspanAttribute) &&
                    int.TryParse(rowspanAttribute, out var rs) &&
                    rs > 1)
                {
                    verticalMerge = VerticalMergeType.Restart;
                    newRowspans[colIndex] = rs - 1;
                }

                var cellElements = new List<DocumentElement>();
                rowContents.Add(cellElements);
                var cellRunProperties = defaults.Cell with
                {
                    Bold = isHeader || defaults.Cell.Bold
                };
                if (cellTextColor != null)
                {
                    cellRunProperties = cellRunProperties with
                    {
                        ColorHex = cellTextColor
                    };
                }

                // The cell's own font styling reaches its text: a <td style="font-size:36pt"> sets its
                // text at 36pt in Word (_probe_cellsize). Its background and colour are the cell's own fill and text colour above, not run
                // shading.
                if (cell.GetAttribute("style") is {Length: > 0} fontStyle)
                {
                    var runStyles = ParseStyleAttribute(fontStyle)
                        .Where(_ => _.Key is not ("background" or "background-color" or "color"))
                        .Select(_ => $"{_.Key}:{_.Value}");
                    cellRunProperties = ApplyStyleToRunProps(string.Join(';', runStyles), cellRunProperties);
                }

                // A cell made of <p>s and <div>s is a paragraph to each (_probe_cellblocks, 2026-11-01, at
                // 24pt): a <div> is a cell paragraph as the cell's own text is, and a <p> a body one, in
                // the body's Times New Roman on a single line with its 14pt after — except the last's,
                // as Word's auto spacing stops at the cell's edge (two <p>s: a 69.1pt cell, 41.67pt
                // between baselines; two <div>s: 83.5pt and 42.0). Anything else in the cell is one
                // paragraph, as before.
                var blocks = CellBlocks(cell);
                for (var blockIndex = 0; blockIndex < blocks.Count; blockIndex++)
                {
                    var block = blocks[blockIndex];
                    var isBodyParagraph = block != cell &&
                                          block.TagName.Equals("p", StringComparison.OrdinalIgnoreCase);
                    var blockAlignment = cellAlignment;
                    if (block != cell &&
                        block.GetAttribute("style") is {Length: > 0} blockStyle &&
                        ParseStyleAttribute(blockStyle).TryGetValue("text-align", out var blockTextAlign))
                    {
                        blockAlignment = blockTextAlign.ToLowerInvariant() switch
                        {
                            "center" => TextAlignment.Center,
                            "right" => TextAlignment.Right,
                            "justify" => TextAlignment.Justify,
                            _ => TextAlignment.Left
                        };
                    }

                    // What the cell states of its text a <p> takes too, over the look of its own.
                    var blockRunProperties = isBodyParagraph
                        ? cellRunProperties with
                        {
                            FontFamily = cellRunProperties.FontFamily == defaults.Cell.FontFamily ? defaults.Text.FontFamily : cellRunProperties.FontFamily,
                            FontSizePoints = cellRunProperties.FontSizePoints.Equals(defaults.Cell.FontSizePoints) ? defaults.Text.FontSizePoints : cellRunProperties.FontSizePoints,
                            ColorHex = cellRunProperties.ColorHex == defaults.Cell.ColorHex ? defaults.Text.ColorHex : cellRunProperties.ColorHex
                        }
                        : cellRunProperties;

                    // The cell's inline content keeps its own formatting (<b>, <i>, <span style>...)
                    // layered over the cell's run properties, rather than flattening to one run.
                    var cellRuns = ParseInlineElements(block, blockRunProperties);
                    if (!cellRuns.Any(_ =>
                            _.InlineImageData != null ||
                            _.InlineShapeGroup != null ||
                            !string.IsNullOrWhiteSpace(_.Text)))
                    {
                        continue;
                    }

                    cellElements.Add(
                        new ParagraphElement
                        {
                            // A cell's own paragraph is Word's Normal: a 278/240 line with 8pt after it.
                            // Read off Word's XPS (_probe_cellsize, cellpadding 0): every cell holds 8.0
                            // to 8.3pt more than its lines at 12, 24 and 36pt text and at two lines alike
                            // — space after the paragraph, not a taller line. _probe_cellpitch (eight-row
                            // borderless tables of Aptos at 12, 24 and 48pt) stands its rows 24.96, 41.96
                            // and 75.89pt apart: 8pt and 1.414 of the size, which is Aptos's 1.2207 line at
                            // 278/240 to 0.02pt, where 1.15 falls 0.75% short. (A row whose bottom margin a cell's
                            // CSS margin deepens takes it out of that, below.)
                            Properties = (isBodyParagraph ? BlockProperties : defaults.CellParagraph) with
                            {
                                Alignment = blockAlignment ?? TextAlignment.Left,
                                // A <p>'s 14pt auto spacing stands over the 8pt of loose text before
                                // it: 47.8pt between baselines there, against 41.8 the other way round
                                // (_probe_cellmixed at 24pt)
                                SpacingAfterPoints = isBodyParagraph || IsBodyParagraphAt(blocks, blockIndex + 1, cell)
                                    ? blockIndex == blocks.Count - 1 ? 0 : 14
                                    : defaults.CellParagraph.SpacingAfterPoints
                            },
                            Runs = cellRuns
                        });
                }

                cells.Add(
                    new()
                    {
                        Content = cellElements,
                        Properties = new()
                        {
                            Padding = cellPadding,
                            BackgroundColorHex = cellBgColor,
                            GridSpan = gridSpan,
                            VerticalMerge = verticalMerge,
                            WidthPoints = cellWidthPoints,
                            WidthFraction = cellWidthFraction,
                            Borders = cellCssBorders ?? cellBoxBorders ?? frameOnlyCellBorders,
                            VerticalAlignment = cellVerticalAlignment ?? rowVerticalAlignment ?? CellVerticalAlignment.Center
                        }
                    });

                colIndex += gridSpan;
            }

            // Insert trailing Continue cells for active rowspans
            while (activeRowspans.ContainsKey(colIndex))
            {
                cells.Add(
                    new()
                    {
                        Content = [],
                        Properties = new()
                        {
                            VerticalMerge = VerticalMergeType.Continue
                        }
                    });
                colIndex++;
            }

            // Update active rowspans for next row
            var nextRowspans = new Dictionary<int, int>();
            foreach (var kvp in activeRowspans)
            {
                var remaining = kvp.Value - 1;
                if (remaining > 0)
                {
                    nextRowspans[kvp.Key] = remaining;
                }
            }

            foreach (var kvp in newRowspans)
            {
                nextRowspans[kvp.Key] = kvp.Value;
            }

            activeRowspans = nextRowspans;

            // The 8pt under a cell's text is the room a deeper bottom margin takes first: both rows of
            // html_table_cell_margin_css, whose bottom margins a CSS margin deepens by 7.5 and 11.25pt,
            // stand 42.7 and 43.7pt in Word, their text and margins with nothing more; kept, the rows
            // stood 8pt taller.
            // Only a margin's depth is known to: a padding's is unprobed.
            var plainBottom = defaultCellPadding?.Bottom ?? PaddingPoints();
            if (rowMarginBottom > plainBottom)
            {
                var plainAfter = defaults.CellParagraph.SpacingAfterPoints;
                var after = Math.Max(0, plainAfter - (rowMarginBottom - plainBottom));
                foreach (var content in rowContents)
                {
                    for (var index = 0; index < content.Count; index++)
                    {
                        if (content[index] is ParagraphElement paragraph &&
                            paragraph.Properties.SpacingAfterPoints.Equals(plainAfter))
                        {
                            content[index] = new ParagraphElement
                            {
                                Properties = paragraph.Properties with
                                {
                                    SpacingAfterPoints = after
                                },
                                Runs = paragraph.Runs
                            };
                        }
                    }
                }
            }

            if (cells.Count > 0)
            {
                rows.Add(
                    new()
                    {
                        Cells = cells,
                        HeightPoints = rowHeight + 2 * cellSpacingPixels * (cellSpacingDeclared ? tableAttributePixelsToPoints : pixelsToPoints)
                    });
                firstRow = false;
            }
        }

        if (rows.Count == 0)
        {
            return null;
        }

        // Word aligns an imported table's CELL TEXT with the text margin, not its frame, so the
        // table is outdented by everything sitting left of that text: the cell padding and the
        // border. Probed against Word at 150 DPI (three tables in one document, differing only in
        // these values): the first glyph lands at x=152 for cellpadding 0, cellpadding 15 and
        // border=3 alike, while the frame moves to 144, 125 and 137 to suit; a frame anchored at
        // the margin puts cell text up to 30px right of Word's.
        // A table that fills its container is deliberately exempt, in BOTH the pixel conversion and
        // the outdent. Word widens a full-width table by the inset at each end so its cell text still
        // spans the text column exactly, while the fill-container path resolves columns against the
        // container width alone — and with a fixed total width the padding drives the COLUMN
        // distribution, so correcting the padding alone moves every column away from Word
        // (html_complex: the correct 6pt padding measured +0.015 AE per backend against 8pt). The
        // pixel rule and the column distribution have to land together.
        //
        // The rate is 0.6pt a pixel, a side, not the 0.75 every other pixel takes: read off Word's XPS
        // (_probe_cellpad, two-row bordered tables at cellpadding 0 / 10 / 20 / 40) the row pitch is
        // 26.52 / 38.55 / 50.52 / 74.52pt, 1.2pt per pixel, the cell text drops 6 / 12 / 24pt below
        // the table's top, and the second column moves 12pt per 10px. A full-width table takes the
        // rate vertically too — its rows are what html_complex's 35pt pitch is made of — but not
        // horizontally, for the column distribution described above.
        // A table that sets no padding, by attribute or CSS, takes HTML's default of 1px. Read off
        // Word's XPS (_probe_htmltabledefaults, 2026-10-30): borderless rows of 12pt text stand 26.42pt
        // apart at cellspacing=0 and 25.02pt with cellpadding=0 as well, and 28.02 / 26.62 with the
        // default spacing; html_table's rows stood 1.7pt short of Word's with none.
        //
        // The defaults convert at 0.75pt a pixel where the attributes take 0.6. Read off Word's XPS
        // over 20-row tables (_probe_htmlrows, 2026-10-31), the borderless rows stand 24.99pt apart
        // with both at 0; cellpadding 1 / 2 / 4 adds 1.21 / 2.41 / 4.80 and cellspacing 1 / 4 / 10
        // adds 0.61 / 2.40 / 6.00, but the default padding adds 1.50 and the default spacing 1.51.
        // At 0.6 throughout html_table's rows stood 0.5pt short.
        if (cellPaddingPixels == null &&
            defaultCellPadding == null)
        {
            defaultCellPadding = fillContainer
                ? new(pixelsToPoints, 1)
                : new(pixelsToPoints);
        }

        if (cellPaddingPixels is { } pixels)
        {
            var points = pixels * tableAttributePixelsToPoints;
            defaultCellPadding = fillContainer
                ? new(points, pixels)
                : new(points);
        }

        // Detached spacing insets the outer cell's box by 2 × spacing from the frame, and the
        // text-at-the-margin rule above covers everything left of the cell text — so the
        // spacing inset joins the outdent.
        var cellSpacingPoints = cellSpacingPixels * (cellSpacingDeclared ? tableAttributePixelsToPoints : pixelsToPoints) / 2;
        // A first cell with its own left padding hangs the table by that instead: _probe_pad's 40px
        // left padding put the table's edge 33pt left of the margin and its text on the margin.
        // A table that fills its container hangs the same way and runs as far past the right margin
        // (WidthOverhangPoints), its cell text spanning the text column: html_css_alignment's
        // width:100% border=1 table puts "Top aligned" on the margin, its frame 3.75pt left of it
        // (Word's render, 2026-11-29), where a frame on the margin put the text 8px right.
        var leftInset = (firstCellPaddingLeft ?? defaultCellPadding?.Left ?? 0) + borderWidthPoints + 2 * cellSpacingPoints;

        return new()
        {
            Rows = rows,
            Properties = new()
            {
                DefaultBorders = defaultBorders,
                DefaultCellPadding = defaultCellPadding ?? new CellSpacing(),
                IndentPoints = -leftInset,
                WidthOverhangPoints = fillContainer ? 2 * leftInset : 0,
                PreferredWidthPoints = preferredWidthPoints,
                FillContainer = fillContainer,
                CellSpacingPoints = cellSpacingPoints,
                DetachedCellRule = defaultBorders.HasAnyBorder ? cellRule : BorderEdge.None,
                InsideHorizontalBorder = insideRule,
                InsideVerticalBorder = insideRule
            }
        };
    }

    // Direct structural rows only: QuerySelectorAll("tr") also matched the rows of NESTED
    // tables, duplicating their content into the outer table. Rows sit either directly under
    // the table element or under its thead/tbody/tfoot sections.
    static IEnumerable<IElement> DirectRows(IElement tableElement)
    {
        foreach (var child in tableElement.Children)
        {
            if (child.LocalName == "tr")
            {
                yield return child;
            }
            else if (child.LocalName is "thead" or "tbody" or "tfoot")
            {
                foreach (var row in child.Children)
                {
                    if (row.LocalName == "tr")
                    {
                        yield return row;
                    }
                }
            }
        }
    }

    // A box of CSS lengths in points, px at 0.75pt (TryParseCssLengthToPoints).
    static CellSpacing? ParseCssSpacingPoints(Dictionary<string, string> styles, string property)
    {
        double? Side(string name)
        {
            if (styles.TryGetValue(name, out var value) &&
                TryParseCssLengthToPoints(value, out var points))
            {
                return points;
            }

            return null;
        }

        if (styles.TryGetValue(property, out var all))
        {
            var parts = all.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            var values = new List<double>();
            foreach (var part in parts)
            {
                if (!TryParseCssLengthToPoints(part, out var points))
                {
                    return null;
                }

                values.Add(points);
            }

            switch (values.Count)
            {
                case 1:
                    return new(values[0]);
                case 2:
                    return new(values[0], values[1], values[0], values[1]);
                case 3:
                    return new(values[0], values[1], values[2], values[1]);
                case 4:
                    return new(values[0], values[1], values[2], values[3]);
            }
        }

        var top = Side($"{property}-top");
        var right = Side($"{property}-right");
        var bottom = Side($"{property}-bottom");
        var left = Side($"{property}-left");
        if (top.HasValue || right.HasValue || bottom.HasValue || left.HasValue)
        {
            return new(top ?? 0, right ?? 0, bottom ?? 0, left ?? 0);
        }

        return null;
    }

    static CellSpacing? ParseCssSpacing(string style, string property) =>
        ParseCssSpacing(ParseStyleAttribute(style), property);

    // Overload for callers that already parsed the style attribute.
    static CellSpacing? ParseCssSpacing(Dictionary<string, string> styles, string property)
    {
        // Try shorthand property
        if (styles.TryGetValue(property, out var all))
        {
            if (TryParseCssDimension(all, out var value))
            {
                return new(value);
            }
        }

        // Try individual properties
        double? top = null, right = null, bottom = null, left = null;

        if (styles.TryGetValue($"{property}-top", out var topStr) &&
            TryParseCssDimension(topStr, out var topValue))
        {
            top = topValue;
        }

        if (styles.TryGetValue($"{property}-right", out var rightStr) &&
            TryParseCssDimension(rightStr, out var rightValue))
        {
            right = rightValue;
        }

        if (styles.TryGetValue($"{property}-bottom", out var bottomStr) &&
            TryParseCssDimension(bottomStr, out var bottomValue))
        {
            bottom = bottomValue;
        }

        if (styles.TryGetValue($"{property}-left", out var leftStr) &&
            TryParseCssDimension(leftStr, out var leftValue))
        {
            left = leftValue;
        }

        if (top.HasValue || right.HasValue || bottom.HasValue || left.HasValue)
        {
            return new(top ?? 0, right ?? 0, bottom ?? 0, left ?? 0);
        }

        return null;
    }

    // Word's own heading sizes for HTML, not a browser's em multiples: an h3 that fits the measure
    // at 13.5pt but would wrap at 14 stays on one line, and h5 and h6 are drawn on 10pt's and 7.5pt's
    // ems (_probe_htmlheadings2, 2026-10-30).
    static double GetHeadingFontSize(int level) => level switch
    {
        1 => 24,
        2 => 18,
        3 => 13.5,
        4 => 12,
        5 => 10,
        6 => 7.5,
        _ => 12
    };

    // The full CSS named-colour set (CSS Color Level 4). Only ten were present before, so any
    // other name (darkblue, lightgray, teal, …) fell through NormalizeColor to null and was
    // dropped — text rendered black, background bands vanished. "transparent" is deliberately
    // absent: returning null there yields no fill, which is the correct outcome for a background.
    static readonly Dictionary<string, string> namedColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["aliceblue"] = "F0F8FF",
        ["antiquewhite"] = "FAEBD7",
        ["aqua"] = "00FFFF",
        ["aquamarine"] = "7FFFD4",
        ["azure"] = "F0FFFF",
        ["beige"] = "F5F5DC",
        ["bisque"] = "FFE4C4",
        ["black"] = "000000",
        ["blanchedalmond"] = "FFEBCD",
        ["blue"] = "0000FF",
        ["blueviolet"] = "8A2BE2",
        ["brown"] = "A52A2A",
        ["burlywood"] = "DEB887",
        ["cadetblue"] = "5F9EA0",
        ["chartreuse"] = "7FFF00",
        ["chocolate"] = "D2691E",
        ["coral"] = "FF7F50",
        ["cornflowerblue"] = "6495ED",
        ["cornsilk"] = "FFF8DC",
        ["crimson"] = "DC143C",
        ["cyan"] = "00FFFF",
        ["darkblue"] = "00008B",
        ["darkcyan"] = "008B8B",
        ["darkgoldenrod"] = "B8860B",
        ["darkgray"] = "A9A9A9",
        ["darkgreen"] = "006400",
        ["darkgrey"] = "A9A9A9",
        ["darkkhaki"] = "BDB76B",
        ["darkmagenta"] = "8B008B",
        ["darkolivegreen"] = "556B2F",
        ["darkorange"] = "FF8C00",
        ["darkorchid"] = "9932CC",
        ["darkred"] = "8B0000",
        ["darksalmon"] = "E9967A",
        ["darkseagreen"] = "8FBC8F",
        ["darkslateblue"] = "483D8B",
        ["darkslategray"] = "2F4F4F",
        ["darkslategrey"] = "2F4F4F",
        ["darkturquoise"] = "00CED1",
        ["darkviolet"] = "9400D3",
        ["deeppink"] = "FF1493",
        ["deepskyblue"] = "00BFFF",
        ["dimgray"] = "696969",
        ["dimgrey"] = "696969",
        ["dodgerblue"] = "1E90FF",
        ["firebrick"] = "B22222",
        ["floralwhite"] = "FFFAF0",
        ["forestgreen"] = "228B22",
        ["fuchsia"] = "FF00FF",
        ["gainsboro"] = "DCDCDC",
        ["ghostwhite"] = "F8F8FF",
        ["gold"] = "FFD700",
        ["goldenrod"] = "DAA520",
        ["gray"] = "808080",
        ["green"] = "008000",
        ["greenyellow"] = "ADFF2F",
        ["grey"] = "808080",
        ["honeydew"] = "F0FFF0",
        ["hotpink"] = "FF69B4",
        ["indianred"] = "CD5C5C",
        ["indigo"] = "4B0082",
        ["ivory"] = "FFFFF0",
        ["khaki"] = "F0E68C",
        ["lavender"] = "E6E6FA",
        ["lavenderblush"] = "FFF0F5",
        ["lawngreen"] = "7CFC00",
        ["lemonchiffon"] = "FFFACD",
        ["lightblue"] = "ADD8E6",
        ["lightcoral"] = "F08080",
        ["lightcyan"] = "E0FFFF",
        ["lightgoldenrodyellow"] = "FAFAD2",
        ["lightgray"] = "D3D3D3",
        ["lightgreen"] = "90EE90",
        ["lightgrey"] = "D3D3D3",
        ["lightpink"] = "FFB6C1",
        ["lightsalmon"] = "FFA07A",
        ["lightseagreen"] = "20B2AA",
        ["lightskyblue"] = "87CEFA",
        ["lightslategray"] = "778899",
        ["lightslategrey"] = "778899",
        ["lightsteelblue"] = "B0C4DE",
        ["lightyellow"] = "FFFFE0",
        ["lime"] = "00FF00",
        ["limegreen"] = "32CD32",
        ["linen"] = "FAF0E6",
        ["magenta"] = "FF00FF",
        ["maroon"] = "800000",
        ["mediumaquamarine"] = "66CDAA",
        ["mediumblue"] = "0000CD",
        ["mediumorchid"] = "BA55D3",
        ["mediumpurple"] = "9370DB",
        ["mediumseagreen"] = "3CB371",
        ["mediumslateblue"] = "7B68EE",
        ["mediumspringgreen"] = "00FA9A",
        ["mediumturquoise"] = "48D1CC",
        ["mediumvioletred"] = "C71585",
        ["midnightblue"] = "191970",
        ["mintcream"] = "F5FFFA",
        ["mistyrose"] = "FFE4E1",
        ["moccasin"] = "FFE4B5",
        ["navajowhite"] = "FFDEAD",
        ["navy"] = "000080",
        ["oldlace"] = "FDF5E6",
        ["olive"] = "808000",
        ["olivedrab"] = "6B8E23",
        ["orange"] = "FFA500",
        ["orangered"] = "FF4500",
        ["orchid"] = "DA70D6",
        ["palegoldenrod"] = "EEE8AA",
        ["palegreen"] = "98FB98",
        ["paleturquoise"] = "AFEEEE",
        ["palevioletred"] = "DB7093",
        ["papayawhip"] = "FFEFD5",
        ["peachpuff"] = "FFDAB9",
        ["peru"] = "CD853F",
        ["pink"] = "FFC0CB",
        ["plum"] = "DDA0DD",
        ["powderblue"] = "B0E0E6",
        ["purple"] = "800080",
        ["rebeccapurple"] = "663399",
        ["red"] = "FF0000",
        ["rosybrown"] = "BC8F8F",
        ["royalblue"] = "4169E1",
        ["saddlebrown"] = "8B4513",
        ["salmon"] = "FA8072",
        ["sandybrown"] = "F4A460",
        ["seagreen"] = "2E8B57",
        ["seashell"] = "FFF5EE",
        ["sienna"] = "A0522D",
        ["silver"] = "C0C0C0",
        ["skyblue"] = "87CEEB",
        ["slateblue"] = "6A5ACD",
        ["slategray"] = "708090",
        ["slategrey"] = "708090",
        ["snow"] = "FFFAFA",
        ["springgreen"] = "00FF7F",
        ["steelblue"] = "4682B4",
        ["tan"] = "D2B48C",
        ["teal"] = "008080",
        ["thistle"] = "D8BFD8",
        ["tomato"] = "FF6347",
        ["turquoise"] = "40E0D0",
        ["violet"] = "EE82EE",
        ["wheat"] = "F5DEB3",
        ["white"] = "FFFFFF",
        ["whitesmoke"] = "F5F5F5",
        ["yellow"] = "FFFF00",
        ["yellowgreen"] = "9ACD32"
    };

    static readonly Dictionary<string, string>.AlternateLookup<CharSpan> namedColorsBySpan =
        namedColors.GetAlternateLookup<CharSpan>();

    public static string? NormalizeColor(CharSpan color)
    {
        color = color.Trim();
        if (color.IsEmpty)
        {
            return null;
        }

        if (namedColorsBySpan.TryGetValue(color, out var hex))
        {
            return hex;
        }

        if (color.StartsWith('#'))
        {
            var hexValue = color[1..];
            if (hexValue.Length == 3)
            {
                return $"{hexValue[0]}{hexValue[0]}{hexValue[1]}{hexValue[1]}{hexValue[2]}{hexValue[2]}";
            }

            if (hexValue.Length == 6)
            {
                Span<char> upper = stackalloc char[6];
                hexValue.ToUpperInvariant(upper);
                return new(upper);
            }
        }

        // rgb(r, g, b)
        if (color.StartsWith("rgb(", StringComparison.OrdinalIgnoreCase))
        {
            var inner = color[4..^1];
            Span<Range> ranges = stackalloc Range[4];
            if (inner.Split(ranges, ',') == 3 &&
                int.TryParse(inner[ranges[0]].Trim(), out var r) &&
                int.TryParse(inner[ranges[1]].Trim(), out var g) &&
                int.TryParse(inner[ranges[2]].Trim(), out var b))
            {
                return $"{r:X2}{g:X2}{b:X2}";
            }
        }

        return null;
    }

    void ParseDefinitionList(IElement element, List<DocumentElement> elements)
    {
        foreach (var child in element.Children)
        {
            switch (child.LocalName)
            {
                // Each keeps its role as a style id (DocumentExportHelpers.DefinitionRole), so the HTML
                // export writes the list again.
                case "dt":
                    var termParagraph = CreateParagraph(child, defaultFontSizePoints, true);
                    elements.Add(
                        new ParagraphElement
                        {
                            Runs = termParagraph.Runs,
                            Properties = termParagraph.Properties with
                            {
                                StyleId = DocumentExportHelpers.DefinitionTermStyle
                            }
                        });
                    break;
                case "dd":
                    var ddPara = CreateParagraph(child, defaultFontSizePoints, false);
                    elements.Add(
                        new ParagraphElement
                        {
                            Runs = ddPara.Runs,
                            Properties = ddPara.Properties with
                            {
                                LeftIndentPoints = 36,
                                StyleId = DocumentExportHelpers.DefinitionDescriptionStyle
                            }
                        });
                    break;
            }
        }
    }

    static ImageElement? ParseImgElement(IElement element)
    {
        var src = element.GetAttribute("src");
        if (string.IsNullOrEmpty(src) ||
            !src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var (data, contentType) = ParseDataUri(src);
        if (data == null)
        {
            return null;
        }

        var (width, height) = ImageSize(element, data);

        return new()
        {
            ImageData = data,
            WidthPoints = width,
            HeightPoints = height,
            ContentType = contentType
        };
    }

    static (byte[]? Data, string? ContentType) ParseDataUri(string src)
    {
        if (string.IsNullOrEmpty(src) ||
            !src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            return (null, null);
        }

        var commaIndex = src.IndexOf(',');
        if (commaIndex < 0)
        {
            return (null, null);
        }

        var meta = src[5..commaIndex];
        string? contentType;
        var semiIndex = meta.IndexOf(';');
        if (semiIndex >= 0)
        {
            contentType = meta[..semiIndex];
        }
        else
        {
            contentType = meta;
        }

        try
        {
            var data = Convert.FromBase64String(src[(commaIndex + 1)..]);
            return (data, contentType);
        }
        catch
        {
            return (null, null);
        }
    }

    // An <img>'s size in points: its width and height attributes, and where it declares one of
    // them the other follows the picture's own proportions, as in a browser and in Word; where it
    // declares neither, the picture's own pixels. The missing side stood at 100px, which drew
    // html_images' width="150" picture of a 100x75 image 150x100 rather than 150x112.5, its
    // block 14pt taller than Word's.
    static (double Width, double Height) ImageSize(IElement element, byte[] data)
    {
        var width = ParseDimensionAttribute(element, "width");
        var height = ParseDimensionAttribute(element, "height");
        if (width is { } declaredWidth &&
            height is { } declaredHeight)
        {
            return (declaredWidth, declaredHeight);
        }

        if (!ImageHeader.TryRead(data, out var pixelWidth, out var pixelHeight, out _, out _) ||
            pixelWidth <= 0 ||
            pixelHeight <= 0)
        {
            return (width ?? 100, height ?? 100);
        }

        if (width is { } onlyWidth)
        {
            return (onlyWidth, onlyWidth * pixelHeight / pixelWidth);
        }

        if (height is { } onlyHeight)
        {
            return (onlyHeight * pixelWidth / pixelHeight, onlyHeight);
        }

        return (pixelWidth * 0.75, pixelHeight * 0.75);
    }

    static double? ParseDimensionAttribute(IElement element, string attribute)
    {
        var value = element.GetAttribute(attribute);
        if (!string.IsNullOrEmpty(value) &&
            TryParseCssDimension(value, out var result))
        {
            // HTML <img> width/height are CSS pixels; convert to points (1px = 0.75pt) so the
            // image renders at Word's size. Treating px as pt drew every image ~33% oversized,
            // which also pushed later content down and across page breaks.
            return result * 0.75;
        }

        return null;
    }

    static bool TryParseCssDimension(CharSpan value, out double result)
    {
        var span = value.Trim();
        if (span.EndsWith("px", StringComparison.OrdinalIgnoreCase) ||
            span.EndsWith("pt", StringComparison.OrdinalIgnoreCase))
        {
            span = span[..^2].TrimEnd();
        }

        return double.TryParse(span, out result);
    }

    // CSS length to POINTS, honouring the unit: a px value is 0.75pt (the same 96→72 DPI ratio the
    // image and cellpadding attributes use), a pt value passes through, a bare number is treated as
    // px. Word sizes a `width: 400px` table at 300pt — measured at 623px against 625 predicted at
    // 150 DPI. Unlike TryParseCssDimension (which reads px as pt), so use this only where the value
    // is a genuine CSS length whose px→pt scaling has been Word-confirmed.
    /// <summary>
    /// The blocks a cell's paragraphs come from: each <c>&lt;p&gt;</c> and <c>&lt;div&gt;</c> child,
    /// and each run of other content between them gathered into a <c>&lt;div&gt;</c> of its own — Word
    /// sets loose text beside a <c>&lt;p&gt;</c> as a cell paragraph in the cell's face
    /// (_probe_cellmixed, 2026-11-01). The cell itself when it holds no block child.
    /// </summary>
    static List<IElement> CellBlocks(IElement cell)
    {
        if (!cell.Children.Any(IsCellBlock))
        {
            return [cell];
        }

        List<IElement> blocks = [];
        IElement? loose = null;
        foreach (var node in cell.ChildNodes.ToList())
        {
            if (node is IElement element &&
                IsCellBlock(element))
            {
                blocks.Add(element);
                loose = null;
                continue;
            }

            if (loose == null)
            {
                if (node is not IElement &&
                    string.IsNullOrWhiteSpace(node.TextContent))
                {
                    continue;
                }

                loose = cell.Owner!.CreateElement("div");
                blocks.Add(loose);
            }

            loose.AppendChild(node.Clone());
        }

        return blocks;
    }

    static bool IsBodyParagraphAt(List<IElement> blocks, int index, IElement cell) =>
        index < blocks.Count &&
        blocks[index] != cell &&
        blocks[index].TagName.Equals("p", StringComparison.OrdinalIgnoreCase);

    static bool IsCellBlock(IElement element) =>
        element.TagName.Equals("p", StringComparison.OrdinalIgnoreCase) ||
        element.TagName.Equals("div", StringComparison.OrdinalIgnoreCase);

    static CellVerticalAlignment? VerticalAlignmentOf(string? value)
    {
        var trimmed = value.AsSpan().Trim();
        if (trimmed.IsEmpty)
        {
            return null;
        }

        if (trimmed.Equals("middle", StringComparison.OrdinalIgnoreCase) ||
            trimmed.Equals("center", StringComparison.OrdinalIgnoreCase))
        {
            return CellVerticalAlignment.Center;
        }

        if (trimmed.Equals("bottom", StringComparison.OrdinalIgnoreCase))
        {
            return CellVerticalAlignment.Bottom;
        }

        return CellVerticalAlignment.Top;
    }

    static double? AttributeHeight(IElement element)
    {
        if (element.GetAttribute("height") is { } attribute &&
            double.TryParse(attribute.AsSpan().Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var pixels) &&
            pixels > 0)
        {
            return pixels * tableAttributePixelsToPoints;
        }

        return null;
    }

    static double? CssHeight(Dictionary<string, string> styles)
    {
        if (styles.TryGetValue("height", out var height) &&
            TryParseCssLengthToPoints(height, out var points) &&
            points > 0)
        {
            return points;
        }

        return null;
    }

    static double? Taller(double? first, double? second)
    {
        if (first is { } one && second is { } two)
        {
            return Math.Max(one, two);
        }

        return first ?? second;
    }

    static bool TryParseCssLengthToPoints(CharSpan value, out double points)
    {
        var span = value.Trim();
        var isPoints = span.EndsWith("pt", StringComparison.OrdinalIgnoreCase);
        if (isPoints ||
            span.EndsWith("px", StringComparison.OrdinalIgnoreCase))
        {
            span = span[..^2].TrimEnd();
        }

        if (!double.TryParse(span, out var raw))
        {
            points = 0;
            return false;
        }

        points = isPoints ? raw : raw * pixelsToPoints;
        return true;
    }

    static CellBorders? ParseCssBorderShorthand(string value)
    {
        if (value.AsSpan().Trim().IsEmpty)
        {
            return null;
        }

        var edge = ParseCssBorderEdge(value);
        if (edge == null)
        {
            return new();
        }

        return CellBorders.Uniform(edge);
    }

    // A CSS border declaration, mapped onto the OOXML border Word's own HTML import produces.
    // Probed by round-tripping amplified fixtures through Word and reading the w:pBdr/w:tcBorders
    // back out (2026-08-24): the width is the CSS length capped at Word's 6pt border maximum and
    // stored in whole eighth-points; `double` divides the declared width across its three bands
    // (12px → w:sz 24, 3pt per line) and the 3-D pairs across their two (8px groove → w:sz 24);
    // and the style tokens land on dashed/dotted/double/threeDEngrave/threeDEmboss/inset/outset.
    // Returns null for `none`/`hidden` — no edge at all.
    static BorderEdge? ParseCssBorderEdge(string value)
    {
        var trimmed = value.AsSpan().Trim();
        if (trimmed.IsEmpty)
        {
            return null;
        }

        var widthPt = 0.75;
        var color = "000000";
        var style = BorderLineStyle.Single;

        foreach (var partRange in trimmed.Split(' '))
        {
            var part = trimmed[partRange];
            if (part.IsEmpty)
            {
                continue;
            }

            if (part.EndsWith("px", StringComparison.OrdinalIgnoreCase) ||
                part.EndsWith("pt", StringComparison.OrdinalIgnoreCase))
            {
                if (TryParseCssLengthToPoints(part, out var pt))
                {
                    widthPt = pt;
                }
            }
            else if (part is "solid")
            {
                style = BorderLineStyle.Single;
            }
            else if (part is "dashed")
            {
                style = BorderLineStyle.Dashed;
            }
            else if (part is "dotted")
            {
                style = BorderLineStyle.Dotted;
            }
            else if (part is "double")
            {
                style = BorderLineStyle.Double;
            }
            else if (part is "groove")
            {
                style = BorderLineStyle.ThreeDEngrave;
            }
            else if (part is "ridge")
            {
                style = BorderLineStyle.ThreeDEmboss;
            }
            else if (part is "inset")
            {
                style = BorderLineStyle.Inset;
            }
            else if (part is "outset")
            {
                style = BorderLineStyle.Outset;
            }
            else if (part is "none" or "hidden")
            {
                return null;
            }
            else
            {
                var normalized = NormalizeColor(part);
                if (normalized != null)
                {
                    color = normalized;
                }
            }
        }

        widthPt = style switch
        {
            BorderLineStyle.Double => widthPt / 3,
            BorderLineStyle.ThreeDEngrave or BorderLineStyle.ThreeDEmboss => widthPt / 2,
            _ => widthPt
        };

        return new()
        {
            IsVisible = true,
            WidthPoints = Math.Min(6.0, Math.Round(widthPt * 8) / 8),
            ColorHex = color,
            Style = style
        };
    }

    // The four components of a CSS box shorthand (margin/padding) merged with its per-edge
    // longhands, in points. Null where neither form declared the edge, so callers can keep
    // their defaults for unspecified edges. Non-length values ("auto") parse to null.
    static (double? Top, double? Right, double? Bottom, double? Left) ParseCssBoxLengths(Dictionary<string, string> styles, string property)
    {
        double? top = null, right = null, bottom = null, left = null;

        if (styles.TryGetValue(property, out var shorthand))
        {
            var values = shorthand.Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            // CSS shorthand: 1 value = all edges, 2 = vertical horizontal, 3 = top horizontal
            // bottom, 4 = top right bottom left.
            var (t, r, b, l) = values.Length switch
            {
                1 => (values[0], values[0], values[0], values[0]),
                2 => (values[0], values[1], values[0], values[1]),
                3 => (values[0], values[1], values[2], values[1]),
                4 => (values[0], values[1], values[2], values[3]),
                _ => (null, null, null, null)
            };

            top = ParseEdge(t);
            right = ParseEdge(r);
            bottom = ParseEdge(b);
            left = ParseEdge(l);
        }

        if (styles.TryGetValue($"{property}-top", out var topValue))
        {
            top = ParseEdge(topValue) ?? top;
        }

        if (styles.TryGetValue($"{property}-right", out var rightValue))
        {
            right = ParseEdge(rightValue) ?? right;
        }

        if (styles.TryGetValue($"{property}-bottom", out var bottomValue))
        {
            bottom = ParseEdge(bottomValue) ?? bottom;
        }

        if (styles.TryGetValue($"{property}-left", out var leftValue))
        {
            left = ParseEdge(leftValue) ?? left;
        }

        return (top, right, bottom, left);

        static double? ParseEdge(string? value)
        {
            if (value != null &&
                TryParseCssLengthToPoints(value, out var points))
            {
                return points;
            }

            return null;
        }
    }
}
