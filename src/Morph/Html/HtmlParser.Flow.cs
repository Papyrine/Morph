/// <summary>
/// Reads a page's content in order: text and inline elements gather into a line, which is a paragraph once a
/// block or the end is reached, wherever the block stands (Word-probed 2026-12-24; docs/html-import.md, Loose
/// text).
/// </summary>
sealed partial class HtmlParser
{
    /// <summary>
    /// The space Word sets over and under a block of HTML that declares none.
    ///
    /// Word's AltChunk HTML import spaces block paragraphs ~14pt apart (measured <c>&lt;p&gt;</c> pitch ≈ 57px
    /// at 150 DPI vs a ~29px line box); 8pt packed them ~6pt too tight, so every band and line drifted up the
    /// page. Headings take the same 14pt: a probe of every heading level against paragraphs and against each
    /// other set every gap 14pt (±1pt of whole-pixel line metrics) below the line before; the 12pt headings had
    /// here left each heading's successor ~1.8pt high (_probe_htmlheadings, 2026-10-30).
    /// </summary>
    const double autoSpacingPoints = 14;

    // The space under a line that ends in two line breaks: the last ends the line as the block does, and the one
    // before it leaves this under it in place of an empty line.
    const double endingBreakPoints = 12;

    // How far a <blockquote> is set in on both sides.
    const double quotationIndentPoints = 36;

    // How deep tables may stand in each other's cells, as DocumentParser caps a document's: laying a table out
    // recurses into its cells' tables, and markup can nest them without end.
    const int maxTableDepth = 64;

    // How many tables are around what is being read.
    int tableDepth;

    // Whether the paragraph above was text in a list's item or a line that ended in two line breaks. Word sets the
    // loose text after either with no space under it, whatever stands between them but another paragraph: the cell
    // a table opens with too.
    bool followsClosedLine;

    // Text in no paragraph, heading, list or table.
    HtmlFlow LooseFlow() =>
        new()
        {
            Text = defaults.Normal,
            Block = defaults.Text,
            Line = defaults.NormalParagraph,
            Top = defaults.NormalParagraph.SpacingBeforePoints,
            Bottom = defaults.NormalParagraph.SpacingAfterPoints,
            IsLoose = true,
            StyledAlignment = defaults.NormalParagraph.Alignment == defaults.CellParagraph.Alignment ? null : defaults.NormalParagraph.Alignment
        };

    // underBlock: whether the content stands under something else, which its first paragraph keeps its distance
    // from. endsCell: whether its last paragraph is a table cell's.
    List<DocumentElement> ReadContent(IElement element, HtmlFlow flow, bool underBlock, bool endsCell)
    {
        var blocks = new HtmlBlocks();
        ReadNodes(element.ChildNodes, flow, blocks);
        EndLine(flow, blocks);
        return Ended(blocks, underBlock, endsCell);
    }

    static List<DocumentElement> Ended(HtmlBlocks blocks, bool underBlock, bool endsCell)
    {
        if (endsCell)
        {
            DropLineEndAfterTable(blocks.Read);
        }

        return Spaced(blocks.Read, underBlock, endsCell);
    }

    // The empty line that line breaks make after a table is the end of the cell the two stand in, which Word gives
    // no height.
    static void DropLineEndAfterTable(List<HtmlBlock> blocks)
    {
        if (blocks is [.., {Element: TableElement}, {Runs: [{Text: "", InlineImageData: null}], Properties.Numbering: null}])
        {
            blocks.RemoveAt(blocks.Count - 1);
        }
    }

    void ReadNodes(INodeList nodes, HtmlFlow flow, HtmlBlocks blocks)
    {
        foreach (var node in nodes)
        {
            switch (node)
            {
                case IText text:
                    ReadText(text.Data, flow, blocks.Line);
                    break;

                case IElement element:
                    ReadElement(element, flow, blocks);
                    break;
            }
        }
    }

    void ReadElement(IElement element, HtmlFlow flow, HtmlBlocks blocks)
    {
        switch (element.LocalName)
        {
            case "br":
                blocks.Line.Add(TextRun("\n", flow));
                break;

            case "img":
                ReadPicture(element, flow, blocks.Line);
                break;

            case "h1" or "h2" or "h3" or "h4" or "h5" or "h6":
                ReadBlock(element, HeadingFlow(element, flow), flow, blocks);
                break;

            case "p":
                ReadBlock(element, BodyFlow(element, flow, flow.Block), flow, blocks);
                break;

            case "pre" or "listing" or "xmp":
                ReadBlock(element, PreformattedFlow(element, flow), flow, blocks);
                break;

            case "figcaption":
                ReadBlock(element, CaptionFlow(element, flow), flow, blocks);
                break;

            case "ul" or "ol" or "menu" or "dir":
                ReadList(element, flow, blocks);
                break;

            case "li":
                ReadItem(element, flow, blocks);
                break;

            case "table":
                EndLine(flow, blocks);
                MarkItem(flow, blocks);
                ReadTable(element, flow, blocks);
                break;

            case "hr":
                EndLine(flow, blocks);
                MarkItem(flow, blocks);
                blocks.Read.Add(
                    new()
                    {
                        Element = new HorizontalRuleElement(),
                        Top = 0,
                        Bottom = 0
                    });
                followsClosedLine = false;
                break;

            // A legend and those HTML5 added Word reads as inline elements, running their text into their
            // neighbours'; every browser sets them as blocks.
            case "div" or "center" or "form" or "fieldset" or "legend" or "address" or "blockquote" or "dl" or "dt" or "dd" or
                "article" or "aside" or "footer" or "header" or "main" or "nav" or "section" or "search" or "hgroup" or
                "details" or "summary" or "dialog" or "figure" or
                // A table's parts stand in none only past the depth tables are read to.
                "caption" or "tr" or "td" or "th":
                ReadContainer(element, ContainerFlow(element, StyleOf(element), flow), flow, blocks);
                break;

            default:
                ReadNodes(element.ChildNodes, InlineFlow(element, flow), blocks);
                break;
        }
    }

    void ReadBlock(IElement element, HtmlFlow inner, HtmlFlow outer, HtmlBlocks blocks)
    {
        EndLine(outer, blocks);
        ReadNodes(element.ChildNodes, inner, blocks);
        EndLine(inner, blocks);
    }

    /// <summary>
    /// An element that holds blocks and is none itself, a <c>&lt;div&gt;</c> most of all. Its shading is paragraph
    /// shading in Word, a full-width band behind everything it wraps, and its border and padding are Word's
    /// w:divBdr, rendered exactly like a w:pBdr around its paragraphs (probed 2026-08-24: an amplified bordered
    /// div and an identically bordered <c>&lt;p&gt;</c> render pixel-identical boxes, and a two-paragraph div gets
    /// ONE contiguous box). Morph has no block-box model, so each paragraph inside that declares none of its own
    /// carries both; identical border records then group into a single box through SharesBorderGroupWith. Its
    /// vertical margins are space outside the box, over its first block and under its last.
    /// </summary>
    void ReadContainer(IElement element, HtmlFlow inner, HtmlFlow outer, HtmlBlocks blocks)
    {
        EndLine(outer, blocks);
        var first = blocks.Read.Count;
        ReadBlock(element, inner, outer, blocks);
        if (blocks.Read.Count <= first)
        {
            return;
        }

        var style = StyleOf(element);
        var fontSize = inner.FontSize;
        blocks.Read[first].Top = Margin(style.Margin(HtmlSide.Top, fontSize), blocks.Read[first].Top);
        blocks.Read[^1].Bottom = Margin(style.Margin(HtmlSide.Bottom, fontSize), blocks.Read[^1].Bottom);

        // It collapses with the spacing of the block it is outside of: the larger of them stands, a div with no
        // margin leaving a paragraph's automatic 14pt as it is.
        static double? Margin(double? margin, double? spacing)
        {
            if (margin > (spacing ?? autoSpacingPoints))
            {
                return margin;
            }

            return spacing;
        }
    }

    static HtmlFlow ContainerFlow(IElement element, HtmlStyle style, HtmlFlow flow)
    {
        flow = CharacterFlow(element, style, flow);
        flow = ParagraphFlow(style, AlignmentOf(element, style) ?? flow.Alignment, flow);
        var fontSize = flow.FontSize;
        flow = flow with
        {
            Indent = flow.Indent + SetIn(HtmlSide.Left),
            RightIndent = flow.RightIndent + SetIn(HtmlSide.Right),
            Shading = style.Fill ?? flow.Shading,
            Box = HtmlBox.Of(style, fontSize) ?? flow.Box,
            Bullet = BulletBelow(StyleMarker(style), flow.Bullet)
        };

        // A definition's term and its description keep their role as a style id
        // (DocumentExportHelpers.DefinitionRole), so the HTML export writes the list again; the term is plain text in
        // Word, as in a browser. An address is Word's HTML Address: the browser's serif in italic on a single line,
        // with no space around it.
        return element.LocalName switch
        {
            "address" => flow with
            {
                Text = flow.Block with
                {
                    Italic = true
                },
                Block = flow.Block with
                {
                    Italic = true
                },
                Line = BlockProperties,
                Top = 0,
                Bottom = 0,
                IsLoose = false
            },
            "dt" => flow with
            {
                StyleId = DocumentExportHelpers.DefinitionTermStyle
            },
            "dd" => flow with
            {
                StyleId = DocumentExportHelpers.DefinitionDescriptionStyle
            },
            _ => flow
        };

        // How far a side of the element is set in. A quotation's own margin is in place of the one it has, a
        // description's changes nothing, and a list's is more than its place in other lists sets it in by.
        double SetIn(HtmlSide side)
        {
            var isParagraph = element.LocalName is "ul" or "ol" or "menu" or "dir" or "li" or "center" or "address";
            var margin = style.Margin(side, fontSize, isParagraph);
            return element.LocalName switch
            {
                "blockquote" => margin ?? quotationIndentPoints,
                "dd" => side == HtmlSide.Left ? listIndentPoints : 0,
                "ul" or "ol" or "menu" or "dir" when side == HtmlSide.Left => listIndentPoints + (margin ?? 0),
                _ => margin ?? 0
            };
        }
    }

    // A paragraph or a heading: its own size and weight, then the element's OWN inline character styles
    // (font-size, font-family, font-weight/style, text-decoration, color) over them, its background a full-width
    // paragraph shading rather than a glyph-tight highlight painted on top of the band.
    //
    // One that Word makes the document's Normal of (HtmlStyles.IsNormal) is set in that, on its line, a heading at its
    // own size and in bold still, and keeps the automatic space of a paragraph. A margin of nothing leaves Normal's
    // space where another is over it: in a document whose Normal has 5pt after it `.a p { margin: 0 }` sets paragraphs
    // 5pt apart, and `.a p { margin: 3pt 0 }` 3 (2026-12-24). HTML that goes into no document has the one look, and
    // no Normal to have it of.
    HtmlFlow BodyFlow(IElement element, HtmlFlow flow, RunProperties look, double? size = null)
    {
        var style = StyleOf(element);
        var isNormal = styles.IsNormal(element) && !ReferenceEquals(defaults.Normal, defaults.Text);
        if (isNormal)
        {
            look = flow.Text with
            {
                Bold = flow.Text.Bold || look.Bold
            };
        }

        // An em of its font-size is of the text around it, whatever size a heading starts from.
        var own = style.FontSize(flow.FontSize) ?? size;
        var fontSize = own ?? flow.FontSize;
        look = style.Over(look) with
        {
            FontSizePoints = own * flow.Scale ?? look.FontSizePoints
        };
        return ParagraphFlow(
            style,
            AlignmentOf(element, style) ?? flow.Alignment,
            flow with
            {
                FontSize = fontSize
            }) with
        {
            Text = look,
            Block = look,
            Line = isNormal ? flow.Line : BlockProperties,
            // A declared vertical margin replaces the automatic space outright (`margin: 0` packs paragraphs
            // tight, exactly as Word's import zeroes their w:spacing).
            Top = Space(HtmlSide.Top, flow.Line.SpacingBeforePoints),
            Bottom = Space(HtmlSide.Bottom, flow.Line.SpacingAfterPoints),
            IsLoose = false,
            Indent = flow.Indent + (style.Margin(HtmlSide.Left, fontSize, isParagraph: true) ?? 0),
            RightIndent = flow.RightIndent + (style.Margin(HtmlSide.Right, fontSize, isParagraph: true) ?? 0),
            Shading = style.Fill ?? flow.Shading,
            Box = HtmlBox.Of(style, fontSize) ?? flow.Box,
            KeepsWhitespace = style.KeepsWhitespace ?? flow.KeepsWhitespace
        };

        double? Space(HtmlSide side, double normal)
        {
            var space = style.Margin(side, fontSize);
            return isNormal && space == 0 ? normal : space;
        }
    }

    HtmlFlow HeadingFlow(IElement element, HtmlFlow flow)
    {
        var level = element.LocalName[1] - '0';
        return BodyFlow(
            element,
            flow,
            flow.Block with
            {
                Bold = true
            },
            GetHeadingFontSize(level)) with
        {
            StyleId = $"Heading{level}"
        };
    }

    // Word's HTML Preformatted: 10pt Courier New on a single line, with no space around it.
    HtmlFlow PreformattedFlow(IElement element, HtmlFlow flow)
    {
        var body = BodyFlow(
            element,
            flow,
            flow.Block with
            {
                FontFamily = "Courier New"
            },
            size: 10);
        return body with
        {
            Top = body.Top ?? 0,
            Bottom = body.Bottom ?? 0,
            KeepsWhitespace = true,
            IsPreformatted = true
        };
    }

    HtmlFlow CaptionFlow(IElement element, HtmlFlow flow)
    {
        var body = BodyFlow(
            element,
            flow,
            flow.Block with
            {
                Italic = true
            });
        return body with
        {
            Top = body.Top ?? 0,
            Bottom = body.Bottom ?? 8
        };
    }

    // An inline element changes the look of what is in it, blocks included: Word sets all of
    // `<b>one<p>two</p>three</b>` in bold. It says nothing of the paragraph it is in.
    HtmlFlow InlineFlow(IElement element, HtmlFlow flow)
    {
        var style = StyleOf(element);
        var inner = CharacterFlow(element, style, flow);
        if (style[HtmlProperty.BackgroundColor] == null)
        {
            return inner;
        }

        return inner with
        {
            Text = inner.Text with
            {
                BackgroundColorHex = style.Fill
            },
            Block = inner.Block with
            {
                BackgroundColorHex = style.Fill
            }
        };
    }

    // What an element and its style say of the characters in it, which the elements in it take.
    static HtmlFlow CharacterFlow(IElement element, HtmlStyle style, HtmlFlow flow)
    {
        // Render sub/sup as smaller text
        var scale = element.LocalName is "sub" or "sup" ? 0.7 : 1;
        var size = style.FontSize(flow.FontSize) ?? SizeOf(element, flow.FontSize);
        var text = Look(flow.Text);
        return flow with
        {
            Text = text,
            Block = ReferenceEquals(flow.Text, flow.Block) ? text : Look(flow.Block),
            FontSize = size ?? flow.FontSize,
            Scale = flow.Scale * scale,
            Link = element.LocalName == "a" ? LinkTarget(element) ?? flow.Link : flow.Link,
            KeepsWhitespace = style.KeepsWhitespace ?? (element.LocalName == "textarea" || flow.KeepsWhitespace)
        };

        RunProperties Look(RunProperties look)
        {
            var points = size * flow.Scale ?? look.FontSizePoints;
            look = style.Over(LookOf(element, look));
            if (look.FontSizePoints.Equals(points * scale))
            {
                return look;
            }

            return look with
            {
                FontSizePoints = points * scale
            };
        }
    }

    // The size an element has of its own, null for one that has none.
    static double? SizeOf(IElement element, double around) =>
        element.LocalName switch
        {
            "big" => HtmlLength.FontSize("larger", around),
            "small" => HtmlLength.FontSize("smaller", around),
            "font" => FontElementSize(element),
            _ => null
        };

    // The look an element has of its own, but for its size.
    static RunProperties LookOf(IElement element, RunProperties look) =>
        element.LocalName switch
        {
            "a" => AnchorLook(element, look),
            "b" or "strong" => look with
            {
                Bold = true
            },
            "i" or "em" => look with
            {
                Italic = true
            },
            "u" => look with
            {
                Underline = true
            },
            "s" or "strike" or "del" => look with
            {
                Strikethrough = true
            },
            "font" => FontElementLook(element, look),
            "mark" => look with
            {
                BackgroundColorHex = "FFFF00"
            },
            "code" => look with
            {
                FontFamily = "Courier New"
            },
            _ => look
        };

    // What a style says of the paragraphs in its element, which the elements in it take.
    static HtmlFlow ParagraphFlow(HtmlStyle style, TextAlignment? alignment, HtmlFlow flow) =>
        flow with
        {
            Alignment = alignment,
            TextIndent = style.TextIndent(flow.FontSize) ?? flow.TextIndent,
            LineHeight = HtmlLineHeight.Read(style, flow.FontSize, flow.LineHeight)
        };

    static TextAlignment? AlignmentOf(IElement element, HtmlStyle style)
    {
        if (style.Alignment is { } declared)
        {
            return declared;
        }

        if (element.LocalName == "center")
        {
            return TextAlignment.Center;
        }

        return AttributeAlignment(element);
    }

    static TextAlignment? AttributeAlignment(IElement element)
    {
        if (element.GetAttribute("align") is { } attribute)
        {
            return ParseAlignment(attribute);
        }

        return null;
    }

    static TextAlignment ParseAlignment(string value) =>
        value.Trim().ToLowerInvariant() switch
        {
            "center" or "middle" => TextAlignment.Center,
            "right" => TextAlignment.Right,
            "justify" => TextAlignment.Justify,
            _ => TextAlignment.Left
        };

    static Run TextRun(string text, HtmlFlow flow) =>
        new()
        {
            Text = text,
            Properties = flow.Text,
            HyperlinkUrl = flow.Link
        };

    static void ReadText(string data, HtmlFlow flow, List<Run> line)
    {
        var text = flow.KeepsWhitespace ? data : CollapseWhitespace(data, line);
        if (text.Length > 0)
        {
            line.Add(TextRun(text, flow));
        }
    }

    static void ReadPicture(IElement element, HtmlFlow flow, List<Run> line)
    {
        var (data, contentType) = ParseDataUri(element.GetAttribute("src") ?? "");
        if (data == null)
        {
            return;
        }

        var (width, height) = ImageSize(element, data);
        line.Add(
            new()
            {
                Text = "",
                Properties = flow.Text,
                HyperlinkUrl = flow.Link,
                InlineImageData = data,
                InlineImageWidthPoints = width,
                InlineImageHeightPoints = height,
                InlineImageContentType = contentType
            });
    }

    /// <summary>
    /// HTML's own whitespace rule for running text: any run of spaces, tabs and line ends is ONE
    /// space, and none at all where the text before it already ended in one or in a break, or where
    /// there is none. The source's line ends are how the markup was typed, not breaks in the
    /// paragraph — Word and every browser set two words typed on two source lines as two words on
    /// one line. Left in, each line end became a break of its own, and html_complex's two-line intro
    /// (typed over three source lines) took three.
    /// </summary>
    static string CollapseWhitespace(string text, List<Run> line)
    {
        var afterSpace = line is [] or [.., {InlineImageData: null, Text: [.., ' ' or '\n']}];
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

    /// <summary>
    /// Makes a paragraph of the text and pictures gathered since the last block. White space alone makes none,
    /// and is dropped at the ends of what does. A line break that ends the line ends it as the block after it
    /// does, so that it shows only where nothing else is in the line, as an empty paragraph.
    /// </summary>
    void EndLine(HtmlFlow flow, HtmlBlocks blocks)
    {
        if (blocks.Line.Count == 0)
        {
            return;
        }

        var runs = blocks.TakeLine();
        var breaks = 0;
        if (flow.IsPreformatted)
        {
            DropLastLineEnd(runs);
        }
        else
        {
            TrimEdgeWhitespace(runs);
            while (breaks < 2 &&
                   runs is [.., {Text: "\n"}])
            {
                runs.RemoveAt(runs.Count - 1);
                breaks++;
            }

            TrimEdgeWhitespace(runs);
        }

        if (runs.Count == 0)
        {
            if (breaks == 0)
            {
                return;
            }

            runs.Add(TextRun("", flow));
        }

        AddParagraph(runs, flow, blocks, endsInBreak: breaks > 1);
    }

    void AddParagraph(List<Run> runs, HtmlFlow flow, HtmlBlocks blocks, bool endsInBreak)
    {
        // What stands beside an item's marker is on a single line, and loose text below that on Normal's.
        var isMarked = flow.Item is {IsMarked: false};
        var line = isMarked ? BlockProperties : flow.Line;
        line = flow.LineHeight?.Over(line) ?? line;

        // Word keeps no alignment that Normal has anyway, even one that is said, and the table style around shows
        // where it has none (its XPS, 2026-12-27, _probe_htmlregion and three more: a <p>, a heading and a <pre>,
        // with an align="left" and without, in a table whose style aligns right, and where Normal does).
        var alignment = flow.Alignment ?? flow.Line.Alignment;
        if (alignment == defaults.CellParagraph.Alignment)
        {
            alignment = flow.StyledAlignment ?? alignment;
        }

        var properties = line with
        {
            Alignment = alignment,
            FirstLineIndentPoints = flow.TextIndent ?? line.FirstLineIndentPoints,
            LeftIndentPoints = line.LeftIndentPoints + flow.Indent,
            RightIndentPoints = line.RightIndentPoints + flow.RightIndent,
            BackgroundColorHex = flow.Shading ?? line.BackgroundColorHex,
            StyleId = flow.StyleId ?? line.StyleId
        };
        properties = flow.Box?.Round(properties) ?? properties;

        var top = flow.Top;
        var bottom = flow.Bottom;
        IElement? list = null;
        if (isMarked)
        {
            var item = flow.Item!;
            item.IsMarked = true;
            list = item.List.Outermost;
            if (item.Marker != HtmlListMarker.None)
            {
                properties = Marked(properties, item);
                runs = WithMarkerLook(runs, flow);
            }

            top ??= item.Top;
            bottom ??= item.Bottom;
        }

        if (endsInBreak)
        {
            bottom = endingBreakPoints;
        }
        else if (followsClosedLine &&
                 flow is {IsLoose: true, Item: null})
        {
            bottom = 0;
        }

        followsClosedLine = endsInBreak || flow is {IsLoose: true, Item: not null};
        blocks.Read.Add(
            new()
            {
                Runs = runs,
                Properties = properties,
                Top = top,
                Bottom = bottom,
                List = list
            });
    }

    /// <summary>Sheds whitespace at the very start and end of a block's inline content — source
    /// indentation like <c>&lt;p style="…"&gt;\n    text\n&lt;/p&gt;</c>, which neither a browser
    /// nor Word renders. The literal newlines otherwise become soft line breaks and each takes a
    /// line box (a bordered box grew two blank lines taller than Word's). A line break is not
    /// whitespace, and INTERNAL whitespace is collapsed as it is read (docs/html-import.md).</summary>
    static void TrimEdgeWhitespace(List<Run> runs)
    {
        while (runs is [{InlineImageData: null, Text: not "\n"} first, ..])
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

        while (runs is [.., {InlineImageData: null, Text: not "\n"} last])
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

    // The line end before a </pre> ends the last line rather than starting an empty one; AngleSharp has dropped
    // the one after the <pre>, as HTML says.
    static void DropLastLineEnd(List<Run> runs)
    {
        if (runs is not [.., {InlineImageData: null, Text: [.., '\n']} last])
        {
            return;
        }

        if (last.Text.Length == 1)
        {
            runs.RemoveAt(runs.Count - 1);
            return;
        }

        runs[^1] = last.WithText(last.Text[..^1]);
    }

    /// <summary>
    /// The blocks as the document's elements, each paragraph with its spacing. Word collapses adjacent vertical
    /// margins the way a browser does: the gap between two paragraphs is the LARGER of the first's bottom and the
    /// second's top, an undeclared margin counting as the ~14pt NormalWeb auto spacing (probed 2026-08-24: a
    /// `margin: 0` paragraph followed by an unstyled one still renders Word's full auto gap). The layout engine
    /// already takes max(spacing-after, next spacing-before), so an automatic space is written once, under the
    /// paragraph above it.
    /// </summary>
    static List<DocumentElement> Spaced(List<HtmlBlock> blocks, bool underBlock, bool endsCell)
    {
        var elements = new List<DocumentElement>(blocks.Count);
        for (var i = 0; i < blocks.Count; i++)
        {
            var block = blocks[i];
            elements.Add(
                block.Element ??
                new ParagraphElement
                {
                    Runs = block.Runs,
                    Properties = block.Properties! with
                    {
                        SpacingBeforePoints = SpaceBefore(blocks, i, underBlock),
                        SpacingAfterPoints = SpaceAfter(blocks, i, endsCell)
                    }
                });
        }

        return elements;
    }

    static double SpaceBefore(List<HtmlBlock> blocks, int index, bool underBlock)
    {
        var top = blocks[index].Top;
        if (index == 0)
        {
            // Embedded in a document under a paragraph or a table of it, the first paragraph opens its auto
            // spacing under that as well, which collapses into a larger spacing-after there: Word sets the
            // first line of a chunk 14pt below a paragraph with none after it, and 30pt below one with 30
            // (n-after0, n-after30: a paragraph, a heading and a list alike, in the body, a cell and a header,
            // 2026-12-24). At the top of a cell, a header or a document it has none.
            return top ?? (underBlock ? autoSpacingPoints : 0);
        }

        // A table leaves no spacing-after for the auto top of the block under it to collapse into, so that auto
        // is the block's own Before. html_complex's "3. Lists" heading opened flush against the data table above
        // it, where Word's XPS sets its line 14.0pt below the table (2026-10-28), an 18pt heading taking the full
        // 14 here.
        if (blocks[index - 1] is {Element: TableElement} table)
        {
            return Math.Max(top ?? autoSpacingPoints, table.Bottom ?? 0);
        }

        return top ?? 0;
    }

    static double SpaceAfter(List<HtmlBlock> blocks, int index, bool endsCell)
    {
        var block = blocks[index];
        if (index == blocks.Count - 1)
        {
            // Word's auto spacing under a <p> or a heading stops at the cell's edge, where a list keeps its own.
            return block.Bottom ?? (endsCell && block.List == null ? 0 : autoSpacingPoints);
        }

        var next = blocks[index + 1];
        if (next.Element != null)
        {
            return Math.Max(block.Bottom ?? autoSpacingPoints, next.Top ?? 0);
        }

        // Word's own list rows measure the bare line box (30.5px at 150 DPI against the line's own ~30px, where a
        // 4pt item spacing overshot to 38.5), and the pitch runs uniform straight through every nesting level
        // (html_nested_lists' six items land on one 30.5px grid).
        if (block.List != null &&
            block.List == next.List)
        {
            return block.Bottom ?? 0;
        }

        // The auto over the next paragraph is written here, so a smaller declared space gives way to it.
        if (next.Top == null)
        {
            return Math.Max(block.Bottom ?? autoSpacingPoints, autoSpacingPoints);
        }

        return block.Bottom ?? autoSpacingPoints;
    }
}
