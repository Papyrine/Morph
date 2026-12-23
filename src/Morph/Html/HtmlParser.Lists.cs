/// <summary>
/// Reads lists: an item's content is read as any other is, its first paragraph taking the marker (Word-probed
/// 2026-12-24; docs/html-import.md, Lists).
/// </summary>
sealed partial class HtmlParser
{
    // Word's standard list geometry: an item's text is 36pt in for each level, its marker 18pt to its left.
    const double listIndentPoints = 36;

    const double markerIndentPoints = 18;

    // The items that stand in no list, which Word and a browser bullet as one.
    HtmlList? looseItems;

    void ReadList(IElement element, HtmlFlow flow, HtmlBlocks blocks)
    {
        EndLine(flow, blocks);
        MarkItem(flow, blocks);
        ReadBlock(
            element,
            ContainerFlow(element, ParseInlineStyle(element), flow) with
            {
                // Its own margins are none of Word's: only its place in other lists sets it in.
                Indent = flow.Indent + listIndentPoints,
                RightIndent = flow.RightIndent,
                List = new()
                {
                    Outermost = flow.List?.Outermost ?? element,
                    Level = flow.List == null ? 0 : flow.List.Level + 1,
                    Number = element.LocalName == "ol" ? FirstNumber(element) : null
                }
            },
            flow,
            blocks);
    }

    // <ol start="5"> shifts the first ordinal; absent or invalid values start at 1.
    static int FirstNumber(IElement element) =>
        int.TryParse(element.GetAttribute("start"), out var start) ? start : 1;

    void ReadItem(IElement element, HtmlFlow flow, HtmlBlocks blocks)
    {
        EndLine(flow, blocks);
        if (flow.List is not { } list)
        {
            list = looseItems ??= new()
            {
                Outermost = element,
                Level = 0
            };
            flow = flow with
            {
                Indent = flow.Indent + listIndentPoints,
                List = list
            };
        }

        var style = ParseInlineStyle(element);
        var inner = ContainerFlow(element, style, flow) with
        {
            // Text in an item is loose text spaced as an HTML paragraph is.
            Top = null,
            Bottom = null,
            StyleId = null,
            Item = new()
            {
                List = list,
                Marker = list.Number is { } number ? $"{number}." : BulletForLevel(list.Level),
                Top = style?.MarginTopPoints,
                Bottom = style?.MarginBottomPoints
            }
        };
        list.Number++;
        ReadNodes(element.ChildNodes, inner, blocks);
        EndLine(inner, blocks);
        MarkItem(inner, blocks);
    }

    // An item that holds nothing, or that opens with something its marker cannot stand in, has it in an empty line.
    void MarkItem(HtmlFlow flow, HtmlBlocks blocks)
    {
        if (flow.Item is {IsMarked: false})
        {
            AddParagraph([TextRun("", flow)], flow, blocks, endsInBreak: false);
        }
    }

    // Word's own HTML import cycles three bullet glyphs by depth — • U+2022 filled round, ◦ U+25E6 open round,
    // ▪ U+25AA filled square — and repeats from there. Stopping at the open bullet drew html_nested_lists' third
    // level (Item 1.2.1 / 1.2.2) as hollow circles where Word shows small filled squares.
    static string BulletForLevel(int level) => (level % 3) switch
    {
        0 => "•",
        1 => "◦",
        _ => "▪"
    };

    /// <summary>
    /// Gives an item's first paragraph its marker, as real <see cref="NumberingInfo"/>: marker text and w:ilvl-style
    /// level. Modelling the marker as numbering rather than baking it into the run text lets the HTML/Markdown
    /// exporters reconstruct genuine lists and matches how Word itself imports HTML list content.
    /// </summary>
    static ParagraphProperties Marked(ParagraphProperties properties, HtmlListItem item) =>
        properties with
        {
            HangingIndentPoints = markerIndentPoints,
            Numbering = new()
            {
                Text = item.Marker,
                Level = item.List.Level,
                IndentPoints = properties.LeftIndentPoints,
                HangingIndentPoints = markerIndentPoints
            }
        };

    // The marker is drawn in the look of the paragraph's first run, and Word's in the look of the item: where the
    // two part, as in `<li><b>a</b> b</li>`, an empty run holds the item's.
    static List<Run> WithMarkerLook(List<Run> runs, HtmlFlow flow)
    {
        var first = runs[0].Properties;
        var look = flow.Text;
        if (first.FontFamily == look.FontFamily &&
            first.FontSizePoints.Equals(look.FontSizePoints) &&
            first.Bold == look.Bold &&
            first.ColorHex == look.ColorHex)
        {
            return runs;
        }

        return
        [
            new()
            {
                Text = "",
                Properties = look
            },
            ..runs
        ];
    }
}
