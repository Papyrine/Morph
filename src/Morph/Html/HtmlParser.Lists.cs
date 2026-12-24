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
        var level = flow.List == null ? 0 : flow.List.Level + 1;
        var own = StyleMarker(element) ?? TypeMarker(element);
        ReadBlock(
            element,
            ContainerFlow(element, ParseInlineStyle(element), flow) with
            {
                // Its own margins are none of Word's: only its place in other lists sets it in.
                Indent = flow.Indent + listIndentPoints,
                RightIndent = flow.RightIndent,
                Bullet = BulletBelow(own, flow.Bullet),
                List = new()
                {
                    Outermost = flow.List?.Outermost ?? element,
                    Level = level,
                    // <ol start="5"> shifts the first ordinal; absent or invalid values start at 1.
                    Number = AttributeInteger(element, "start") ?? 1,
                    Marker = own ??
                             (element.LocalName == "ol" ? HtmlListMarker.Decimal : flow.Bullet ?? BulletForLevel(level))
                }
            },
            flow,
            blocks);
    }

    // The bullet an element leaves to the lists in it that say none. Word hands a circle and a square on, through
    // lists that are numbered too, and no way of numbering.
    static HtmlListMarker? BulletBelow(HtmlListMarker? own, HtmlListMarker? around) =>
        own switch
        {
            HtmlListMarker.Circle or HtmlListMarker.Square => own,
            HtmlListMarker.Disc => null,
            _ => around
        };

    // What an element's `list-style-type`, or the type in its `list-style`, marks items with; null for one that says
    // none, or a way of numbering that Word has none of and an <ol> then numbers in decimal.
    static HtmlListMarker? StyleMarker(IElement element)
    {
        if (element.GetAttribute("style") is not { } style ||
            !style.Contains("list-style", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var styles = ParseStyleAttribute(style);
        if (styles.TryGetValue("list-style-type", out var type) &&
            MarkerNamed(type) is { } declared)
        {
            return declared;
        }

        return styles
            .GetValueOrDefault("list-style")?
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Select(MarkerNamed)
            .FirstOrDefault(_ => _ != null);
    }

    static HtmlListMarker? MarkerNamed(string name) =>
        name.ToLowerInvariant() switch
        {
            "none" => HtmlListMarker.None,
            "disc" => HtmlListMarker.Disc,
            "circle" => HtmlListMarker.Circle,
            "square" => HtmlListMarker.Square,
            "decimal" or "decimal-leading-zero" => HtmlListMarker.Decimal,
            "lower-alpha" or "lower-latin" => HtmlListMarker.LowerLetter,
            "upper-alpha" or "upper-latin" => HtmlListMarker.UpperLetter,
            "lower-roman" => HtmlListMarker.LowerRoman,
            "upper-roman" => HtmlListMarker.UpperRoman,
            _ => null
        };

    // What a list's or an item's `type` marks items with.
    static HtmlListMarker? TypeMarker(IElement element)
    {
        var type = element.GetAttribute("type")?.Trim();
        return type switch
        {
            null => null,
            "1" => HtmlListMarker.Decimal,
            "a" => HtmlListMarker.LowerLetter,
            "A" => HtmlListMarker.UpperLetter,
            "i" => HtmlListMarker.LowerRoman,
            "I" => HtmlListMarker.UpperRoman,
            _ => MarkerNamed(type) is HtmlListMarker.None or HtmlListMarker.Disc or HtmlListMarker.Circle or HtmlListMarker.Square
                ? MarkerNamed(type)
                : null
        };
    }

    // An attribute's whole number as HTML reads one, whatever follows it: 4 of "4.5".
    static int? AttributeInteger(IElement element, string name)
    {
        var value = element.GetAttribute(name).AsSpan().Trim();
        var length = value is ['-' or '+', ..] ? 1 : 0;
        while (length < value.Length &&
               char.IsAsciiDigit(value[length]))
        {
            length++;
        }

        if (int.TryParse(value[..length], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number))
        {
            return number;
        }

        return null;
    }

    void ReadItem(IElement element, HtmlFlow flow, HtmlBlocks blocks)
    {
        EndLine(flow, blocks);
        if (flow.List is not { } list)
        {
            list = looseItems ??= new()
            {
                Outermost = element,
                Level = 0,
                Number = 1,
                Marker = flow.Bullet ?? HtmlListMarker.Disc
            };
            flow = flow with
            {
                Indent = flow.Indent + listIndentPoints,
                List = list
            };
        }

        // Its number goes on from there, and its type too: the items after a <li type="a"> have letters in Word.
        list.Number = AttributeInteger(element, "value") ?? list.Number;
        list.Marker = TypeMarker(element) ?? list.Marker;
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
                Number = list.Number,
                Marker = StyleMarker(element) ?? list.Marker,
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
        if (flow.Item is {IsMarked: false, Marker: not HtmlListMarker.None})
        {
            AddParagraph([TextRun("", flow)], flow, blocks, endsInBreak: false);
        }
    }

    // Word's own HTML import cycles three bullet glyphs by depth — • U+2022 filled round, ◦ U+25E6 open round,
    // ▪ U+25AA filled square — and repeats from there. Stopping at the open bullet drew html_nested_lists' third
    // level (Item 1.2.1 / 1.2.2) as hollow circles where Word shows small filled squares.
    static HtmlListMarker BulletForLevel(int level) => (level % 3) switch
    {
        0 => HtmlListMarker.Disc,
        1 => HtmlListMarker.Circle,
        _ => HtmlListMarker.Square
    };

    /// <summary>
    /// Gives an item's first paragraph its marker, as real <see cref="NumberingInfo"/>: marker text and w:ilvl-style
    /// level. Modelling the marker as numbering rather than baking it into the run text lets the HTML/Markdown
    /// exporters reconstruct genuine lists and matches how Word itself imports HTML list content. Word's roman
    /// numbers end where its others start.
    /// </summary>
    static ParagraphProperties Marked(ParagraphProperties properties, HtmlListItem item)
    {
        var (format, style) = item.Marker switch
        {
            HtmlListMarker.LowerLetter => (NumberFormatValues.LowerLetter, ListNumberFormat.LowerLetter),
            HtmlListMarker.UpperLetter => (NumberFormatValues.UpperLetter, ListNumberFormat.UpperLetter),
            HtmlListMarker.LowerRoman => (NumberFormatValues.LowerRoman, ListNumberFormat.LowerRoman),
            HtmlListMarker.UpperRoman => (NumberFormatValues.UpperRoman, ListNumberFormat.UpperRoman),
            _ => (NumberFormatValues.Decimal, ListNumberFormat.Decimal)
        };
        return properties with
        {
            HangingIndentPoints = markerIndentPoints,
            Numbering = new()
            {
                Text = item.Marker switch
                {
                    HtmlListMarker.Disc => "•",
                    HtmlListMarker.Circle => "◦",
                    HtmlListMarker.Square => "▪",
                    _ => $"{NumberingParser.FormatNumber(item.Number, format)}."
                },
                Number = item.Marker is HtmlListMarker.Disc or HtmlListMarker.Circle or HtmlListMarker.Square ? null : item.Number,
                Level = item.List.Level,
                IndentPoints = properties.LeftIndentPoints,
                HangingIndentPoints = markerIndentPoints,
                Format = style,
                MarkerRightAligned = item.Marker is HtmlListMarker.LowerRoman or HtmlListMarker.UpperRoman
            }
        };
    }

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
