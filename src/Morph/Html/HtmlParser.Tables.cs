/// <summary>
/// What a table and its parts say of themselves by attribute or by style, and its caption (Word-probed 2026-12-24;
/// docs/html-import.md, Tables).
/// </summary>
sealed partial class HtmlParser
{
    static readonly Dictionary<string, string> noStyles = [];

    static Dictionary<string, string> StylesOf(IElement element)
    {
        var style = element.GetAttribute("style");
        if (string.IsNullOrEmpty(style))
        {
            return noStyles;
        }

        return ParseStyleAttribute(style);
    }

    // A table's or a cell's width, its style over its attribute as in Word and every browser.
    static (double? Points, double? Fraction) DeclaredWidth(IElement element, Dictionary<string, string> styles)
    {
        if (styles.TryGetValue("width", out var declared))
        {
            if (HtmlLength.Fraction(declared) is { } fraction and > 0)
            {
                return (null, fraction);
            }

            if (HtmlLength.TryParse(declared, out var points) &&
                points > 0)
            {
                return (points, null);
            }
        }

        return HtmlLength.Dimension(element.GetAttribute("width"));
    }

    // What a table, a row or a cell is filled with, its style over its bgcolor; null where the fill behind it shows.
    static string? FillOf(IElement element, Dictionary<string, string> styles)
    {
        if (styles.TryGetValue("background-color", out var color))
        {
            if (NormalizeColor(color) is { } declared)
            {
                return declared;
            }

            if (color.Equals("transparent", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }
        }

        if (styles.TryGetValue("background", out var background) &&
            BackgroundColor(background) is { } shorthand)
        {
            return shorthand;
        }

        return AttributeColor(element.GetAttribute("bgcolor"));
    }

    // The colour among the values of a `background`, wherever in it that stands.
    static string? BackgroundColor(string background)
    {
        if (NormalizeColor(background) is { } alone)
        {
            return alone;
        }

        return background
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Select(_ => NormalizeColor(_))
            .FirstOrDefault(_ => _ != null);
    }

    // A colour attribute's six digits count without their #, as in Word and every browser.
    static string? AttributeColor(string? value)
    {
        var trimmed = value.AsSpan().Trim();
        if (NormalizeColor(trimmed) is { } color)
        {
            return color;
        }

        if (trimmed.Length == 6 &&
            int.TryParse(trimmed, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _))
        {
            return trimmed.ToString().ToUpperInvariant();
        }

        return null;
    }

    /// <summary>
    /// A cell's declared width is its whole box, what it is padded by included, where a browser adds the padding of
    /// a CSS one: Word sets a cell of 200 pixels 150pt wide padded by 0, 12 or 30pt a side alike. What its column
    /// takes besides is the spacing on both its sides, and once more at the table's edge: 152.25pt in the first
    /// column at the default spacing. html_table_styled's 100px and 200px columns stand 161 and 315px at 150 dpi
    /// in Word, which is that and no padding.
    /// </summary>
    static List<TableRow> WithSpacingInWidths(List<TableRow> rows, double spacing)
    {
        if (spacing <= 0 ||
            !rows.Any(_ => _.Cells.Any(cell => cell.Properties.WidthPoints != null)))
        {
            return rows;
        }

        var columns = ColumnCount(rows);
        return rows
            .Select(_ => _.WithCells(Widened(_.Cells)))
            .ToList();

        List<TableCell> Widened(IReadOnlyList<TableCell> cells)
        {
            var widened = new List<TableCell>(cells.Count);
            var column = 0;
            foreach (var cell in cells)
            {
                var next = column + cell.Properties.GridSpan;
                if (cell.Properties.WidthPoints is { } width)
                {
                    var edges = (column == 0 ? 1 : 0) + (next == columns ? 1 : 0);
                    widened.Add(
                        new()
                        {
                            Content = cell.Content,
                            Properties = cell.Properties with
                            {
                                WidthPoints = width + (2 + edges) * spacing
                            }
                        });
                }
                else
                {
                    widened.Add(cell);
                }

                column = next;
            }

            return widened;
        }
    }

    static int ColumnCount(List<TableRow> rows) =>
        rows.Count == 0 ? 1 : rows.Max(_ => _.Cells.Sum(cell => cell.Properties.GridSpan));

    /// <summary>
    /// A table's captions, each with whether it stands under the rows. Word goes by <c>align="bottom"</c> alone,
    /// where every browser goes by <c>caption-side</c> too, the table's as well as the caption's own.
    /// </summary>
    List<(List<DocumentElement> Content, bool IsBelow)> ReadCaptions(IElement tableElement, Dictionary<string, string> tableStyles, HtmlLineHeight? lineHeight, HtmlFlow around)
    {
        var captions = new List<(List<DocumentElement> Content, bool IsBelow)>();
        foreach (var caption in tableElement.Children.Where(_ => _.LocalName == "caption"))
        {
            var styles = StylesOf(caption);
            var style = ParseInlineStyle(caption);
            var flow = CellFlow(
                caption,
                isHeader: false,
                styles.TryGetValue("color", out var color) ? NormalizeColor(color) : null,
                style?.Alignment ?? TextAlignment.Center,
                lineHeight,
                around) with
            {
                Shading = style?.BackgroundColor
            };
            var content = ReadContent(caption, flow, underBlock: false, endsCell: true);
            if (content.Count == 0)
            {
                continue;
            }

            var side = styles.GetValueOrDefault("caption-side") ??
                       caption.GetAttribute("align") ??
                       tableStyles.GetValueOrDefault("caption-side");
            captions.Add((content, side.AsSpan().Trim().Equals("bottom", StringComparison.OrdinalIgnoreCase)));
        }

        return captions;
    }

    /// <summary>
    /// A caption is a row of the table in Word, over its rows wherever among them it is written: one cell across
    /// every column, in the table's frame and without a rule or a fill of its own. Two in one table Word sets
    /// over each other; each is a row here.
    /// </summary>
    static List<TableRow> WithCaptions(List<TableRow> rows, List<(List<DocumentElement> Content, bool IsBelow)> captions)
    {
        if (captions.Count == 0)
        {
            return rows;
        }

        var columns = ColumnCount(rows);
        return
        [
            ..captions.Where(_ => !_.IsBelow).Select(_ => Row(_.Content)),
            ..rows,
            ..captions.Where(_ => _.IsBelow).Select(_ => Row(_.Content))
        ];

        TableRow Row(List<DocumentElement> content) =>
            new()
            {
                IsCaption = true,
                Cells =
                [
                    new()
                    {
                        Content = content,
                        Properties = new()
                        {
                            GridSpan = columns,
                            Borders = new(),
                            VerticalAlignment = CellVerticalAlignment.Center
                        }
                    }
                ]
            };
    }
}
