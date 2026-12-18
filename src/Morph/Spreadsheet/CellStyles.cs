using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Resolves a cell's <c>s</c> index into the formatting it implies, from the workbook's
/// <c>styles.xml</c>.
///
/// A cell carries no formatting of its own — only an index into <c>cellXfs</c>, which in turn
/// indexes the font, fill, border and number-format tables. Every cell in a column typically shares
/// one index, so the resolved results are cached rather than rebuilt per cell.
/// </summary>
sealed class CellStyles
{
    readonly S.Stylesheet? stylesheet;
    readonly ThemeColors? themeColors;
    readonly Dictionary<uint, CellStyle> cache = [];

    // The tables cellXfs indexes into, materialised once: Elements<T>().ElementAtOrDefault(i) walks
    // the list from its head, so resolving every style that way was quadratic in the table's length.
    readonly S.CellFormat[] formats;
    readonly S.Font[] fonts;
    readonly S.Fill[] fills;
    readonly S.Border[] borders;

    public CellStyles(WorkbookPart workbookPart, ThemeColors? themeColors)
    {
        stylesheet = workbookPart.WorkbookStylesPart?.Stylesheet;
        this.themeColors = themeColors;
        formats = stylesheet?.CellFormats?.Elements<S.CellFormat>().ToArray() ?? [];
        fonts = stylesheet?.Fonts?.Elements<S.Font>().ToArray() ?? [];
        fills = stylesheet?.Fills?.Elements<S.Fill>().ToArray() ?? [];
        borders = stylesheet?.Borders?.Elements<S.Border>().ToArray() ?? [];
    }

    static T? At<T>(T[] items, uint index)
        where T : class =>
        index < items.Length ? items[index] : null;

    /// <summary>The workbook's body font, which sets the default row height and column-width unit.</summary>
    public (string Family, double SizePoints) DefaultFont
    {
        get
        {
            var font = At(fonts, 0);
            return (
                font?.FontName?.Val?.Value ?? DefaultFontSettings.DefaultFont,
                font?.FontSize?.Val?.Value ?? 11);
        }
    }

    public CellStyle Resolve(uint styleIndex)
    {
        if (cache.TryGetValue(styleIndex, out var cached))
        {
            return cached;
        }

        var resolved = Build(styleIndex);
        cache[styleIndex] = resolved;
        return resolved;
    }

    CellStyle Build(uint styleIndex)
    {
        var format = At(formats, styleIndex);
        if (format == null)
        {
            return new();
        }

        var font = At(fonts, format.FontId?.Value ?? 0);
        var fill = At(fills, format.FillId?.Value ?? 0);
        var border = At(borders, format.BorderId?.Value ?? 0);

        return new()
        {
            NumberFormatId = (int) (format.NumberFormatId?.Value ?? 0),
            FormatCode = CustomFormatCode(format.NumberFormatId?.Value),
            FontFamily = font?.FontName?.Val?.Value,
            FontSizePoints = font?.FontSize?.Val?.Value,
            // CT_BooleanProperty: present with no val is on, val="0"/"false" is off (§18.8.2)
            Bold = font?.Bold is { } bold && bold.Val?.Value != false,
            Italic = font?.Italic is { } italic && italic.Val?.Value != false,
            Underline = font?.Underline is { } underline && underline.Val?.Value != S.UnderlineValues.None,
            Strikethrough = font?.Strike is { } strike && strike.Val?.Value != false,
            ColorHex = Resolve(font?.Color),
            BackgroundColorHex = ResolveFill(fill),
            Borders = ResolveBorders(border),
            // applyAlignment gates whether the alignment block is honoured at all; without it a
            // style's inherited alignment applies instead of the one written here.
            HorizontalAlignment = MapHorizontal(format.Alignment?.Horizontal?.Value),
            VerticalAlignment = MapVertical(format.Alignment?.Vertical?.Value),
            WrapText = format.Alignment?.WrapText?.Value == true,
            ShrinkToFit = format.Alignment?.ShrinkToFit?.Value == true,
            IndentLevel = (int) (format.Alignment?.Indent?.Value ?? 0)
        };
    }

    /// <summary>The <c>formatCode</c> for a custom id (164+); builtins carry no code in the file.</summary>
    string? CustomFormatCode(uint? id)
    {
        if (id is not { } value)
        {
            return null;
        }

        return stylesheet?.NumberingFormats?
            .Elements<S.NumberingFormat>()
            .FirstOrDefault(_ => _.NumberFormatId?.Value == value)?
            .FormatCode?.Value;
    }

    /// <summary>
    /// A SpreadsheetML colour, which may be a literal ARGB, a theme index with a tint, or one of the
    /// legacy indexed palette entries.
    /// </summary>
    public string? Resolve(S.ColorType? color) =>
        Resolve(color, themeColors);

    /// <inheritdoc cref="Resolve(S.ColorType?)"/>
    public static string? Resolve(S.ColorType? color, ThemeColors? themeColors)
    {
        if (color == null)
        {
            return null;
        }

        if (color.Rgb?.Value is {Length: >= 6} argb)
        {
            // Stored ARGB; the model wants RGB.
            if (argb.Length == 8)
            {
                return argb[2..];
            }

            return argb;
        }

        if (color.Theme?.Value is { } theme &&
            themeColors != null)
        {
            var name = ThemeColorName(theme);
            var tint = color.Tint?.Value ?? 0;
            var resolved = themeColors.ResolveColor(name);
            if (tint == 0)
            {
                return resolved;
            }

            return ApplyTint(resolved, tint);
        }

        if (color.Indexed?.Value is { } indexed)
        {
            return IndexedPalette.Resolve(indexed);
        }

        return null;
    }

    /// <summary>
    /// Theme slot order in SpreadsheetML is NOT the DrawingML order: slots 0 and 1 are swapped
    /// against 2 and 3, so a cell asking for theme 0 wants the light background, not dark text.
    /// </summary>
    static string ThemeColorName(uint theme) =>
        theme switch
        {
            0 => "lt1",
            1 => "dk1",
            2 => "lt2",
            3 => "dk2",
            4 => "accent1",
            5 => "accent2",
            6 => "accent3",
            7 => "accent4",
            8 => "accent5",
            9 => "accent6",
            10 => "hlink",
            _ => "folHlink"
        };

    /// <summary>
    /// Lightens (positive) or darkens (negative) a colour by Excel's tint rule (ECMA-376 §18.8.19),
    /// which moves the colour's HSL luminance and keeps its hue and saturation. Scaling the channels
    /// instead greyed a pale tint as it darkened: back-to-school-planner's rules are its theme's
    /// lt2, FCF7F3, darkened 50%, which Excel prints orange-brown and the channels made 7E7C7A.
    /// </summary>
    static string? ApplyTint(string? hex, double tint)
    {
        if (hex is not {Length: 6})
        {
            return hex;
        }

        var red = int.Parse(hex.AsSpan(..2), NumberStyles.HexNumber) / 255.0;
        var green = int.Parse(hex.AsSpan(2..4), NumberStyles.HexNumber) / 255.0;
        var blue = int.Parse(hex.AsSpan(4..), NumberStyles.HexNumber) / 255.0;

        var max = Math.Max(red, Math.Max(green, blue));
        var min = Math.Min(red, Math.Min(green, blue));
        var luminance = (max + min) / 2;
        var chroma = max - min;
        var saturation = chroma == 0 ? 0 : chroma / (1 - Math.Abs(2 * luminance - 1));
        var hue = chroma == 0
            ? 0
            : max == red
                ? (green - blue) / chroma % 6
                : max == green
                    ? (blue - red) / chroma + 2
                    : (red - green) / chroma + 4;

        luminance = tint < 0 ? luminance * (1 + tint) : luminance * (1 - tint) + tint;

        var span = (1 - Math.Abs(2 * luminance - 1)) * saturation;
        var second = span * (1 - Math.Abs((hue + 6) % 6 % 2 - 1));
        var (first, middle, last) = ((hue + 6) % 6) switch
        {
            < 1 => (span, second, 0.0),
            < 2 => (second, span, 0.0),
            < 3 => (0.0, span, second),
            < 4 => (0.0, second, span),
            < 5 => (second, 0.0, span),
            _ => (span, 0.0, second)
        };
        var offset = luminance - span / 2;

        static int Channel(double value) => (int) Math.Round(Math.Clamp(value, 0, 1) * 255);
        return $"{Channel(first + offset):X2}{Channel(middle + offset):X2}{Channel(last + offset):X2}";
    }

    string? ResolveFill(S.Fill? fill)
    {
        var pattern = fill?.PatternFill;
        if (pattern == null)
        {
            return null;
        }

        var type = pattern.PatternType?.Value;
        if (type == null || type == S.PatternValues.None)
        {
            return null;
        }

        // For a solid fill the FOREGROUND colour is the fill; bgColor is the pattern's backdrop and
        // is almost always the meaningless "indexed 64" placeholder.
        return Resolve(pattern.ForegroundColor) ?? Resolve(pattern.BackgroundColor);
    }

    CellBorders ResolveBorders(S.Border? border) =>
        new()
        {
            Left = Edge(border?.LeftBorder),
            Right = Edge(border?.RightBorder),
            Top = Edge(border?.TopBorder),
            Bottom = Edge(border?.BottomBorder)
        };

    public BorderEdge Edge(S.BorderPropertiesType? edge)
    {
        var style = edge?.Style?.Value;
        if (style == null || style == S.BorderStyleValues.None)
        {
            return BorderEdge.None;
        }

        return new()
        {
            IsVisible = true,
            WidthPoints = Width(style.Value),
            ColorHex = Resolve(edge?.Color) ?? "000000",
            Style = style == S.BorderStyleValues.Dotted || style == S.BorderStyleValues.Hair
                ? BorderLineStyle.Dotted
                : style == S.BorderStyleValues.Dashed || style == S.BorderStyleValues.MediumDashed
                    ? BorderLineStyle.Dashed
                    : style == S.BorderStyleValues.Double
                        ? BorderLineStyle.Double
                        : BorderLineStyle.Single
        };
    }

    static double Width(S.BorderStyleValues style)
    {
        if (style == S.BorderStyleValues.Thick)
        {
            return 2;
        }

        if (style == S.BorderStyleValues.Medium ||
            style == S.BorderStyleValues.MediumDashed ||
            style == S.BorderStyleValues.Double)
        {
            return 1.5;
        }

        if (style == S.BorderStyleValues.Hair)
        {
            return 0.25;
        }

        return 0.5;
    }

    static TextAlignment? MapHorizontal(S.HorizontalAlignmentValues? alignment)
    {
        if (alignment == null)
        {
            return null;
        }

        if (alignment == S.HorizontalAlignmentValues.Center || alignment == S.HorizontalAlignmentValues.CenterContinuous)
        {
            return TextAlignment.Center;
        }

        if (alignment == S.HorizontalAlignmentValues.Right)
        {
            return TextAlignment.Right;
        }

        if (alignment == S.HorizontalAlignmentValues.Justify || alignment == S.HorizontalAlignmentValues.Distributed)
        {
            return TextAlignment.Justify;
        }

        return TextAlignment.Left;
    }

    static CellVerticalAlignment MapVertical(S.VerticalAlignmentValues? alignment)
    {
        if (alignment == S.VerticalAlignmentValues.Center)
        {
            return CellVerticalAlignment.Center;
        }

        if (alignment == S.VerticalAlignmentValues.Top)
        {
            return CellVerticalAlignment.Top;
        }

        // Excel's default is bottom, unlike a Word table cell.
        return CellVerticalAlignment.Bottom;
    }
}

/// <summary>Everything a cell's style index resolves to.</summary>
sealed record CellStyle
{
    public int NumberFormatId { get; init; }
    public string? FormatCode { get; init; }
    public string? FontFamily { get; init; }
    public double? FontSizePoints { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strikethrough { get; init; }
    public string? ColorHex { get; init; }
    public string? BackgroundColorHex { get; init; }
    public CellBorders Borders { get; init; } = new();
    public TextAlignment? HorizontalAlignment { get; init; }
    public CellVerticalAlignment VerticalAlignment { get; init; } = CellVerticalAlignment.Bottom;
    public bool WrapText { get; init; }

    /// <summary>
    /// Whether the cell's text shrinks to its width: text wider than the cell is set smaller until it
    /// fits, rather than running on over its neighbours, and a number shrinks rather than filling the
    /// cell with <c>#</c>.
    /// </summary>
    public bool ShrinkToFit { get; init; }

    public int IndentLevel { get; init; }

    /// <summary>The effective format code: a custom one if present, else the builtin for the id.</summary>
    public string? EffectiveFormatCode => FormatCode ?? BuiltinNumberFormats.Code(NumberFormatId);
}
