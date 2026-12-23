using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A workbook's colours: what a SpreadsheetML colour comes to under its theme and its palette, and the one
/// colour a cell's pattern fill is drawn as.
///
/// Read off Excel (16.0 build 20625, 2026-12-24) over COM, with <c>DisplayFormat</c> and from the page it
/// saves: a tint applies to a literal and an indexed colour as it does to a theme's; a palette of the
/// workbook's own (<c>indexedColors</c>) stands for the whole of the default one, 0 to 7 included, the
/// entries it stops short of keeping their defaults; and index 65, the window's background, is white, in
/// a font too, and takes a tint, where 64, its text, takes none.
/// </summary>
sealed class CellColors(ThemeColors? themeColors, S.Stylesheet? stylesheet)
{
    const uint automaticText = 64;
    const uint automaticBackground = 65;
    const string black = "000000";
    const string white = "FFFFFF";

    readonly string?[] palette = stylesheet?
        .GetFirstChild<S.Colors>()?
        .GetFirstChild<S.IndexedColors>()?
        .Elements<S.RgbColor>()
        .Select(_ => Literal(_.Rgb?.Value))
        .ToArray() ?? [];

    /// <summary>
    /// A SpreadsheetML colour, which may be a literal ARGB, a theme index or one of the legacy indexed
    /// palette entries, each with a tint. Null for one that says to use the default.
    /// </summary>
    public string? Resolve(S.ColorType? color)
    {
        if (color == null ||
            Base(color) is not { } hex)
        {
            return null;
        }

        if (color.Tint?.Value is { } tint and not 0)
        {
            return ApplyTint(hex, tint);
        }

        return hex;
    }

    string? Base(S.ColorType color)
    {
        if (Literal(color.Rgb?.Value) is { } literal)
        {
            return literal;
        }

        if (color.Theme?.Value is { } theme &&
            themeColors != null)
        {
            return themeColors.ResolveColor(ThemeColorName(theme));
        }

        return color.Indexed?.Value switch
        {
            null or automaticText => null,
            automaticBackground => white,
            { } index when index < palette.Length => palette[index],
            { } index => IndexedPalette.Resolve(index)
        };
    }

    // Stored ARGB; the model wants RGB.
    static string? Literal(string? argb) =>
        argb switch
        {
            {Length: 8} => argb[2..],
            {Length: >= 6} => argb,
            _ => null
        };

    /// <summary>
    /// The colour of a cell style's fill, or null for none. A solid fill is its FOREGROUND colour, and
    /// white when that is left to the default, whatever its background: Excel draws no more of one.
    /// </summary>
    public string? Fill(S.PatternFill? fill)
    {
        if (fill?.PatternType?.Value is not { } type ||
            type == S.PatternValues.None)
        {
            return null;
        }

        if (type != S.PatternValues.Solid)
        {
            return Pattern(fill, type);
        }

        if (IsAutomatic(fill.ForegroundColor))
        {
            return white;
        }

        return Resolve(fill.ForegroundColor);
    }

    /// <summary>
    /// The colour a differential format fills with, a conditional rule's or a table style's, or null for
    /// one it does not state. A solid fill states it in <c>bgColor</c>, the reverse of a cell style's —
    /// one of the few places SpreadsheetML swaps the two.
    /// </summary>
    public string? DifferentialFill(S.PatternFill? fill)
    {
        if (fill?.PatternType?.Value is { } type &&
            type != S.PatternValues.None &&
            type != S.PatternValues.Solid)
        {
            return Pattern(fill, type);
        }

        return Resolve(fill?.BackgroundColor) ?? Resolve(fill?.ForegroundColor);
    }

    /// <summary>
    /// A pattern as the one colour it comes to from a distance: its own colour over its background's, by
    /// how much of the cell it covers. construction-proposal's <c>lightUp</c> cells are hatched EBEEF2
    /// over F5F9FE, and average F2F6FB across Excel's printed page, a quarter of the way.
    /// </summary>
    string? Pattern(S.PatternFill fill, S.PatternValues type)
    {
        var over = IsAutomatic(fill.ForegroundColor) ? black : Resolve(fill.ForegroundColor);
        var under = fill.BackgroundColor?.Indexed?.Value == automaticText
            ? black
            : IsAutomatic(fill.BackgroundColor)
                ? white
                : Resolve(fill.BackgroundColor);
        if (Channels(over) is not { } top ||
            Channels(under) is not { } bottom)
        {
            return over ?? under;
        }

        var share = coverage.GetValueOrDefault(type, 1);
        int Mixed(int above, int below) => (int) Math.Round(below + (above - below) * share, MidpointRounding.AwayFromZero);
        return $"{Mixed(top.Red, bottom.Red):X2}{Mixed(top.Green, bottom.Green):X2}{Mixed(top.Blue, bottom.Blue):X2}";
    }

    // How much of its cell each pattern covers. Excel's patterns repeat every four pixels, a light one
    // drawing one line in four and a dark one two; the greys are named by it, 6.25% to 75%.
    static readonly Dictionary<S.PatternValues, double> coverage = new()
    {
        [S.PatternValues.Gray0625] = 0.0625,
        [S.PatternValues.Gray125] = 0.125,
        [S.PatternValues.LightGray] = 0.25,
        [S.PatternValues.MediumGray] = 0.5,
        [S.PatternValues.DarkGray] = 0.75,
        [S.PatternValues.LightHorizontal] = 0.25,
        [S.PatternValues.LightVertical] = 0.25,
        [S.PatternValues.LightDown] = 0.25,
        [S.PatternValues.LightUp] = 0.25,
        [S.PatternValues.LightGrid] = 0.4375,
        [S.PatternValues.LightTrellis] = 0.375,
        [S.PatternValues.DarkHorizontal] = 0.5,
        [S.PatternValues.DarkVertical] = 0.5,
        [S.PatternValues.DarkDown] = 0.5,
        [S.PatternValues.DarkUp] = 0.5,
        [S.PatternValues.DarkGrid] = 0.5,
        [S.PatternValues.DarkTrellis] = 0.75
    };

    static bool IsAutomatic(S.ColorType? color) =>
        color == null ||
        color.Auto?.Value == true ||
        color.Indexed?.Value == automaticText;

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

    static (int Red, int Green, int Blue)? Channels(string? hex)
    {
        if (hex is {Length: 6} &&
            int.TryParse(hex, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var value))
        {
            return (value >> 16, value >> 8 & 0xFF, value & 0xFF);
        }

        return null;
    }

    /// <summary>
    /// Lightens (positive) or darkens (negative) a colour by Excel's tint rule (ECMA-376 §18.8.19),
    /// which moves the colour's HSL luminance and keeps its hue and saturation. Scaling the channels
    /// instead greyed a pale tint as it darkened: back-to-school-planner's rules are its theme's
    /// lt2, FCF7F3, darkened 50%, which Excel prints orange-brown and the channels made 7E7C7A.
    /// Excel's own, over fifteen colours and sixteen tints, are within two levels of 255 of this.
    /// </summary>
    static string ApplyTint(string hex, double tint)
    {
        if (Channels(hex) is not { } channels)
        {
            return hex;
        }

        var red = channels.Red / 255.0;
        var green = channels.Green / 255.0;
        var blue = channels.Blue / 255.0;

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
}
