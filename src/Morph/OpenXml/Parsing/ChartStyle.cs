/// <summary>
/// What the parts of a chart look like where its file does not say: by the number of its style
/// (<c>c:style</c>, 1 to 48), in the theme's colours and the width of its first line. The numbers are six rows
/// of eight. The row says how heavy the lines are, what is outlined, and what the chart stands on: nothing or
/// white in the first four, grey in the fifth and black in the last. The column says what the series take their
/// colours from: greys, the six accents in turn, or shades of one accent.
///
/// Read off PowerPoint 16's own PDFs, and Word 16's and Excel 16's where those differ (2026-12-27), of charts
/// that say nothing of themselves, under all 48 numbers.
/// </summary>
sealed class ChartStyle
{
    /// <summary>The style of a chart that names none.</summary>
    public const int Default = 2;

    /// <summary>The Office theme's accents, for a package with no theme.</summary>
    public static readonly IReadOnlyList<string> OfficeAccents = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

    // How much of the dark colour each grey has, and those that differ where the chart is black
    static readonly double[] greys = [0.88, 0.55, 0.78, 0.92, 0.7, 0.3];
    static readonly double[] greysOnBlack = [0.05, 0.55, 0.78, 0.15, 0.7, 0.3];

    readonly int row;
    readonly int column;
    readonly bool onSlide;
    readonly double thin;
    readonly string dark;
    readonly string light;
    readonly string text;
    readonly IReadOnlyList<string> colors;

    /// <summary>
    /// The style of that number, or the default for one there is none of. A chart on a slide
    /// (<paramref name="onSlide"/>) stands on the slide where one on a page or a sheet stands on white.
    /// </summary>
    public ChartStyle(int number, ThemeColors? theme, bool onSlide)
    {
        if (number is < 1 or > 48)
        {
            number = Default;
        }

        (row, column) = Math.DivRem(number - 1, 8);
        this.onSlide = onSlide;
        theme ??= new();
        thin = theme.LineStyleWidthsEmu.Count > 1 ? theme.LineStyleWidthsEmu[1] / OoxmlUnits.EmusPerPoint : 0.5;
        dark = theme.Dark1;
        light = theme.Light1;
        text = theme.ResolveColor("tx1") ?? dark;
        Accents = [.. OfficeAccents.Select((color, index) => theme.ResolveColor($"accent{index + 1}") ?? color)];
        colors = column switch
        {
            0 => [.. (row == 5 ? greysOnBlack : greys).Select(_ => Tint(dark, _))],
            1 => Accents,
            _ => [Accents[column - 2]]
        };
    }

    /// <summary>The theme's accents.</summary>
    public IReadOnlyList<string> Accents { get; }

    /// <summary>What the chart's text is written in.</summary>
    public string Text => row switch
    {
        4 => dark,
        5 => light,
        _ => text
    };

    /// <summary>
    /// The colour of a series, or of a point where each has its own, out of so many. More than one turn through
    /// the greys or the accents has each turn lighter than the one before, and in shades of one accent each
    /// colour is. How much lighter is in whole percents, rounded down.
    /// </summary>
    public string Color(int index, int count)
    {
        var turns = colors.Count;
        var share = turns > 1
            ? (index / turns + 1d) / (count / turns + 2)
            : (index + 1d) / (count + 1d);
        return Mixed(colors[index % turns], Math.Floor((share * 1.4 - 0.7) * 100 + 1e-9) / 100);
    }

    /// <summary>What a bar, a slice, an area or a bubble of that colour is outlined with; null for nothing.</summary>
    public ChartStroke? Outline(string color) => row switch
    {
        1 => Line(light),
        4 => Line(Shade(
            column switch
            {
                0 => dark,
                1 => color,
                _ => colors[0]
            },
            0.5)),
        _ => null
    };

    /// <summary>The line of a series of that colour.</summary>
    public ChartStroke Series(string color)
    {
        var heavy = row switch
        {
            0 => 3,
            3 => 7,
            _ => 5
        };
        return new(color, heavy * thin, 1, RoundCap: true);
    }

    /// <summary>How large the markers are, in points.</summary>
    public double MarkerSize => row switch
    {
        0 => 5,
        3 => 9,
        _ => 7
    };

    /// <summary>What the markers of a series are, by its place in the chart.</summary>
    public static string MarkerSymbol(int index) => (index % 9) switch
    {
        0 => "diamond",
        1 => "square",
        2 => "triangle",
        3 => "x",
        4 => "star",
        5 => "circle",
        6 => "plus",
        7 => "dot",
        _ => "dash"
    };

    /// <summary>The outline of a marker of that colour.</summary>
    public ChartStroke MarkerOutline(string color) => Line(color);

    /// <summary>A band of a surface chart in that colour, which one drawn as a wireframe has as lines alone.</summary>
    public ChartPoint Band(string color, bool wireframe) =>
        wireframe ? new(null, Line(color), null) : new(new(color), Outline(color), null);

    /// <summary>An axis, its marks and its major gridlines.</summary>
    public ChartStroke Rule => Line(row < 4 ? text : dark);

    /// <summary>A stock chart's high-low lines, and those that join the two plots of a pie of pie.</summary>
    public ChartStroke Join => Line(row switch
    {
        4 when column > 1 => Shade(dark, 0.25),
        4 => dark,
        5 => light,
        _ => text
    });

    /// <summary>An axis's minor gridlines.</summary>
    public ChartStroke MinorRule => Line(Tint(text, row == 5 ? 0.9 : 0.5));

    /// <summary>What the chart stands on.</summary>
    public ChartFill Area => row switch
    {
        5 => new(new(dark), null),
        4 => framed,
        _ => onSlide ? new(null, null) : framed
    };

    ChartFill framed => new(new(light), grey);

    ChartStroke grey => Line(Tint(dark, 0.75));

    /// <summary>
    /// How wide the chart's outline is where the file gives it a colour alone, which it can where the style has
    /// it none.
    /// </summary>
    public double AreaLineWidth => row == 5 ? ChartStroke.PlainWidth : thin;

    /// <summary>What a flat chart's plot stands on, and null for nothing.</summary>
    public ChartPaint? Plot => row < 4 && !onSlide ? new(light) : Walls;

    /// <summary>What the walls and the floor of a 3-D chart are filled with, and null for nothing.</summary>
    public ChartPaint? Walls => row switch
    {
        5 => new(Tint(dark, 0.95)),
        4 => new(column < 2 ? Tint(dark, 0.2) : colors[0]),
        _ => null
    };

    /// <summary>What a 3-D chart's floor is outlined with, as neither of its walls is; null for nothing.</summary>
    public ChartStroke? FloorOutline => row == 5 ? null : grey;

    /// <summary>A stock chart's bar from an opening value up to its close.</summary>
    public ChartFill UpBar => new(
        new(row == 4 || lightAndDark
            ? light
            : column switch
            {
                0 => Tint(dark, 0.25),
                1 => Tint(dark, 0.05),
                _ => Tint(colors[0], 0.25)
            }),
        barOutline);

    /// <summary>A stock chart's bar from an opening value down to its close.</summary>
    public ChartFill DownBar => new(
        new(lightAndDark
            ? dark
            : column switch
            {
                0 => Tint(dark, 0.85),
                1 => Tint(dark, 0.95),
                _ => Shade(colors[0], 0.25)
            }),
        barOutline);

    // The bars of the accents' style on black, whose greys would not be seen
    bool lightAndDark => row == 5 && column == 1;

    ChartStroke? barOutline => row switch
    {
        0 or 1 => Line(text),
        4 => Line(column < 2 ? dark : Shade(colors[0], 0.25)),
        _ => null
    };

    /// <summary>What a bar under its axis is outlined with where it has turned white and has no outline of its own.</summary>
    public ChartStroke InvertedOutline => new(dark, ChartStroke.PlainWidth, 1);

    ChartStroke Line(string color) => new(color, thin, 1);

    // That much of a colour, and the rest white (a:tint) or black (a:shade)
    static string Tint(string color, double share) => Mixed(color, 1 - share);

    static string Shade(string color, double share) => Mixed(color, share - 1);

    // A colour some of the way to white, or by a negative amount to black, in linear light
    static string Mixed(string color, double amount)
    {
        if (!color.TryParse(out var red, out var green, out var blue))
        {
            return color;
        }

        return HexColor.ToHex(Channel(red), Channel(green), Channel(blue));

        byte Channel(byte value)
        {
            var kept = HexColor.ToLinear(value) * (1 - Math.Abs(amount));
            return HexColor.FromLinear(amount > 0 ? kept + amount : kept);
        }
    }
}
