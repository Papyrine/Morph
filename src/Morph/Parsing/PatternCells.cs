/// <summary>
/// The cells of DrawingML's preset patterns (<c>ST_PresetPatternVal</c>): eight rows of eight pixels.
/// </summary>
/// <remarks>
/// Read off PowerPoint 16's export at 3840 pixels across (2026-12-24), where a pattern pixel is three of
/// the picture's: every cell of a box agreed on every one of its pixels, for all 54. Three of them, the thin
/// lines corner to corner (dnDiag, upDiag and diagCross), have their lines smoothed: 21 and 191 of 255 for
/// black on white, on a line and beside it, at 1280 pixels across as at 3840.
/// </remarks>
static class PatternCells
{
    /// <summary>The pixels along each side of a cell.</summary>
    public const int Size = 8;

    // What Office draws for an a:pattFill that names no pattern
    const string fallback = "pct5";

    // A byte a row from the top, its high bit the leftmost pixel, set where the foreground shows
    static readonly Dictionary<string, ulong> cells = new(StringComparer.Ordinal)
    {
        ["pct5"] = 0x80_00_00_00_08_00_00_00,
        ["pct10"] = 0x80_00_08_00_80_00_08_00,
        ["pct20"] = 0x88_00_22_00_88_00_22_00,
        ["pct25"] = 0x88_22_88_22_88_22_88_22,
        ["pct30"] = 0xAA_44_AA_11_AA_44_AA_11,
        ["pct40"] = 0xAA_55_AA_51_AA_55_AA_15,
        ["pct50"] = 0xAA_55_AA_55_AA_55_AA_55,
        ["pct60"] = 0xEE_55_BB_55_EE_55_BB_55,
        ["pct70"] = 0x77_DD_77_DD_77_DD_77_DD,
        ["pct75"] = 0x77_FF_DD_FF_77_FF_DD_FF,
        ["pct80"] = 0xEF_FF_FE_FF_EF_FF_FE_FF,
        ["pct90"] = 0xFF_FF_FF_F7_FF_FF_FF_7F,
        ["horz"] = 0xFF_00_00_00_00_00_00_00,
        ["vert"] = 0x80_80_80_80_80_80_80_80,
        ["ltHorz"] = 0xFF_00_00_00_FF_00_00_00,
        ["ltVert"] = 0x88_88_88_88_88_88_88_88,
        ["dkHorz"] = 0xFF_FF_00_00_FF_FF_00_00,
        ["dkVert"] = 0xCC_CC_CC_CC_CC_CC_CC_CC,
        ["narHorz"] = 0xFF_00_FF_00_FF_00_FF_00,
        ["narVert"] = 0x55_55_55_55_55_55_55_55,
        ["dashHorz"] = 0xF0_00_00_00_0F_00_00_00,
        ["dashVert"] = 0x80_80_80_80_08_08_08_08,
        ["cross"] = 0xFF_80_80_80_80_80_80_80,
        ["dnDiag"] = 0x80_40_20_10_08_04_02_01,
        ["upDiag"] = 0x01_02_04_08_10_20_40_80,
        ["ltDnDiag"] = 0x88_44_22_11_88_44_22_11,
        ["ltUpDiag"] = 0x11_22_44_88_11_22_44_88,
        ["dkDnDiag"] = 0xCC_66_33_99_CC_66_33_99,
        ["dkUpDiag"] = 0x33_66_CC_99_33_66_CC_99,
        ["wdDnDiag"] = 0xC1_E0_70_38_1C_0E_07_83,
        ["wdUpDiag"] = 0x83_07_0E_1C_38_70_E0_C1,
        ["dashDnDiag"] = 0x00_00_88_44_22_11_00_00,
        ["dashUpDiag"] = 0x00_00_11_22_44_88_00_00,
        ["diagCross"] = 0x81_42_24_18_18_24_42_81,
        ["smCheck"] = 0x99_66_66_99_99_66_66_99,
        ["lgCheck"] = 0xF0_F0_F0_F0_0F_0F_0F_0F,
        ["smGrid"] = 0xFF_88_88_88_FF_88_88_88,
        ["lgGrid"] = 0xFF_80_80_80_80_80_80_80,
        ["dotGrid"] = 0xAA_00_80_00_80_00_80_00,
        ["smConfetti"] = 0x80_08_40_02_10_01_20_04,
        ["lgConfetti"] = 0xB1_30_03_1B_D8_C0_0C_8D,
        ["horzBrick"] = 0xFF_80_80_80_FF_08_08_08,
        ["diagBrick"] = 0x01_02_04_08_18_24_42_81,
        ["solidDmnd"] = 0x10_38_7C_FE_7C_38_10_00,
        ["openDmnd"] = 0x82_44_28_10_28_44_82_01,
        ["dotDmnd"] = 0x80_00_22_00_08_00_22_00,
        ["plaid"] = 0xAA_55_AA_55_F0_F0_F0_F0,
        ["sphere"] = 0x77_89_8F_8F_77_98_F8_F8,
        ["weave"] = 0x88_54_22_45_88_14_22_51,
        ["divot"] = 0x00_10_08_10_00_80_01_80,
        ["shingle"] = 0x03_84_48_30_0C_02_01_01,
        ["wave"] = 0x00_18_25_C0_00_18_25_C0,
        ["trellis"] = 0xFF_66_FF_99_FF_66_FF_99,
        ["zigZag"] = 0x81_42_24_18_81_42_24_18
    };

    // The patterns whose lines are smoothed, and the foreground's share of a pixel on a line and beside one
    static readonly HashSet<string> smoothed =
    [
        with(StringComparer.Ordinal),
        "dnDiag",
        "upDiag",
        "diagCross"
    ];

    const double onLine = 234 / 255.0;

    const double besideLine = 64 / 255.0;

    /// <summary>The patterns there are cells for.</summary>
    public static IReadOnlyCollection<string> Presets => cells.Keys;

    /// <summary>
    /// How much of each pixel of the pattern's cell is its foreground, 0..1, a row at a time.
    /// </summary>
    public static double[] Shares(string preset)
    {
        var cell = cells.TryGetValue(preset, out var known) ? known : cells[fallback];
        var shares = new double[Size * Size];
        for (var i = 0; i < shares.Length; i++)
        {
            shares[i] = IsSet(i % Size, i / Size) ? 1 : 0;
        }

        if (smoothed.Contains(preset))
        {
            for (var i = 0; i < shares.Length; i++)
            {
                var column = i % Size;
                var row = i / Size;
                if (shares[i] > 0)
                {
                    shares[i] = onLine;
                }
                else if (IsSet(column + 1, row) ||
                         IsSet(column + Size - 1, row))
                {
                    shares[i] = besideLine;
                }
            }
        }

        return shares;

        bool IsSet(int column, int row) =>
            (cell >> (63 - row * Size - column % Size) & 1) == 1;
    }

    /// <summary>
    /// The pixels of a cell that are at one share, as rectangles in pattern pixels: runs along a row, and
    /// equal runs under one another joined.
    /// </summary>
    public static IReadOnlyList<(int X, int Y, int Width, int Height)> Rectangles(double[] shares, double share)
    {
        var rectangles = new List<(int X, int Y, int Width, int Height)>();
        for (var row = 0; row < Size; row++)
        {
            var column = 0;
            while (column < Size)
            {
                if (shares[row * Size + column] != share)
                {
                    column++;
                    continue;
                }

                var start = column;
                while (column < Size &&
                       shares[row * Size + column] == share)
                {
                    column++;
                }

                var above = rectangles.FindIndex(_ => _.X == start &&
                                                      _.Width == column - start &&
                                                      _.Y + _.Height == row);
                if (above < 0)
                {
                    rectangles.Add((start, row, column - start, 1));
                }
                else
                {
                    rectangles[above] = rectangles[above] with
                    {
                        Height = rectangles[above].Height + 1
                    };
                }
            }
        }

        return rectangles;
    }
}
