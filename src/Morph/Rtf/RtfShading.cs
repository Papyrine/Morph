namespace Morph;

/// <summary>
/// A shading: its fill and the colour of its pattern by their places in the colour table, how much of the
/// pattern's colour there is in hundredths of a percent, and the pattern's OOXML name where it is a hatch.
/// </summary>
readonly record struct RtfShading(int Fill, int Pattern, int Percent, string? Hatch)
{
    // The shares OOXML has a name for
    static readonly int[] percents = [5, 10, 12, 15, 20, 25, 30, 35, 37, 40, 45, 50, 55, 60, 62, 65, 70, 75, 80, 85, 87, 90, 95];

    /// <summary>The OOXML name of the pattern, <c>clear</c> where the fill is all there is.</summary>
    public string Name
    {
        get
        {
            if (Hatch != null)
            {
                return Hatch;
            }

            var percent = Percent / 100;
            return percent switch
            {
                <= 0 => "clear",
                >= 98 => "solid",
                _ => "pct" + percents.MinBy(_ => Math.Abs(_ - percent))
            };
        }
    }

    /// <summary>The OOXML name of the hatch a control word (<c>bgdkhoriz</c>) asks for, null for another word.</summary>
    public static string? HatchOf(string word) =>
        word switch
        {
            "bghoriz" => "thinHorzStripe",
            "bgvert" => "thinVertStripe",
            "bgfdiag" => "thinReverseDiagStripe",
            "bgbdiag" => "thinDiagStripe",
            "bgcross" => "thinHorzCross",
            "bgdcross" => "thinDiagCross",
            "bgdkhoriz" => "horzStripe",
            "bgdkvert" => "vertStripe",
            "bgdkfdiag" => "reverseDiagStripe",
            "bgdkbdiag" => "diagStripe",
            "bgdkcross" => "horzCross",
            "bgdkdcross" => "diagCross",
            _ => null
        };
}
