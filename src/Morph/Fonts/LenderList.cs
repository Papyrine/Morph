/// <summary>
/// The families one block's characters are borrowed from, in order, for each kind of font that lacks them
/// (<see cref="GlyphLenders"/>).
/// </summary>
sealed class LenderList
{
    readonly string[] sans;
    readonly string[] serif;
    readonly string[] fixedPitch;

    /// <summary>
    /// A list that differs between the kinds only in the text faces it names: Arial, Calibri and MS Gothic
    /// for a sans face are Times New Roman, Cambria and MS Mincho for a serif one.
    /// </summary>
    public LenderList(params string[] sans) :
        this(sans, [.. sans.Select(Serif)])
    {
    }

    public LenderList(string[] sans, string[] serif)
    {
        this.sans = sans;
        this.serif = serif;
        fixedPitch = [.. serif.Select(FixedPitch).Distinct()];
    }

    public IReadOnlyList<string> For(FontKind kind) =>
        kind switch
        {
            FontKind.Sans => sans,
            FontKind.Fixed => fixedPitch,
            _ => serif
        };

    static string Serif(string family) =>
        family switch
        {
            "Arial" => "Times New Roman",
            "Calibri" => "Cambria",
            "MS Gothic" => "MS Mincho",
            _ => family
        };

    static string FixedPitch(string family) =>
        family is "Times New Roman" or "Cambria" ? "Courier New" : family;
}
