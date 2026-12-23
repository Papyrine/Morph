/// <summary>
/// The measurement units OOXML stores lengths in, and the conversions to the points everything
/// downstream of the parsers works in.
/// </summary>
/// <remarks>
/// <para>
/// One home for the constants because they were being re-declared per file: <c>emusPerPoint</c>
/// appeared as a local <c>const</c> in eleven of them (spelled <c>12700</c> in some and
/// <c>914400.0 / 72.0</c> in others — the same number), and <c>twipsPerPoint</c> in the parser
/// alongside sixty hand-written divisions by it.
/// </para>
/// <para>
/// The conversions are extension methods on the OpenXML value types rather than free functions so
/// that the absent-value check travels with them. The shape they replace was
/// <c>if (x?.HasValue == true) { y = double.Parse(x.Value!) / twipsPerPoint; }</c> — four lines, of
/// which three are ceremony.
/// </para>
/// </remarks>
static class OoxmlUnits
{
    /// <summary>EMUs (English Metric Units) per point. 914400 per inch, 72 points per inch.</summary>
    public const double EmusPerPoint = 914400.0 / 72.0;

    /// <summary>
    /// <see cref="EmusPerPoint"/> as a float, for the backends that scale stroke widths in single
    /// precision. Kept as its own constant rather than a cast of the double so those divisions stay
    /// float-for-float: converting the operand up to double and the quotient back can land a ULP
    /// away, which is invisible in a stroke width but not in a rasterised pixel.
    /// </summary>
    public const float EmusPerPointF = 12700f;

    /// <summary>Twips (twentieths of a point) per point.</summary>
    public const double TwipsPerPoint = 20.0;

    /// <summary>Converts EMUs to points.</summary>
    public static double EmuToPoints(this long emus) => emus / EmusPerPoint;

    /// <summary>Converts EMUs (as double) to points. Used when EMU values have been scaled.</summary>
    public static double EmuToPoints(this double emus) => emus / EmusPerPoint;

    /// <summary>Converts twips to points.</summary>
    public static double TwipsToPoints(this double twips) => twips / TwipsPerPoint;

    /// <summary>Converts twips to points.</summary>
    public static double TwipsToPoints(this int twips) => twips / TwipsPerPoint;

    /// <summary>
    /// Converts a twip-valued attribute to points, or null when the attribute is absent.
    /// </summary>
    /// <remarks>
    /// The OOXML twip attributes (<c>w:spacing/@w:before</c>, <c>w:pgSz/@w:w</c> and the rest) are
    /// <c>ST_TwipsMeasure</c> / <c>ST_SignedTwipsMeasure</c>: a union of a plain number of twips and an
    /// <c>ST_UniversalMeasure</c> carrying its own unit (<c>"2.5cm"</c>, <c>"1in"</c>, <c>"12pt"</c> —
    /// ECMA-376 Part 1 §22.9.2.14, §22.9.2.15, §22.9.2.16), so both are read
    /// (<see cref="TryParseTwipsMeasure"/>). The text is read rather than the typed value because the SDK
    /// types some of them as integers (<c>w:pgSz</c>, <c>w:tab/@w:pos</c>), and an integer has no value at
    /// all for <c>"612pt"</c>, which is how Word writes the page of a Strict file. A value that is neither
    /// is treated as absent rather than failing the whole parse.
    /// </remarks>
    public static double? TwipsToPoints(this OpenXmlSimpleType? value) =>
        TwipsToPoints(value?.InnerText);

    /// <inheritdoc cref="TwipsToPoints(OpenXmlSimpleType)"/>
    public static double? TwipsToPoints(string? value)
    {
        if (value != null &&
            TryParseTwipsMeasure(value, out var points))
        {
            return points;
        }

        return null;
    }

    /// <summary>
    /// A <c>w:spacing/@w:line</c> under the auto rule as the multiple of a line it stands for: 240ths of a
    /// line, which Word writes as the points the same number of twips makes in a Strict file
    /// (<c>w:line="12.95pt"</c> for its default 259, not a line 12.95pt high). Null when unreadable.
    /// </summary>
    public static double? LineMultiple(this StringValue? line)
    {
        if (line.TwipsToPoints() is { } points)
        {
            return points * TwipsPerPoint / 240;
        }

        return null;
    }

    /// <summary>
    /// A width given as a share of what holds it (<c>w:tblW</c> or <c>w:tcW</c> with
    /// <c>w:type="pct"</c>), as a fraction: a plain number is fiftieths of a percent, and one with a
    /// percent sign, as Word writes in a Strict file, is that percentage (ECMA-376 Part 1 §17.18.90).
    /// Null when unreadable or not above zero.
    /// </summary>
    public static double? WidthFraction(this StringValue? value)
    {
        var text = value?.Value ?? "";
        var whole = text.EndsWith('%') ? 100.0 : 5000;
        if (double.TryParse(text.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out var share) &&
            share > 0)
        {
            return share / whole;
        }

        return null;
    }

    /// <summary>
    /// Parses an <c>ST_TwipsMeasure</c> / <c>ST_SignedTwipsMeasure</c> to points: a bare number is
    /// twips, and a number followed by one of <c>ST_UniversalMeasure</c>'s units (<c>mm</c>, <c>cm</c>,
    /// <c>in</c>, <c>pt</c>, <c>pc</c>, <c>pi</c>) is a length in that unit. False for anything else,
    /// a percentage included.
    /// </summary>
    public static bool TryParseTwipsMeasure(CharSpan value, out double points) =>
        TryParseMeasure(value, TwipsPerPoint, out points);

    // A measure whose bare number counts perPoint to the point: twips, or half-points
    static bool TryParseMeasure(CharSpan value, double perPoint, out double points)
    {
        var span = value.Trim();
        if (span.Length > 2 &&
            char.IsAsciiLetter(span[^1]) &&
            char.IsAsciiLetter(span[^2]))
        {
            if (double.TryParse(span[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var measure) &&
                double.IsFinite(measure) &&
                UniversalToPoints(measure, span[^2..]) is { } converted)
            {
                points = converted;
                return true;
            }

            points = 0;
            return false;
        }

        // "NaN" and "Infinity" parse, and would travel into the page's geometry
        if (double.TryParse(span, NumberStyles.Float, CultureInfo.InvariantCulture, out var count) &&
            double.IsFinite(count))
        {
            points = count / perPoint;
            return true;
        }

        points = 0;
        return false;
    }

    // A length in one of ST_UniversalMeasure's units (§22.9.2.16), in points
    static double? UniversalToPoints(double measure, CharSpan unit)
    {
        if (unit.Equals("pt", StringComparison.OrdinalIgnoreCase))
        {
            return measure;
        }

        if (unit.Equals("pc", StringComparison.OrdinalIgnoreCase) ||
            unit.Equals("pi", StringComparison.OrdinalIgnoreCase))
        {
            return measure * 12;
        }

        if (unit.Equals("in", StringComparison.OrdinalIgnoreCase))
        {
            return measure * 72;
        }

        if (unit.Equals("cm", StringComparison.OrdinalIgnoreCase))
        {
            return measure * 72 / 2.54;
        }

        if (unit.Equals("mm", StringComparison.OrdinalIgnoreCase))
        {
            return measure * 72 / 25.4;
        }

        return null;
    }

    /// <summary>Converts half-points (used by w:sz, w:kern, w:position) to points.</summary>
    public static double HalfPointsToPoints(this double halfPoints) => halfPoints / 2.0;

    /// <summary>Converts half-points (used by w:sz, w:kern, w:position) to points.</summary>
    public static double HalfPointsToPoints(this int halfPoints) => halfPoints / 2.0;

    /// <summary>Converts half-points (used by w:sz, w:kern, w:position) to points.</summary>
    public static double HalfPointsToPoints(this uint halfPoints) => halfPoints / 2.0;

    /// <summary>
    /// Converts an attribute in half-points to points, or null when it is absent or unreadable. Like the
    /// twip-valued ones it may carry its own unit instead (<c>ST_HpsMeasure</c>, <c>ST_SignedHpsMeasure</c>).
    /// </summary>
    public static double? HalfPointsToPoints(this OpenXmlSimpleType? value)
    {
        if (value?.InnerText is { } text &&
            TryParseMeasure(text, 2, out var points))
        {
            return points;
        }

        return null;
    }

    /// <summary>Word's largest font size, in points — the cap its own UI and file format stop at.</summary>
    public const double MaxFontSizePoints = 1638.0;

    /// <summary>
    /// Parses a <c>w:sz</c> / <c>w:szCs</c> half-point font size into points, or null when the
    /// attribute is unusable and the size should be inherited instead.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <c>w:sz</c> is <c>ST_HpsMeasure</c> — an UNSIGNED half-point measure — so zero, a negative
    /// value and a non-numeric one are all out of schema, and Word caps the range it will honour at
    /// <see cref="MaxFontSizePoints"/> regardless. Nothing downstream re-checks the number, so this
    /// is the only place the range is enforced.
    /// </para>
    /// <para>
    /// It has to be enforced somewhere, because a font size is not just a glyph height — it is the
    /// multiplier on every advance width in the paragraph, so an absurd one propagates into the pen
    /// position. <c>w:sz="-2147483647"</c> puts the pen at roughly -5.7e8pt after a single
    /// character; a tab leader following it then spans that whole distance and the painters tile it
    /// with 166 million dots, exhausting memory. Rejecting the value here keeps the pen in a range
    /// the rest of the engine was written for — the painters bound the tiling as well, so neither
    /// layer relies on the other.
    /// </para>
    /// </remarks>
    public static double? FontSizeHalfPointsToPoints(string? halfPoints)
    {
        if (halfPoints == null ||
            !TryParseMeasure(halfPoints, 2, out var points) ||
            points <= 0)
        {
            return null;
        }

        return Math.Min(points, MaxFontSizePoints);
    }
}
