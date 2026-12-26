using S = OfficeOpenXml.Spreadsheet;

/// <summary>
/// Spec tests for Excel's column-width unit (ECMA-376 §18.3.1.13), probed at A4 against printed
/// gridlines. Three properties are pinned:
///
/// It is the widest of the digits 0-9, not the '0' — which only shows on a face with proportional
/// figures. Of the six probed, Corbel alone has a digit wider than its zero (7.691 against 7.534),
/// and taking the maximum moves its predicted width from 2.0% wide to 0.1%.
///
/// As PRINTED it is a whole pixel of the 600-dpi printer: the digit's advance at the printer's whole
/// ppem, rounded (2026-11-29, columns printed over COM stepping 47px a character under Calibri 11, 50
/// under Segoe UI 11, 51 under Century Gothic 11, 56 under Georgia 11 and 46 under Arial 10). That
/// gives every unit fitted to printed gridlines earlier — 7.519 for Calibri 11 where its advance is
/// 7.434, an earlier whole-pixel rounding at 96 dpi having cost up to 5.8% — and
/// <see cref="SheetGridBuilder.MaxDigitWidth"/> is the unrounded advance it is rounded from.
/// </summary>
public class ColumnWidthTests
{
    static double Measure(string family, double sizePoints, Func<string, string?>? fontFallback = null)
    {
        var fontDirectory = ProjectFiles.ProjectDirectory + ".." + "Fonts";
        using var resolver = LayoutFonts.CreateResolver(fontDirectory, fontFallback);
        return SheetGridBuilder.MaxDigitWidth(LayoutFonts.ToDelegate(resolver), family, sizePoints);
    }

    [Test]
    public async Task Calibri11_IsTheExactAdvance_NotSeven()
    {
        var unit = Measure("Calibri", 11);

        await Assert.That(unit).IsEqualTo(7.434).Within(0.01);
    }

    [Test]
    public async Task Corbel11_UsesItsWidestDigit_NotTheZero()
    {
        // Corbel's zero advances 7.534px at 11pt; its widest digit 7.691. Excel's measured unit is
        // 7.685, so only the maximum matches.
        var unit = Measure("Corbel", 11);

        await Assert.That(unit).IsGreaterThan(7.6);
        await Assert.That(unit).IsEqualTo(7.691).Within(0.01);
    }

    /// <summary>
    /// The caller's substitution map decides the unit for a family the directory cannot serve — the
    /// grid has to be measured off the face the painter will draw, and the map is what names it.
    ///
    /// Dropping the map is invisible in both the corpus (no scenario supplies one) and the Blazor app
    /// (its map names Aptos, which is also DefaultFont). It shows the moment they differ: without the
    /// map an unresolvable family measures Aptos at 7.835, with it Georgia at 9.002 — a 15% wider
    /// column, on every output format, since the parse is shared.
    /// </summary>
    [Test]
    public async Task SubstitutedFace_IsMeasuredRatherThanTheDefaultFont()
    {
        var substituted = Measure("No Such Face 9000", 11, _ => "Georgia");
        var unsubstituted = Measure("No Such Face 9000", 11);

        await Assert.That(substituted).IsEqualTo(9.002).Within(0.01);
        await Assert.That(unsubstituted).IsEqualTo(7.835).Within(0.01);
    }

    /// <summary>
    /// And only for a family that genuinely misses: a map is a last resort, not an override, so a
    /// face the directory holds is measured as itself. Arial is in the bundled directory at 8.157.
    /// </summary>
    [Test]
    public async Task ResolvableFace_IgnoresTheSubstitutionMap()
    {
        var unit = Measure("Arial", 11, _ => "Georgia");

        await Assert.That(unit).IsEqualTo(8.157).Within(0.01);
    }

    static ColumnUnit Unit(string family, double sizePoints)
    {
        var fontDirectory = ProjectFiles.ProjectDirectory + ".." + "Fonts";
        using var resolver = LayoutFonts.CreateResolver(fontDirectory, null);
        return ColumnUnit.Of(LayoutFonts.ToDelegate(resolver), family, sizePoints);
    }

    // The digit in whole pixels of the 120-dpi screen and the 600-dpi printer: what Excel's columns
    // step by per character on each
    [Test]
    [Arguments("Calibri", 11, 9, 47)]
    [Arguments("Segoe UI", 11, 10, 50)]
    [Arguments("Century Gothic", 11, 10, 51)]
    [Arguments("Georgia", 11, 11, 56)]
    [Arguments("Arial", 10, 9, 46)]
    [Arguments("Corbel", 11, 9, 48)]
    [Arguments("Consolas", 11, 10, 51)]
    public async Task Unit_IsAWholePixelOnEachDevice(string family, double sizePoints, int screenPixels, int printerPixels)
    {
        var unit = Unit(family, sizePoints);

        await Assert.That(unit.ScreenPixels).IsEqualTo(screenPixels);
        await Assert.That(unit.PrinterPixels).IsEqualTo(printerPixels);
    }

    // A face whose hinting or bitmaps move its digits has GDI's, not its advance rounded (ExcelDigits):
    // each pair read off Excel (2026-11-30), where rounding has a screen digit of 8 for Calibri and Aptos
    // Narrow 9, 10 for Batang 10, 8 for Georgia 7.5 and 7 for Times New Roman 8, and a printer digit of 36
    // for Californian FB 8 and 140 for Verdana 26.5
    [Test]
    [Arguments("Calibri", 9, 7, 38)]
    [Arguments("Aptos Narrow", 9, 7, 38)]
    [Arguments("Batang", 10, 9, 49)]
    [Arguments("Georgia", 7.5, 9, 39)]
    [Arguments("Times New Roman", 8, 6, 34)]
    [Arguments("Californian FB", 8, 7, 35)]
    [Arguments("Verdana", 26.5, 28, 141)]
    public async Task Unit_HasItsHintedDigit(string family, double sizePoints, int screenPixels, int printerPixels)
    {
        var unit = Unit(family, sizePoints);

        await Assert.That(unit.ScreenPixels).IsEqualTo(screenPixels);
        await Assert.That(unit.PrinterPixels).IsEqualTo(printerPixels);
    }

    // GDI's digit on a screen is 112 at 213ppem, and Excel prints 111
    [Test]
    public async Task Unit_IsThePrintersOwnWhereTheTwoDiffer() =>
        await Assert.That(Unit("Tenorite", 25.5).PrinterPixels).IsEqualTo(111);

    // Under 12ppem, 7pt on a 120-dpi screen, Excel's screen digit is the same under every body font,
    // while its printer's is still the font's
    [Test]
    [Arguments(1, 2)]
    [Arguments(2, 2)]
    [Arguments(2.5, 3)]
    [Arguments(3, 3)]
    [Arguments(3.5, 3)]
    [Arguments(4, 4)]
    [Arguments(4.5, 5)]
    [Arguments(5.5, 5)]
    [Arguments(6, 6)]
    [Arguments(6.5, 6)]
    public async Task Unit_OfASmallFontIsNotTheFonts(double sizePoints, int screenPixels)
    {
        foreach (var family in new[]
                 {
                     "Calibri",
                     "Arial Black",
                     "Georgia",
                     "Consolas"
                 })
        {
            await Assert.That(Unit(family, sizePoints).ScreenPixels).IsEqualTo(screenPixels);
        }
    }

    [Test]
    public async Task Unit_OfASmallFontPrintsTheFonts()
    {
        await Assert.That(Unit("Calibri", 6.5).PrinterPixels).IsEqualTo(27);
        await Assert.That(Unit("Arial Black", 6.5).PrinterPixels).IsEqualTo(36);
    }

    // The table is of one face: a substitute of the same name, or another file of it, has its own advance
    // and is rounded, as the grid follows the face the painter draws with. Georgia stands in for Calibri 9
    // here, and is its own 9px rather than the table's 7
    [Test]
    public async Task Unit_OfASubstitutedFaceIsRounded()
    {
        var fontDirectory = ProjectFiles.ProjectDirectory + ".." + "Fonts";
        using var resolver = LayoutFonts.CreateResolver(fontDirectory, null);
        var georgia = LayoutFonts.ToDelegate(resolver)("Georgia", false, false);

        var unit = ColumnUnit.Of((_, _, _) => georgia, "Calibri", 9);

        await Assert.That(unit.ScreenPixels).IsEqualTo(9);
        await Assert.That(unit.PrinterPixels).IsEqualTo(46);
    }

    // A stored width is held in whole screen pixels and printed from them: simple-blue-timesheet-invoice's
    // 14.625-character Segoe UI 11 column is 146px on the screen and 730 on the printer, where 14.625
    // printer digits would be 731; Calibri 11's 16 screen pixels (1.777 characters) print 84
    [Test]
    [Arguments("Segoe UI", 14.625, 730)]
    [Arguments("Calibri", 1.77734375, 84)]
    [Arguments("Calibri", 2.77734375, 131)]
    [Arguments("Georgia", 1.6328125, 92)]
    public async Task Column_PrintsItsScreenPixels(string family, double characters, int printerPixels)
    {
        var points = Unit(family, 11).Points(characters);

        await Assert.That(points).IsEqualTo(printerPixels * 72.0 / 600).Within(1e-9);
    }

    // A zoomed column is its printer pixels at 100%, scaled and rounded to whole pixels again, each column
    // on its own: read off Excel's gridlines (2026-11-30). org-charts-visual's 784px columns are 212 at 27%
    // and not 211.68, and a half rounds up, where 1159 at 150% is 1738.5
    [Test]
    [Arguments("Batang", 10, 16, 27, 212)]
    [Arguments("Batang", 10, 15.5703125, 27, 206)]
    [Arguments("Calibri", 11, 1, 10, 5)]
    [Arguments("Calibri", 11, 1, 50, 24)]
    [Arguments("Calibri", 11, 1, 100, 47)]
    [Arguments("Segoe UI", 11, 14.625, 89, 650)]
    [Arguments("Aptos Narrow", 11, 24.625, 150, 1739)]
    public async Task Column_IsRoundedAgainAtTheZoom(string family, double sizePoints, double characters, int zoom, int printerPixels)
    {
        var points = Unit(family, sizePoints).Points(characters, zoom / 100d);

        await Assert.That(points).IsEqualTo(printerPixels * 72.0 / 600).Within(1e-9);
    }

    // The grid's columns and the drawings' anchors take the same zoomed widths
    [Test]
    public async Task Geometry_IsRoundedAtTheZoomToo()
    {
        var unit = Unit("Calibri", 11);
        var geometry = new SheetGeometry(Sheet(null, null), new(1, 1, 1, 3), 0.27, unit, new(new Dictionary<int, double>(), 15));

        // 418 at 27% is 112.86
        await Assert.That(geometry.TotalWidth).IsEqualTo(3 * 113 * 72.0 / 600).Within(1e-9);
    }

    static S.Worksheet Sheet(uint? baseWidth, double? defaultWidth)
    {
        var format = new S.SheetFormatProperties();
        if (baseWidth is { } characters)
        {
            format.BaseColumnWidth = characters;
        }

        if (defaultWidth is { } width)
        {
            format.DefaultColumnWidth = width;
        }

        return new(format, new S.SheetData());
    }

    // A column the sheet gives no width to is Excel's default: baseColWidth digits (8 unless stated) and
    // their padding, rounded up to eight screen pixels. The printer pixels are read off Excel's own export
    // of each (2026-11-30). Calibri 18's digit is 15px, whose padding is 9: a fixed 5 makes it 128 and not 136
    [Test]
    [Arguments("Calibri", 8, null, 311)]
    [Arguments("Calibri", 9, null, 347)]
    [Arguments("Calibri", 11, null, 418)]
    [Arguments("Calibri", 11, 8u, 418)]
    [Arguments("Calibri", 11, 5u, 292)]
    [Arguments("Calibri", 11, 10u, 543)]
    [Arguments("Calibri", 11, 12u, 627)]
    [Arguments("Calibri", 11, 20u, 1003)]
    [Arguments("Calibri", 18, null, 689)]
    [Arguments("Calibri", 24, null, 889)]
    [Arguments("Arial", 10, null, 409)]
    [Arguments("Corbel", 11, null, 427)]
    [Arguments("Georgia", 11, null, 489)]
    [Arguments("Segoe UI", 11, null, 440)]
    [Arguments("Verdana", 10, null, 463)]
    public async Task Default_IsWorkedOutFromTheBodyFont(string family, double sizePoints, uint? baseWidth, int printerPixels)
    {
        var unit = Unit(family, sizePoints);

        await Assert.That(unit.PrinterPixelsOf(unit.DefaultCharacters(Sheet(baseWidth, null)))).IsEqualTo(printerPixels);
    }

    // A worksheet with no sheetFormatPr at all is the same default
    [Test]
    public async Task Default_OfASheetWithoutAFormat()
    {
        var unit = Unit("Calibri", 11);

        await Assert.That(unit.PrinterPixelsOf(unit.DefaultCharacters(new(new S.SheetData())))).IsEqualTo(418);
    }

    // A stated defaultColWidth is a stored width like a column's own, not rounded to eight pixels, and
    // baseColWidth does not enter it
    [Test]
    [Arguments(8.43, null, 397)]
    [Arguments(9.140625, null, 428)]
    [Arguments(12.5, null, 585)]
    [Arguments(11.7109375, 10u, 548)]
    public async Task Default_StatedByTheSheetIsItsOwn(double defaultWidth, uint? baseWidth, int printerPixels)
    {
        var unit = Unit("Calibri", 11);

        await Assert.That(unit.PrinterPixelsOf(unit.DefaultCharacters(Sheet(baseWidth, defaultWidth)))).IsEqualTo(printerPixels);
    }

    // Drawings resolve their anchors against the same default the grid is built from
    [Test]
    public async Task Default_IsTheGeometrysToo()
    {
        var unit = Unit("Calibri", 11);
        var geometry = new SheetGeometry(Sheet(null, null), new(1, 1, 1, 3), 1, unit, new(new Dictionary<int, double>(), 15));

        await Assert.That(geometry.TotalWidth).IsEqualTo(3 * 418 * 72.0 / 600).Within(1e-9);
    }

    [Test]
    public async Task UnresolvableFace_FallsBackToCalibri()
    {
        // The real resolver substitutes a face for any name, so the fallback branch only fires when
        // resolution genuinely fails — modelled here with a delegate that returns nothing.
        var unit = SheetGridBuilder.MaxDigitWidth((_, _, _) => null, "No Such Face 9000", 11);

        await Assert.That(unit).IsEqualTo(7.434);
    }
}
