/// <summary>
/// <c>a:pattFill</c> read from a slide, and what it leaves out as PowerPoint 16 fills it in (2026-12-24).
/// </summary>
public class PatternFillTests
{
    const string brick = """<a:pattFill prst="horzBrick"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="0000FF"/></a:bgClr></a:pattFill>""";

    static readonly PatternFill expected = new()
    {
        Preset = "horzBrick",
        ForeColorHex = "FF0000",
        BackColorHex = "0000FF"
    };

    static FloatingShapeElement Shape(string fill, string preset = "rect") =>
        (FloatingShapeElement) TestDeck.Parse(TestDeck.Shape(fill, preset: preset)).Single();

    [Test]
    public async Task A_shape_has_its_pattern()
    {
        await Assert.That(Shape(brick).Pattern).IsEqualTo(expected);
        await Assert.That(Shape(brick).Gradient).IsNull();
        await Assert.That(Shape(brick).HasFill).IsTrue();
    }

    [Test]
    public async Task What_it_leaves_out_is_a_sparse_black_on_white()
    {
        var pattern = Shape("<a:pattFill/>").Pattern!;

        await Assert.That(pattern).IsEqualTo(new PatternFill
        {
            Preset = "pct5",
            ForeColorHex = "000000",
            BackColorHex = "FFFFFF"
        });
    }

    [Test]
    public async Task Each_colour_has_its_own_opacity()
    {
        var pattern = Shape("""<a:pattFill prst="cross"><a:fgClr><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:fgClr><a:bgClr><a:srgbClr val="0000FF"><a:alpha val="25000"/></a:srgbClr></a:bgClr></a:pattFill>""").Pattern!;

        await Assert.That(pattern.ForeAlpha).IsEqualTo(0.5);
        await Assert.That(pattern.BackAlpha).IsEqualTo(0.25);
    }

    [Test]
    public async Task A_text_box_has_its_pattern()
    {
        var box = (FloatingTextBoxElement) TestDeck.Parse(TestDeck.Shape(brick, "Text")).Single();

        await Assert.That(box.Pattern).IsEqualTo(expected);
        await Assert.That(box.Chrome()!.Pattern).IsEqualTo(expected);
    }

    // The theme's fill style, in the colour that refers to it
    [Test]
    public async Task A_theme_fill_can_be_a_pattern()
    {
        const string plain = """<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>""";
        const string style = """<p:style><a:lnRef idx="0"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="2"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/></p:style>""";
        var shape = (FloatingShapeElement) TestDeck.Parse(
            new TestSlide(TestDeck.Shape("", style: style))
            {
                Fills = plain + """<a:pattFill prst="pct50"><a:fgClr><a:schemeClr val="phClr"/></a:fgClr><a:bgClr><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:bgClr></a:pattFill>""" + plain
            })[0].Single();

        await Assert.That(shape.Pattern).IsEqualTo(new PatternFill
        {
            Preset = "pct50",
            ForeColorHex = "4472C4",
            BackColorHex = "203864"
        });
    }

    [Test]
    public async Task A_groups_pattern_fills_the_shapes_that_take_the_groups_fill()
    {
        var group = $"""
                     <p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                     <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm>{brick}</p:grpSpPr>
                     {TestDeck.Shape("<a:grpFill/>")}</p:grpSp>
                     """;

        await Assert.That(((FloatingShapeElement) TestDeck.Parse(group).Single()).Pattern).IsEqualTo(expected);
    }

    [Test]
    public async Task A_slide_can_stand_on_a_pattern()
    {
        var background = (FloatingShapeElement) TestDeck.Parse(new TestSlide("")
        {
            Background = $"<p:bg><p:bgPr>{brick}<a:effectLst/></p:bgPr></p:bg>"
        })[0].Single();

        await Assert.That(background.Pattern).IsEqualTo(expected);
        await Assert.That((background.WidthPoints, background.HeightPoints)).IsEqualTo((720d, 540d));
    }

    // A cube's faces are the shape's fill, one lighter and one darker: both colours of its pattern are
    [Test]
    public async Task Each_face_shades_both_colours()
    {
        var cube = Shape(brick, "cube");
        var painted = cube.Parts()
            .Where(_ => _.Pattern != null)
            .Select(_ => (_.Pattern!.ForeColorHex, _.Pattern.BackColorHex))
            .ToList();
        var shades = cube.Layers!
            .Where(_ => _.Filled)
            .Select(_ => _.Shade)
            .ToList();

        await Assert.That(shades.Distinct().Count()).IsEqualTo(3);
        await Assert.That(painted).IsEquivalentTo(shades.Select(_ => ("FF0000".Shaded(_), "0000FF".Shaded(_))));
    }

    // A table's cell is drawn in one colour: 22 of horzBrick's 64 pixels are its foreground
    [Test]
    public async Task A_table_cell_is_the_patterns_average()
    {
        var share = PatternCells.Shares("horzBrick").Average();
        var cell = $"""<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr>{brick}</a:tcPr></a:tc>""";
        var table = (TableElement) TestDeck.Parse(TestDeck.Table("", "", [100], cell)).OfType<FloatingTextBoxElement>().Single().Content[0];

        await Assert.That(share * 64).IsEqualTo(22);
        await Assert.That(table.Rows[0].Cells[0].Properties.BackgroundColorHex)
            .IsEqualTo(HexColor.ToHex((byte) Math.Round(255 * share), 0, (byte) Math.Round(255 * (1 - share))));
    }
}
