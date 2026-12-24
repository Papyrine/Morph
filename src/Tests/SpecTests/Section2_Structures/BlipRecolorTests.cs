using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// What <see cref="BlipReader"/> reads of the children of an <c>a:blip</c> that change its picture's colours
/// and its opacity. What they do to it is <see cref="ImageRecolorTests"/>.
/// </summary>
public class BlipRecolorTests
{
    static readonly ThemeColors theme = new()
    {
        Accent1 = "4472C4"
    };

    static ImageRecolor? Read(string children) =>
        BlipReader.ReadRecolor(Blip(children), theme);

    static A.Blip Blip(string children) =>
        new($"""<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{children}</a:blip>""");

    [Test]
    public async Task A_blip_with_no_effect_has_no_recolour()
    {
        await Assert.That(BlipReader.ReadRecolor(null, null)).IsNull();
        await Assert.That(Read("")).IsNull();
        await Assert.That(Read("""<a:alphaModFix amt="50000"/><a:extLst/>""")).IsNull();
    }

    [Test]
    public async Task Greyscale_is_read() =>
        await Assert.That(Read("<a:grayscl/>")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Grayscale));

    [Test]
    public async Task A_duotone_is_read_with_the_theme_and_any_named_colour()
    {
        await Assert.That(Read("""<a:duotone><a:prstClr val="black"/><a:schemeClr val="accent1"/></a:duotone>""")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Duotone("000000", "4472C4")));

        // Any preset colour, and a system colour by the value it was last drawn with.
        await Assert.That(Read("""<a:duotone><a:prstClr val="dkRed"/><a:sysClr val="window" lastClr="FFFFF0"/></a:duotone>""")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Duotone("8B0000", "FFFFF0")));

        // One that cannot be read keeps its place, so the other stays at its own end.
        await Assert.That(Read("""<a:duotone><a:prstClr val="nothing"/><a:srgbClr val="FF0000"/></a:duotone>""")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Duotone(null, "FF0000")));
        await Assert.That(Read("<a:duotone/>")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Grayscale));
    }

    [Test]
    public async Task Brightness_and_contrast_are_read_either_way()
    {
        await Assert.That(Read("""<a:lum bright="70000" contrast="-70000"/>""")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Brightness(0.7, -0.7)!));
        await Assert.That(Read("""<a:lum bright="-30000"/>""")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Brightness(-0.3, 0)!));
        await Assert.That(Read("""<a:lum contrast="40000"/>""")).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Brightness(0, 0.4)!));
        await Assert.That(Read("<a:lum/>")).IsNull();
        await Assert.That(Read("""<a:lum bright="0" contrast="0"/>""")).IsNull();
    }

    [Test]
    public async Task Black_and_white_is_read()
    {
        await Assert.That(Read("""<a:biLevel thresh="62500"/>""")).IsEqualTo(ImageRecolor.For(new ImageBlackAndWhite(0.625)));
        await Assert.That(Read("<a:biLevel/>")).IsNull();
    }

    [Test]
    public async Task Set_transparent_colour_is_read()
    {
        // As PowerPoint writes the command: the colour picked, to itself at no opacity.
        const string change = """<a:clrFrom><a:srgbClr val="C86432"/></a:clrFrom><a:clrTo><a:srgbClr val="C86432"><a:alpha val="0"/></a:srgbClr></a:clrTo>""";

        await Assert.That(Read($"<a:clrChange>{change}</a:clrChange>")).IsEqualTo(ImageRecolor.For(new ImageColorChange("C86432", "00C86432")));
        await Assert.That(Read($"""<a:clrChange useA="1">{change}</a:clrChange>""")).IsEqualTo(ImageRecolor.For(new ImageColorChange("C86432", "00C86432")));
        await Assert.That(Read($"""<a:clrChange useA="0">{change}</a:clrChange>""")).IsEqualTo(ImageRecolor.For(new ImageColorChange("C86432", "00C86432", false)));
        await Assert.That(Read("""<a:clrChange><a:clrFrom><a:schemeClr val="accent1"/></a:clrFrom><a:clrTo><a:srgbClr val="00FF00"><a:alpha val="50000"/></a:srgbClr></a:clrTo></a:clrChange>""")).IsEqualTo(ImageRecolor.For(new ImageColorChange("4472C4", "8000FF00")));

        // Half of one is none.
        await Assert.That(Read("""<a:clrChange><a:clrFrom><a:srgbClr val="C86432"/></a:clrFrom></a:clrChange>""")).IsNull();
    }

    [Test]
    public async Task Every_effect_of_a_blip_is_read() =>
        await Assert
            .That(Read("""<a:duotone><a:srgbClr val="800000"/><a:srgbClr val="FFFF00"/></a:duotone><a:grayscl/><a:biLevel thresh="50000"/><a:clrChange><a:clrFrom><a:srgbClr val="C86432"/></a:clrFrom><a:clrTo><a:srgbClr val="00FF00"/></a:clrTo></a:clrChange>""")!.Steps)
            .IsEquivalentTo(new ImageRecolorStep[] {new ImageColorChange("C86432", "00FF00"), new ImageBlackAndWhite(0.5), ImageColorMatrix.Duotone("800000", "FFFF00"), ImageColorMatrix.Grayscale});

    [Test]
    public async Task Opacity_is_read_from_alphaModFix()
    {
        // brochures/08's blips, the corpus's only alphaModFix in Word: @amt is a percentage in thousandths, so
        // 50000 is half opacity.
        await Assert.That(BlipReader.ReadBlipOpacity(Blip("""<a:alphaModFix amt="50000"/>"""))).IsEqualTo(0.5).Within(0.0001);
        await Assert.That(BlipReader.ReadBlipOpacity(Blip(""))).IsEqualTo(1).Within(0.0001);
        await Assert.That(BlipReader.ReadBlipOpacity(null)).IsEqualTo(1).Within(0.0001);

        // Beside a recolour, neither is lost.
        const string both = """<a:grayscl/><a:alphaModFix amt="30000"/>""";
        await Assert.That(Read(both)).IsEqualTo(ImageRecolor.For(ImageColorMatrix.Grayscale));
        await Assert.That(BlipReader.ReadBlipOpacity(Blip(both))).IsEqualTo(0.3).Within(0.0001);
    }
}
