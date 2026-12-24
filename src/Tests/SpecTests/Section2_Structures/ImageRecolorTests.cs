/// <summary>
/// Covers <see cref="ImageRecolor"/>, the shared recipe the painters and the HTML export recolour a picture
/// from: what happens to the pixels once a blip's effects have been read (<see cref="BlipRecolorTests"/>).
/// The values are those of the pictures Word 16 stores in its XPS, which PowerPoint 16's slides agree with
/// (2026-12-24); where Office cuts a level off that this rounds up, a level is let by.
/// </summary>
public class ImageRecolorTests
{
    const string key = "C86432";

    static readonly ImageColorMatrix redToYellow = ImageColorMatrix.Duotone("800000", "FFFF00");

    [Test]
    public async Task No_step_is_no_recolour() =>
        // Nearly every picture has no effect at all, so this is the case that must stay null: a null
        // Recolor is every painter's untouched fast path.
        await Assert.That(ImageRecolor.For()).IsNull();

    [Test]
    public async Task Greyscale_is_the_bare_luminance_row()
    {
        // Rec. 709, the coefficients ImageSharp's Grayscale() uses. Every output channel gets the same
        // row, which is what makes it grey.
        var (red, green, blue) = ImageColorMatrix.Grayscale;

        await Assert.That(red).IsEqualTo(new ImageColorRow(0.2126f, 0.7152f, 0.0722f, 0));
        await Assert.That(green).IsEqualTo(red);
        await Assert.That(blue).IsEqualTo(red);

        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Grayscale), [key, "FF0000", "00FF00", "0000FF", "008000"], ["757575", "363636", "B6B6B6", "121212", "5B5B5B"]);
    }

    [Test]
    public async Task Duotone_maps_luminance_onto_the_dark_to_light_ramp()
    {
        await AssertPixels(
            ImageRecolor.For(redToYellow),
            [key, "FFFFFF", "000000", "FF0000", "00FF00", "0000FF", "008000", "787878"],
            ["BA7500", "FFFF00", "800000", "9B3600", "DBB600", "891200", "AD5B00", "BC7800"]);

        // brochures/02's recolour: Word's gallery pairs a dark red with white, which is what makes the
        // photo read red rather than blue. letters/02 pairs prstClr black with a tinted accent.
        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Duotone("AF0C0B", "FFFFFF")), ["000000", "FFFFFF"], ["AF0C0B", "FFFFFF"]);
        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Duotone("000000", "FFA380")), ["000000", "FFFFFF"], ["000000", "FFA380"]);
    }

    [Test]
    public async Task An_end_of_a_duotone_that_does_not_resolve_is_the_natural_one()
    {
        await Assert.That(ImageColorMatrix.Duotone(null, null)).IsEqualTo(ImageColorMatrix.Grayscale);
        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Duotone("800000", null)), ["000000", "FFFFFF"], ["800000", "FFFFFF"]);
    }

    [Test]
    // What each pair made of the greys at 0, 32, 64, 96, 128, 160, 192, 224 and 255.
    [Arguments(0.7, -0.7, new[] { 205, 214, 224, 234, 243, 253, 255, 255, 255 })]
    [Arguments(0.7, 0, new[] { 178, 210, 242, 255, 255, 255, 255, 255, 255 })]
    [Arguments(0.2, 0, new[] { 51, 83, 115, 147, 179, 211, 243, 255, 255 })]
    [Arguments(-0.4, 0, new[] { 0, 0, 0, 0, 25, 57, 89, 121, 152 })]
    [Arguments(0, 0.4, new[] { 0, 0, 21, 74, 128, 181, 234, 255, 255 })]
    [Arguments(0, 0.7, new[] { 0, 0, 0, 22, 129, 235, 255, 255, 255 })]
    [Arguments(0, -0.4, new[] { 51, 70, 89, 108, 127, 147, 166, 185, 204 })]
    [Arguments(0.2, 0.2, new[] { 25, 65, 105, 145, 185, 225, 255, 255, 255 })]
    [Arguments(0.2, -0.4, new[] { 91, 111, 130, 149, 168, 187, 207, 226, 244 })]
    [Arguments(-0.2, 0.4, new[] { 0, 0, 0, 6, 60, 113, 166, 220, 255 })]
    [Arguments(-0.2, -0.4, new[] { 10, 29, 48, 67, 87, 106, 125, 144, 163 })]
    [Arguments(1, 0, new[] { 255, 255, 255, 255, 255, 255, 255, 255, 255 })]
    [Arguments(0, 1, new[] { 0, 0, 0, 0, 255, 255, 255, 255, 255 })]
    [Arguments(0, -1, new[] { 127, 127, 127, 127, 127, 127, 127, 127, 127 })]
    public async Task Brightness_and_contrast_make_the_greys_Word_makes(double brightness, double contrast, int[] made) =>
        await AssertPixels(
            ImageRecolor.For(ImageColorMatrix.Brightness(brightness, contrast)!),
            [.. new[] { 0, 32, 64, 96, 128, 160, 192, 224, 255 }.Select(Grey)],
            [.. made.Select(Grey)]);

    static string Grey(int level) =>
        string.Concat(Enumerable.Repeat(level.ToString("X2"), 3));

    [Test]
    public async Task Washout_lightens_every_channel_without_mixing_them() =>
        // Word's Washout, brightness 70% and contrast -70%.
        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Brightness(0.7, -0.7)!), [key, "000000", "00FF00", "008000"], ["FFEBDC", "CDCDCD", "CDFFCD", "CDF3CD"]);

    [Test]
    public async Task No_brightness_and_no_contrast_is_no_step() =>
        await Assert.That(ImageColorMatrix.Brightness(0, 0)).IsNull();

    // The picture was the key with red, green and blue each stepped a level at a time either way, alone and
    // together: 199 to 201 were replaced, and 198 and 202 were not.
    [Test]
    public async Task A_colour_change_takes_each_channel_within_a_level() =>
        await AssertPixels(
            ImageRecolor.For(new ImageColorChange(key, "00FF00")),
            [key, "C76432", "C96432", "C66432", "CA6432", "C86532", "C86632", "C86431", "C86430", "C76331", "C96533", "C96534"],
            ["00FF00", "00FF00", "00FF00", "C66432", "CA6432", "00FF00", "C86632", "00FF00", "C86430", "00FF00", "00FF00", "C96534"]);

    [Test]
    public async Task A_colour_change_replaces_the_opacity_with_the_colour()
    {
        await AssertPixels(ImageRecolor.For(new ImageColorChange(key, key.WithOpacity(0))), [key, "FFFFFF"], ["00" + key, "FFFFFF"]);
        await AssertPixels(ImageRecolor.For(new ImageColorChange(key, "00FF00".WithOpacity(0.5))), [key], ["8000FF00"]);

        // The key is opaque, and so is a pixel within a level of that: 254 and not 253.
        await AssertPixels(ImageRecolor.For(new ImageColorChange(key, "00FF00")), ["FE" + key, "FD" + key, "80" + key], ["00FF00", "FD" + key, "80" + key]);
    }

    // Alpha 127 to 129 of the key at 50.196%, and at 128 the reds a level of 100 either side: 199 to 202.
    [Test]
    public async Task A_colour_change_from_a_half_clear_colour_compares_the_colours_multiplied_by_it() =>
        await AssertPixels(
            ImageRecolor.For(new ImageColorChange(key.WithOpacity(0.50196), "00FF00")),
            ["80" + key, "7F" + key, "81" + key, "7E" + key, "82" + key, key, "80C76432", "80CA6432", "80CB6432", "80C66432"],
            ["00FF00", "00FF00", "00FF00", "7E" + key, "82" + key, key, "00FF00", "00FF00", "80CB6432", "80C66432"]);

    [Test]
    public async Task A_colour_change_without_alpha_takes_the_very_colour_and_keeps_the_opacity()
    {
        // useA="0". Office holds the colours multiplied by their alpha, so of the key at every alpha only
        // those are found that it reads back as the key: at 51 it does, and at 128 it has 199 for 200.
        var recolor = ImageRecolor.For(new ImageColorChange(key, "00FF00", false));
        await AssertPixels(recolor, [key, "C76432", "C96432", "33" + key, "80" + key], ["00FF00", "C76432", "C96432", "3300FF00", "80" + key]);

        // So the same colour made clear changes nothing.
        await AssertPixels(ImageRecolor.For(new ImageColorChange(key, key.WithOpacity(0), false)), [key], [key]);
    }

    [Test]
    // White from the threshold rounded to a whole level, and in the last two a green and a red that Rec. 601.s
    // weights would put the other way.
    [Arguments(0, "000000", "FFFFFF")]
    [Arguments(0.25, "404040", "3F3F3F")]
    [Arguments(0.4, "666666", "656565")]
    [Arguments(0.5, "808080", "7F7F7F")]
    [Arguments(0.75, "BFBFBF", "BEBEBE")]
    [Arguments(1, "FFFFFF", "FEFEFE")]
    [Arguments(0.5, "00B300", "FF6000")]
    [Arguments(0.25, "005A00", "FF0100")]
    public async Task Black_and_white_cuts_at_the_threshold(double threshold, string white, string black)
    {
        var recolor = ImageRecolor.For(new ImageBlackAndWhite(threshold));

        // At no threshold there is no black.
        await AssertPixels(recolor, [white, black], ["FFFFFF", threshold == 0 ? "FFFFFF" : "000000"]);
    }

    [Test]
    public async Task Black_and_white_keeps_the_opacity_and_does_not_count_it() =>
        // 135 is white at an alpha of 32, and at one of 8 Office has 127 of it, which is black.
        await AssertPixels(ImageRecolor.For(new ImageBlackAndWhite(0.5)), ["20878787", "08878787", "407F7F7F", "01FFFFFF"], ["20FFFFFF", "08000000", "40000000", "01FFFFFF"]);

    [Test]
    public async Task Colours_change_first_then_go_black_and_white_and_the_matrices_follow_in_their_order()
    {
        // A key made clear in a grey picture, with the grey first in the blip: it is the key's own colour
        // that is looked for, not the grey it turns into (767676 is what a grey picture shows of 767676).
        var clear = new ImageColorChange(key, key.WithOpacity(0));
        var grey = new ImageColorChange("767676", "FFFFFF".WithOpacity(0));
        foreach (var steps in new ImageRecolorStep[][] {[ImageColorMatrix.Grayscale, clear], [clear, ImageColorMatrix.Grayscale]})
        {
            await AssertPixels(ImageRecolor.For(steps), [key, "00FF00"], ["00757575", "B6B6B6"]);
        }

        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Grayscale, grey), [key, "767676"], ["757575", "00FFFFFF"]);

        // Black and white, then red and yellow, either way round: 787878 is black, so red.
        foreach (var steps in new ImageRecolorStep[][] {[redToYellow, new ImageBlackAndWhite(0.5)], [new ImageBlackAndWhite(0.5), redToYellow]})
        {
            await AssertPixels(ImageRecolor.For(steps), [key, "787878", "808080", "00FF00"], ["800000", "800000", "FFFF00", "FFFF00"]);
        }

        // One change after another, on what the first made.
        await AssertPixels(ImageRecolor.For(new ImageColorChange(key, "00FF00"), new ImageColorChange("00FF00", "FF00FF")), [key, "00FF00", "FF0000"], ["FF00FF", "FF00FF", "FF0000"]);

        // Two matrices, in the order they are written: black is the ramp's red, and that is a grey of 1A.
        await AssertPixels(ImageRecolor.For(redToYellow, ImageColorMatrix.Grayscale), ["000000"], ["1B1B1B"]);
        await AssertPixels(ImageRecolor.For(ImageColorMatrix.Grayscale, redToYellow), ["000000"], ["800000"]);
    }

    [Test]
    public async Task Equal_steps_are_one_recolour()
    {
        // What the painters' caches and the export's filters are keyed by.
        await Assert.That(ImageRecolor.For(new ImageColorChange(key, "00FF00"), redToYellow)).IsEqualTo(ImageRecolor.For(new ImageColorChange(key, "00FF00"), ImageColorMatrix.Duotone("800000", "FFFF00")));
        await Assert.That(ImageRecolor.For(redToYellow)).IsNotEqualTo(ImageRecolor.For(ImageColorMatrix.Grayscale));
        await Assert.That(ImageRecolor.For(redToYellow)!.NeedsPixels).IsFalse();
        await Assert.That(ImageRecolor.For(redToYellow, new ImageBlackAndWhite(0.5))!.NeedsPixels).IsTrue();
    }

    [Test]
    public async Task A_large_picture_is_recoloured_throughout()
    {
        // More than one of the blocks it is worked through in, and not a whole number of them.
        var pixels = new byte[(1 << 16) * 3 + 400];
        for (var index = 0; index < pixels.Length; index += 4)
        {
            pixels[index] = 200;
            pixels[index + 1] = 100;
            pixels[index + 2] = 50;
            pixels[index + 3] = 255;
        }

        ImageRecolor.For(new ImageColorChange(key, "0000FF"), ImageColorMatrix.Duotone("000000", "FFFFFF"))!.Apply(pixels);

        await Assert.That(pixels.Chunk(4).All(_ => _ is [18, 18, 18, 255])).IsTrue();
    }

    // Each pixel recoloured, as RRGGBB or AARRGGBB, within a level of what Office makes of it. A pixel
    // Office leaves clear has no colour to compare.
    static async Task AssertPixels(ImageRecolor? recolor, string[] from, string[] to)
    {
        var pixels = new byte[from.Length * 4];
        for (var index = 0; index < from.Length; index++)
        {
            from[index].TryParseArgb(out pixels[index * 4 + 3], out pixels[index * 4], out pixels[index * 4 + 1], out pixels[index * 4 + 2]);
        }

        recolor!.Apply(pixels);

        for (var index = 0; index < to.Length; index++)
        {
            to[index].TryParseArgb(out var alpha, out var red, out var green, out var blue);
            var pixel = pixels.AsMemory(index * 4, 4).ToArray();
            await Assert.That((int) pixel[3]).IsEqualTo(alpha).Because($"{from[index]}'s alpha");
            if (alpha == 0)
            {
                continue;
            }

            await Assert.That((int) pixel[0]).IsEqualTo(red).Within(1).Because($"{from[index]}'s red");
            await Assert.That((int) pixel[1]).IsEqualTo(green).Within(1).Because($"{from[index]}'s green");
            await Assert.That((int) pixel[2]).IsEqualTo(blue).Within(1).Because($"{from[index]}'s blue");
        }
    }
}
