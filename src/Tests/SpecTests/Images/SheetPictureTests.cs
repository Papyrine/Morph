/// <summary>
/// What Excel 16 does to a sheet's pictures and to a picture that fills a shape, read off the bitmaps it saves
/// to a web page (2026-12-25). The colour effects and the soft edges of both are among the carriers of
/// <see cref="PictureFillRecolorTests"/> and <see cref="ShapeSofteningTests"/>.
/// </summary>
public class SheetPictureTests
{
    const string line = """<a:ln w="152400"><a:solidFill><a:srgbClr val="00A000"/></a:solidFill><a:miter lim="800000"/></a:ln>""";
    const string soft = """<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""";

    static readonly Rgba32 blue = new(0, 0, 255);
    static readonly Rgba32 brown = new(200, 100, 50);
    static readonly Rgba32 green = new(0, 160, 0);
    static readonly Rgba32 white = new(255, 255, 255);

    // Blue on the left third.
    static byte[] Thirds { get; } = PicturePainters.Png(48, 24, (x, _) => x < 16 ? blue : brown);

    [Test]
    public async Task A_picture_is_drawn_cropped()
    {
        // A quarter off each side leaves blue in the first sixth
        await AssertPage(PictureFiles.SheetPicture(Thirds, crop: """<a:srcRect l="25000" r="25000"/>"""), (8, 30, blue), (30, 30, brown), (90, 30, brown));
        await AssertPage(PictureFiles.SheetPicture(Thirds), (8, 30, blue), (28, 30, blue), (40, 30, brown));
        await AssertPage(
            PictureFiles.SheetShape(Thirds, PictureFiles.Fill(fill: """<a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect/></a:stretch>""")),
            (8, 30, blue), (30, 30, brown), (90, 30, brown));
    }

    [Test]
    public async Task A_picture_is_drawn_as_clear_as_it_is_set()
    {
        const string half = """<a:alphaModFix amt="50000"/>""";
        await AssertPage(PictureFiles.SheetPicture(Thirds, half), (8, 30, new(128, 128, 255)), (60, 30, new(228, 178, 153)));
        await AssertPage(PictureFiles.SheetShape(Thirds, PictureFiles.Fill(half)), (8, 30, new(128, 128, 255)), (60, 30, new(228, 178, 153)));
    }

    [Test]
    public async Task A_picture_is_cut_to_its_outline() =>
        await AssertPage(PictureFiles.SheetPicture(Thirds, geometry: "ellipse"), (3, 4, white), (96, 4, white), (10, 30, blue), (60, 30, brown));

    [Test]
    public async Task A_picture_s_line_lies_outside_it_and_a_shape_s_about_its_edge()
    {
        await AssertPage(PictureFiles.SheetPicture(Thirds, properties: line), (-14, 30, white), (-10, 30, green), (-2, 30, green), (2, 30, blue), (50, -10, green));
        await AssertPage(PictureFiles.SheetShape(Thirds, PictureFiles.Fill() + line), (-8, 30, white), (-4, 30, green), (4, 30, green), (8, 30, blue), (50, -4, green));
    }

    [Test]
    public async Task A_picture_is_softened_with_its_line() =>
        // The alpha of Excel's bitmap of it, of 150 pixels to the inch, is 38 of 255 at 5.25 points out from the
        // picture's edge, 93 at 2.25 and 253 at 8 points in
        await AssertPage(PictureFiles.SheetPicture(Thirds, properties: line + soft), (-13, 30, white), (-6, 30, new(217, 241, 217)), (-3, 30, new(162, 220, 162)), (12, 30, blue), (60, 30, brown));

    [Test]
    public async Task A_shape_s_tiles_are_of_the_picture_s_own_size() =>
        // 48 pixels of 96 to the inch: 36 points, of which 12 are blue
        await AssertPage(
            PictureFiles.SheetShape(Thirds, PictureFiles.Fill(fill: """<a:tile sx="100000" sy="100000" flip="none" algn="tl"/>""")),
            (6, 30, blue), (20, 30, brown), (42, 30, blue), (56, 30, brown), (78, 30, blue));

    // A page shrunk to half takes what is measured in points down with it, and not the parts of the picture.
    [Test]
    public async Task A_sheet_printed_smaller_shrinks_them()
    {
        var picture = PictureFiles.SheetPicture(Thirds, properties: line + soft, crop: """<a:srcRect l="25000"/>""", percent: 50).OfType<FloatingImageElement>().Single();
        await Assert.That(picture.WidthPoints).IsEqualTo(50);
        await Assert.That(picture.Outline).IsEqualTo(new ImageOutline(6, "00A000", 1, Join: StrokeJoin.Miter));
        await Assert.That(picture.Softening).IsEqualTo(new ImageSoftening(6));
        await Assert.That(picture.Crop!.Left).IsEqualTo(0.25);

        var tiled = PictureFiles.SheetShape(Thirds, PictureFiles.Fill(fill: """<a:tile tx="127000" sx="100000" sy="100000" flip="none" algn="tl"/>""") + soft, percent: 50).OfType<FloatingShapeElement>().Single();
        var tile = tiled.ImageTile!;
        await Assert.That((Math.Round(tile.WidthPoints, 1), Math.Round(tile.HeightPoints, 1), tile.OffsetXPoints)).IsEqualTo((18, 9, 5));
        await Assert.That(tiled.Softening).IsEqualTo(new ImageSoftening(6));

        var text = PictureFiles.SheetShape([], ShapeFiles.Solid("FF0000") + """<a:effectLst><a:blur rad="152400"/></a:effectLst>""", "E", 50).OfType<FloatingTextBoxElement>().Single();
        await Assert.That(text.Softening).IsEqualTo(new ImageSoftening(0, 6));
    }

    static async Task AssertPage(List<DocumentElement> elements, params (int X, int Y, Rgba32 Color)[] points)
    {
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document([.. elements]), 144))
        {
            foreach (var (x, y, color) in points)
            {
                // The drawing's corner is 50 points in from margins of 20
                var actual = page[2 * (70 + x) + 1, 2 * (70 + y) + 1];
                var off = Math.Max(Math.Abs(actual.R - color.R), Math.Max(Math.Abs(actual.G - color.G), Math.Abs(actual.B - color.B)));
                await Assert.That(off).IsLessThanOrEqualTo(20).Because($"{x}, {y} by {painter} is {actual} for {color}");
            }
        }
    }
}
