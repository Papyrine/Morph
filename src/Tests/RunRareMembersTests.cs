/// <summary>
/// What only some runs have, a picture's, a symbol's, a note reference's, a field's and the like, a run
/// keeps in a side object made when it is given any of it, so that a run of text carries no room for it.
/// </summary>
public class RunRareMembersTests
{
    // The bytes make allocates.
    static long Size<T>(Func<T> make)
    {
        var keep = new T[100];
        make();
        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var index = 0; index < keep.Length; index++)
        {
            keep[index] = make();
        }

        var after = GC.GetAllocatedBytesForCurrentThread();
        GC.KeepAlive(keep);
        return (after - before) / keep.Length;
    }

    [Test]
    public async Task A_run_of_text_carries_no_room_for_what_it_does_not_have()
    {
        var plain = Size(() => new Run { Text = "" });

        // A run makes the properties record it holds when it is given none, so its own bytes are what is
        // left without that record's. With every member inline a run took 296 bytes.
        await Assert.That(plain - Size(() => new RunProperties())).IsLessThanOrEqualTo(80);
        await Assert.That(
                Size(() => new Run
                {
                    Text = "",
                    InlineImageOpacity = 1,
                    InlineImageColorEffect = BlipColorEffect.None,
                    PageField = PageFieldKind.None,
                    Symbol = null,
                    InlineImageWidthPoints = 0
                }))
            .IsEqualTo(plain);
        var symbol = new RunSymbol("Wingdings", 'J');
        await Assert.That(
                Size(() => new Run
                {
                    Text = "",
                    Symbol = symbol
                }))
            .IsGreaterThan(plain);
    }

    [Test]
    public Task A_run_given_none_of_them_reads_their_defaults()
    {
        var run = new Run { Text = "a" };

        return AssertDefaults(run);
    }

    [Test]
    public async Task A_run_given_one_of_them_reads_the_rest_as_defaults()
    {
        var run = new Run
        {
            Text = "a",
            FootnoteReferenceId = "3"
        };

        await Assert.That(run.FootnoteReferenceId).IsEqualTo("3");
        await AssertDefaults(run, footnote: false);
    }

    static async Task AssertDefaults(Run run, bool footnote = true)
    {
        await Assert.That(run.InlineImageData).IsNull();
        await Assert.That(run.InlineImageWidthPoints).IsEqualTo(0);
        await Assert.That(run.InlineImageHeightPoints).IsEqualTo(0);
        await Assert.That(run.InlineImageRotationDegrees).IsEqualTo(0);
        await Assert.That(run.InlineImageFlipHorizontal).IsFalse();
        await Assert.That(run.InlineImageFlipVertical).IsFalse();
        await Assert.That(run.InlineImageColorEffect).IsEqualTo(BlipColorEffect.None);
        await Assert.That(run.InlineImageOpacity).IsEqualTo(1);
        await Assert.That(run.InlineImageClipToEllipse).IsFalse();
        await Assert.That(run.PageField).IsEqualTo(PageFieldKind.None);
        await Assert.That(run.Symbol).IsNull();
        await Assert.That(run.Math).IsNull();
        if (footnote)
        {
            await Assert.That(run.FootnoteReferenceId).IsNull();
        }
    }

    [Test]
    public async Task Each_reads_back_what_it_was_given()
    {
        byte[] data = [1];
        byte[] fallback = [2];
        var crop = new ImageCrop { Left = 0.1 };
        var outline = new ImageOutline(1, "FF0000", 1);
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> subpaths = [[(0, 0), (1, 1)]];
        var extent = new ImageEffectExtent(1, 2, 3, 4);
        var positionalTab = new PositionalTab { Alignment = TabAlignment.Center };
        var symbol = new RunSymbol("Symbol", 'a');
        var formControl = new FormControl { Kind = FormControlKind.CheckBox };
        var math = new MathEquation("<math/>");
        var group = new InlineShapeGroup
        {
            ChildExtentX = 1,
            ChildExtentY = 1,
            Shapes = []
        };
        var chart = new ChartModel
        {
            Kind = ChartKind.Bar,
            Categories = [],
            Series = [],
            Text = new("Calibri", 10, "000000", false, false),
            Palette = []
        };
        var guide = new RubyGuide { Text = "ruby" };
        var fraction = new MathFraction([], [], 11, true);
        var metafile = new MetafileDrawing([]);
        var run = new Run
        {
            Text = "a",
            InlineImageData = data,
            InlineImageWidthPoints = 1,
            InlineImageHeightPoints = 2,
            InlineImageContentType = "image/png",
            InlineImageDescription = "description",
            InlineImageRasterFallbackData = fallback,
            InlineImageRasterFallbackContentType = "image/jpeg",
            InlineImageRotationDegrees = 3,
            InlineImageFlipHorizontal = true,
            InlineImageFlipVertical = true,
            InlineImageCrop = crop,
            InlineImageColorEffect = BlipColorEffect.Grayscale,
            InlineImageDuotoneColorHex = "111111",
            InlineImageDuotoneLightColorHex = "EEEEEE",
            InlineImageOpacity = 0.5,
            InlineImageOutline = outline,
            InlineImageClipToEllipse = true,
            InlineImageClipSubpaths = subpaths,
            InlineImageEffectExtent = extent,
            IsTab = true,
            PositionalTab = positionalTab,
            Symbol = symbol,
            Ruby = guide,
            FormControl = formControl,
            Math = math,
            FootnoteReferenceId = "4",
            EndnoteReferenceId = "5",
            HyperlinkUrl = "https://example.com",
            InlineShapeGroup = group,
            InlineChart = chart,
            InlineFraction = fraction,
            InlineMetafile = metafile,
            PageField = PageFieldKind.PageReference,
            PageFieldNumberFormat = "roman",
            PageFieldBookmark = "mark",
            Source = new(6, 7)
        };

        await Assert.That(run.InlineImageData).IsSameReferenceAs(data);
        await Assert.That(run.InlineImageWidthPoints).IsEqualTo(1);
        await Assert.That(run.InlineImageHeightPoints).IsEqualTo(2);
        await Assert.That(run.InlineImageContentType).IsEqualTo("image/png");
        await Assert.That(run.InlineImageDescription).IsEqualTo("description");
        await Assert.That(run.InlineImageRasterFallbackData).IsSameReferenceAs(fallback);
        await Assert.That(run.InlineImageRasterFallbackContentType).IsEqualTo("image/jpeg");
        await Assert.That(run.InlineImageRotationDegrees).IsEqualTo(3);
        await Assert.That(run.InlineImageFlipHorizontal).IsTrue();
        await Assert.That(run.InlineImageFlipVertical).IsTrue();
        await Assert.That(run.InlineImageCrop).IsSameReferenceAs(crop);
        await Assert.That(run.InlineImageColorEffect).IsEqualTo(BlipColorEffect.Grayscale);
        await Assert.That(run.InlineImageDuotoneColorHex).IsEqualTo("111111");
        await Assert.That(run.InlineImageDuotoneLightColorHex).IsEqualTo("EEEEEE");
        await Assert.That(run.InlineImageOpacity).IsEqualTo(0.5);
        await Assert.That(run.InlineImageOutline).IsSameReferenceAs(outline);
        await Assert.That(run.InlineImageClipToEllipse).IsTrue();
        await Assert.That(run.InlineImageClipSubpaths).IsSameReferenceAs(subpaths);
        await Assert.That(run.InlineImageEffectExtent).IsSameReferenceAs(extent);
        await Assert.That(run.IsTab).IsTrue();
        await Assert.That(run.PositionalTab).IsSameReferenceAs(positionalTab);
        await Assert.That(run.Symbol).IsSameReferenceAs(symbol);
        await Assert.That(run.Ruby).IsSameReferenceAs(guide);
        await Assert.That(run.FormControl).IsSameReferenceAs(formControl);
        await Assert.That(run.Math).IsSameReferenceAs(math);
        await Assert.That(run.FootnoteReferenceId).IsEqualTo("4");
        await Assert.That(run.EndnoteReferenceId).IsEqualTo("5");
        await Assert.That(run.HyperlinkUrl).IsEqualTo("https://example.com");
        await Assert.That(run.InlineShapeGroup).IsSameReferenceAs(group);
        await Assert.That(run.InlineChart).IsSameReferenceAs(chart);
        await Assert.That(run.InlineFraction).IsSameReferenceAs(fraction);
        await Assert.That(run.InlineMetafile).IsSameReferenceAs(metafile);
        await Assert.That(run.PageField).IsEqualTo(PageFieldKind.PageReference);
        await Assert.That(run.PageFieldNumberFormat).IsEqualTo("roman");
        await Assert.That(run.PageFieldBookmark).IsEqualTo("mark");
        await Assert.That(run.Source).IsEqualTo(new RunSource(6, 7));
    }

    [Test]
    public async Task A_copy_with_its_text_resolved_leaves_the_field_on_the_run_it_was_copied_from()
    {
        var symbol = new RunSymbol("Symbol", 'a');
        var field = new Run
        {
            Text = "1",
            Symbol = symbol,
            PageField = PageFieldKind.NumberOfPages,
            PageFieldNumberFormat = "roman",
            PageFieldBookmark = "mark"
        };

        var resolved = field.WithText("iv");

        await Assert.That(resolved.Text).IsEqualTo("iv");
        await Assert.That(resolved.PageField).IsEqualTo(PageFieldKind.None);
        await Assert.That(resolved.PageFieldNumberFormat).IsNull();
        await Assert.That(resolved.PageFieldBookmark).IsNull();
        await Assert.That(resolved.Symbol).IsSameReferenceAs(symbol);
        await Assert.That(field.PageField).IsEqualTo(PageFieldKind.NumberOfPages);
        await Assert.That(field.PageFieldNumberFormat).IsEqualTo("roman");
        await Assert.That(field.PageFieldBookmark).IsEqualTo("mark");
    }

    [Test]
    public async Task A_copy_keeps_what_it_does_not_change()
    {
        var properties = new RunProperties
        {
            Bold = true
        };
        var math = new MathEquation("<math/>");
        var run = new Run
        {
            Text = "a",
            FootnoteReferenceId = "4",
            PageField = PageFieldKind.Page,
            HyperlinkUrl = "#top",
            IsTab = true,
            Source = new(1, 2)
        };

        var bold = run.WithProperties(properties);
        var inEquation = run.WithMath(math);

        await Assert.That(bold.Properties).IsSameReferenceAs(properties);
        await Assert.That(bold.Text).IsEqualTo("a");
        await Assert.That(bold.FootnoteReferenceId).IsEqualTo("4");
        await Assert.That(bold.PageField).IsEqualTo(PageFieldKind.Page);
        await Assert.That(bold.HyperlinkUrl).IsEqualTo("#top");
        await Assert.That(bold.IsTab).IsTrue();
        await Assert.That(bold.Source).IsEqualTo(new RunSource(1, 2));
        await Assert.That(inEquation.Math).IsSameReferenceAs(math);
        await Assert.That(inEquation.FootnoteReferenceId).IsEqualTo("4");
        await Assert.That(run.Math).IsNull();
    }

    [Test]
    public async Task A_copy_of_a_run_of_text_given_one_of_them_has_it()
    {
        var math = new MathEquation("<math/>");
        var run = new Run { Text = "x" };

        var inEquation = run.WithMath(math);

        await Assert.That(inEquation.Math).IsSameReferenceAs(math);
        await Assert.That(inEquation.Text).IsEqualTo("x");
        await Assert.That(run.Math).IsNull();
    }
}
