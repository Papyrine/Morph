/// <content>
/// The phonetic guides of <c>w:ruby</c>, each laid out with its base as one box of the line
/// (<see cref="LayRuby"/>).
/// </content>
sealed partial class CanonicalParagraphMeasurer
{
    const double pixelPoints = 72 / CanonicalTextMeasurer.ReferenceDpi;

    // How much closer the base's letters stand beside a guide on their right, in em, and the room the guide
    // takes there, in its font's line (LayRuby).
    const double besideTightened = 0.1;
    const double besideWidth = 1.035;

    /// <summary>
    /// A phonetic guide and its base, laid out.
    /// </summary>
    /// <param name="Base">The base, from the box's left edge, each piece placed glyph by glyph.</param>
    /// <param name="Guide">The guide, from the start and the baseline of the base's first piece.</param>
    /// <param name="Pixels">The width the two take of their line.</param>
    /// <param name="Pitch">The line of the base's font.</param>
    /// <param name="Ascent">How far over its baseline the guide has the line reach, as text is drawn in it.</param>
    /// <param name="Reach">The same as the line's box has it (<see cref="UnsnappedAscentPoints"/>).</param>
    /// <param name="Height">The least the line is tall for a guide beside its base; nought for one over it.</param>
    sealed record RubyBox(IReadOnlyList<WrapSegment> Base, IReadOnlyList<LaidOutRun> Guide, double Pixels, float Pitch, float Ascent, float Reach, float Height);

    // A text as its own pen draws it, with nothing beside it: Positions is where the characters of each
    // segment start, Characters how many there are, one a letter with its accents, and Pixels the width it
    // is laid out in, which is its linear one to the whole pixel (Word gives 24pt Arial "base" 87px, 86.7,
    // and "BASE" 107, 106.7, where their pens come to 86 and 108).
    sealed record PennedText(List<WrapSegment> Segments, List<IReadOnlyList<float>> Positions, int Characters, double Pixels);

    /// <summary>
    /// Lays out the phonetic guide of a run with the run, its base; null where there is none to draw. Read off
    /// Word 16's XPS (2026-12-24, Arial, MS Gothic, MS Mincho and four more at 12 to 48pt; compatibility
    /// modes 14 and 15 alike):
    /// <list type="bullet">
    /// <item><b>Size</b>: the guide is as large as <c>w:hps</c> says, whatever its own <c>w:sz</c>, and the
    /// base as its own runs say. <c>w:hpsBaseText</c> changes nothing.</item>
    /// <item><b>Raise</b>: its baseline is <c>w:hpsRaise</c> over the base's, down to the whole pixel: 36px
    /// for 22pt, 18 for 11, 83 for 50. Without one it is 23pt, whatever the sizes.</item>
    /// <item><b>Width</b>: the wider of the two as each is laid out alone, which pushes the text beside
    /// it apart; none of the guide hangs over that text.</item>
    /// <item><b>Alignment</b>: the narrower stands in the wider as <c>w:rubyAlign</c> says, the guide or
    /// the base. With slack s and n characters, spaces among them, distributeSpace has s/n between them and
    /// half of it at either end, and distributeLetter s/(n - 1) between them (a lone one is centred). A
    /// character stands on a whole pixel, within one of where this has it for the 31 shares measured.</item>
    /// <item><b>Line</b>: the guide counts in the line's box as text that much raised does: 24pt Arial,
    /// 45.98px, is 64 under a 12pt guide raised 22pt (36.67 + 18.76 over the baseline, not 37.49). The
    /// spacing rule and the document grid go by that box, and an exact line keeps its height
    /// (<see cref="RubyPitch"/>).</item>
    /// <item><b>rightVertical</b>: the guide stands to the right of its base, one character under another an
    /// em apart, whatever its raise, its middle level with the middle of the base's font box. It takes 1.035
    /// times its font's line across, and the base's letters stand a tenth of an em closer. The line is no
    /// less tall than the guide is long, and no less than half of that over its baseline, less a pixel. Word
    /// turns Latin letters and tone marks on their side there; here they stand upright.</item>
    /// </list>
    /// </summary>
    RubyBox? LayRuby(Run run)
    {
        if (run.Ruby is not { } guide)
        {
            return null;
        }

        // The marks and the raise are the line's to know and the base's glyphs' to do without (DocumentParser.RubyBase).
        var properties = run.Properties;
        var text = PenAlone(
            run.Text,
            properties with
            {
                EmphasisMark = EmphasisMark.None,
                BaselineShiftPoints = 0
            });
        var over = PenAlone(guide.Text, guide.Properties);
        if (text.Characters == 0 ||
            over.Characters == 0)
        {
            return null;
        }

        var pitch = 0f;
        foreach (var segment in text.Segments)
        {
            if (LineMetrics(segment.Properties) is { } metrics)
            {
                pitch = Math.Max(pitch, RunPitch(metrics, segment.Properties) + ShadowReach(segment.Properties));
            }
        }

        // The rules, the highlight and the border run the width of the box
        var spans = properties.Underline ||
                    properties.Strikethrough ||
                    properties.DoubleStrikethrough ||
                    properties.BackgroundColorHex != null ||
                    properties.Border != null;
        List<WrapSegment> laid;
        List<LaidOutRun> above;
        double pixels;
        float ascent;
        float reach;
        var height = 0f;
        if (guide.Alignment == RubyAlignment.RightVertical)
        {
            var tightened = Math.Round(besideTightened * EmPixels(properties));
            var start = text.Pixels - tightened * text.Characters;
            var room = Math.Round(besideWidth * PixelsOf(FontBox(guide.Properties).Height));
            pixels = start + room;
            laid = Place(text, _ => -tightened * _, spans ? pixels : null);
            above = Stack(over, start, room, Middle(properties) - Middle(guide.Properties));
            height = (float) (over.Characters * EmPixels(guide.Properties) * pixelPoints);
            ascent = height / 2 - (float) pixelPoints;
            reach = ascent;
        }
        else
        {
            pixels = Math.Max(text.Pixels, over.Pixels);
            laid = Place(text, Aligned(guide.Alignment, pixels - text.Pixels, text.Characters), spans ? pixels : null);
            var raise = (float) (Math.Truncate(CanonicalTextMeasurer.PixelsFromPoints(guide.RaisePoints)) * pixelPoints);
            above = [];
            ascent = (float) guide.RaisePoints + AscentPoints(guide.Properties);
            reach = (float) guide.RaisePoints + UnsnappedAscentPoints(guide.Properties);
            foreach (var segment in Place(over, Aligned(guide.Alignment, pixels - over.Pixels, over.Characters), null))
            {
                above.Add(new(segment.X, segment.Width, segment.Text, segment.Properties, BaselineShift: segment.BaselineShift + raise, GlyphX: segment.GlyphX, Glyphs: segment.Glyphs));
                ascent = Math.Max(ascent, (float) guide.RaisePoints + AscentPoints(segment.Properties));
                reach = Math.Max(reach, (float) guide.RaisePoints + UnsnappedAscentPoints(segment.Properties));
            }
        }

        // The guide goes by the base's first piece, which the line moves and raises
        var first = laid[0];
        for (var index = 0; index < above.Count; index++)
        {
            above[index] = above[index] with
            {
                X = above[index].X - first.X,
                BaselineShift = above[index].BaselineShift - first.BaselineShift
            };
        }

        for (var index = 0; index < laid.Count; index++)
        {
            laid[index] = laid[index] with
            {
                BaselineShift = laid[index].BaselineShift + (float) properties.BaselineShiftPoints
            };
        }

        return new(laid, above, pixels, pitch, ascent, reach, height);
    }

    // A line's pitch with the phonetic guides on it: what they reach over the text's ascent, and what one
    // beside its base is longer than the line.
    float RubyPitch(float pitch, List<WrapSegment> segments)
    {
        var ascent = 0f;
        var reach = 0f;
        var height = 0f;
        foreach (var segment in segments)
        {
            if (!segment.Blank)
            {
                ascent = Math.Max(ascent, UnsnappedAscentPoints(segment.Properties));
            }

            reach = Math.Max(reach, segment.Ruby?.Reach ?? 0);
            height = Math.Max(height, segment.Ruby?.Height ?? 0);
        }

        return Math.Max(height, pitch + Math.Max(0, reach - ascent));
    }

    // The ascent a segment gives its line, a phonetic guide's over it with it.
    float AscentPoints(WrapSegment segment) =>
        Math.Max(AscentPoints(segment.Properties), segment.Ruby?.Ascent ?? 0);

    // Whether a line may break between two pieces because one of them is a phonetic guide, as Word breaks it
    // though Latin letters stand beside it: but not before a mark that closes or after one that opens.
    static bool BreaksAtRuby(Piece before, Piece after)
    {
        if (before.Ruby == null &&
            after.Ruby == null)
        {
            return false;
        }

        if (before is {IsInset: true, Closes: false} ||
            after is {IsInset: true, Closes: true})
        {
            return false;
        }

        return !(before.Text.Length > 0 &&
                 char.GetUnicodeCategory(before.Text[^1]) is UnicodeCategory.OpenPunctuation or UnicodeCategory.InitialQuotePunctuation) &&
               !(after.Text.Length > 0 &&
                 char.GetUnicodeCategory(after.Text[0]) is UnicodeCategory.ClosePunctuation or UnicodeCategory.FinalQuotePunctuation or UnicodeCategory.OtherPunctuation);
    }

    PennedText PenAlone(string text, RunProperties properties)
    {
        var segments = new List<WrapSegment>();
        var x = 0f;
        var pixels = 0.0;
        foreach (var run in SmallCapsExpander.Expand([new() {Text = text, Properties = properties}]))
        {
            // As Flatten has a run's text, a line break besides, which Word ignores in a guide and in its base
            var shown = (run.Properties.AllCaps ? run.Text.ToUpperInvariant() : run.Text)
                .Replace("\u00AD", string.Empty)
                .Replace("\n", string.Empty)
                .Replace('\u00A0', ' ')
                .Replace('\u2011', '-');
            if (shown.Length == 0 ||
                resolveFont(run.Properties.FontFamily, run.Properties.Bold, run.Properties.Italic) is not {AdvanceWidths.Count: > 0} metrics)
            {
                continue;
            }

            var shift = VerticalRunPosition.BaselineShiftPoints(
                run.Properties,
                (double) metrics.DescentUnits / metrics.UnitsPerEm * run.Properties.FontSizePoints);
            foreach (var (piece, drawn) in InFonts(shown, Drawn(run.Properties)))
            {
                var linear = TextPixels(drawn, piece);
                var width = (float) CanonicalTextMeasurer.PixelsToPoints(linear);
                pixels += linear;
                segments.Add(new(x, width, piece, drawn, BaselineShift: shift, Glyphs: Glyphs(drawn, piece)));
                x += width;
            }
        }

        if (drawsAtWordPixels)
        {
            DrawAtWordPixels(segments, double.MaxValue);
        }

        var positions = new List<IReadOnlyList<float>>(segments.Count);
        var characters = 0;
        foreach (var segment in segments)
        {
            var starts = CharacterX(segment.Text, segment.Properties, segment.GlyphX, segment.Glyphs) ?? new float[segment.Text.Length];
            positions.Add(starts);
            for (var index = 0; index < segment.Text.Length; index = PlacedRun.ClusterEnd(starts, segment.Text, index))
            {
                characters++;
            }
        }

        return new(segments, positions, characters, Math.Round(pixels, MidpointRounding.AwayFromZero));
    }

    // Sets a penned text with each of its characters moved by the pixels the offset has for it, the first
    // being nought. Where a width is given, its pieces fill that between them.
    static List<WrapSegment> Place(PennedText text, Func<int, double> offset, double? fills)
    {
        var placed = new List<WrapSegment>(text.Segments.Count);
        var character = 0;
        for (var index = 0; index < text.Segments.Count; index++)
        {
            var segment = text.Segments[index];
            var starts = text.Positions[index];
            // A painter stretches a run of w:w about its start, its positions with it
            var unscaled = pixelPoints * 100 / segment.Properties.CharacterScalePercent;
            var positions = new float[segment.Text.Length];
            var first = offset(character);
            var last = first;
            var at = 0;
            while (at < positions.Length)
            {
                var next = PlacedRun.ClusterEnd(starts, segment.Text, at);
                last = offset(character);
                Array.Fill(positions, (float) (starts[at] + (last - first) * unscaled), at, next - at);
                at = next;
                character++;
            }

            placed.Add(
                segment with
                {
                    X = segment.X + (float) (first * pixelPoints),
                    Width = segment.Width + (float) ((last - first) * pixelPoints),
                    GlyphX = positions
                });
        }

        if (fills is not { } pixels)
        {
            return placed;
        }

        for (var index = 0; index < placed.Count; index++)
        {
            var segment = placed[index];
            var left = index == 0 ? 0 : segment.X;
            var right = index == placed.Count - 1 ? (float) (pixels * pixelPoints) : placed[index + 1].X;
            var moved = (segment.X - left) * 100 / (float) segment.Properties.CharacterScalePercent;
            placed[index] = segment with
            {
                X = left,
                Width = right - left,
                GlyphX = [.. segment.GlyphX!.Select(_ => _ + moved)]
            };
        }

        return placed;
    }

    // Where the narrower of a guide and its base has each character, over where it would stand by itself.
    static Func<int, double> Aligned(RubyAlignment alignment, double slack, int characters)
    {
        // Half a pixel goes down, and what single precision left of a pixel with it
        static double Whole(double pixels) =>
            Math.Ceiling(Math.Round(pixels, 3) - 0.5);

        return alignment switch
        {
            RubyAlignment.Left => _ => 0,
            RubyAlignment.Right => _ => Whole(slack),
            RubyAlignment.DistributeSpace => _ => Whole(slack * (2 * _ + 1) / (2 * characters)),
            RubyAlignment.DistributeLetter when characters > 1 => _ => Whole(slack * _ / (characters - 1)),
            _ => _ => Whole(slack / 2)
        };
    }

    // A guide beside its base: each character under the one before, centred in the room it has across.
    static List<LaidOutRun> Stack(PennedText guide, double start, double room, double middle)
    {
        var stacked = new List<LaidOutRun>(guide.Characters);
        for (var index = 0; index < guide.Segments.Count; index++)
        {
            var segment = guide.Segments[index];
            var starts = guide.Positions[index];
            var scale = segment.Properties.CharacterScalePercent / 100;
            var em = EmPixels(segment.Properties);
            var at = 0;
            while (at < segment.Text.Length)
            {
                var next = PlacedRun.ClusterEnd(starts, segment.Text, at);
                var width = (next < segment.Text.Length ? starts[next] - starts[at] : segment.Width / scale - starts[at]) * scale;
                var inset = Math.Truncate((room - PixelsOf((float) width)) / 2);
                var over = Math.Round(PixelsOf((float) middle) + ((guide.Characters - 1) / 2.0 - stacked.Count) * em);
                stacked.Add(new((float) ((start + inset) * pixelPoints), (float) width, segment.Text[at..next], segment.Properties, BaselineShift: (float) (over * pixelPoints), GlyphX: new float[next - at]));
                at = next;
            }
        }

        return stacked;
    }

    // How far over its baseline the middle of a run's font box is.
    double Middle(RunProperties properties)
    {
        var (ascent, height) = FontBox(properties);
        return ascent - height / 2;
    }

    static double EmPixels(RunProperties properties) =>
        PixelsOf((float) CanonicalTextMeasurer.DrawnEmPoints(VerticalRunPosition.RenderSizePoints(properties)));

    // Pixels of a length that single precision may have left just short of a whole one
    static double PixelsOf(float points) =>
        Math.Round(CanonicalTextMeasurer.PixelsFromPoints(points), 3);
}
