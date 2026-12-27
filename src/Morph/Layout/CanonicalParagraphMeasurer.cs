/// <summary>
/// The <see cref="IParagraphMeasurer"/> over the backend-independent <see cref="CanonicalTextMeasurer"/>
/// (<c>docs/layout-engine.md</c>): wraps a paragraph's runs and reports line heights, natural width and
/// total height from the font's own OpenType metrics, for the fragmenter and the shared table-height
/// math. Font resolution is injected as a delegate.
///
/// <para>Modelled: multi-run greedy wrap (a mid-word format change never splits the word), line height
/// from the tallest run under the line-spacing rule, before/after spacing, the mark's own run properties
/// sizing a blank line, position-dependent tabs, and the first line narrowed by its first-line or
/// hanging indent (lists exempt: their hanging indent is the marker gutter).</para>
///
/// <para>Compatibility mode 15 narrows a justified line's spaces to take a word that does not quite fit
/// (<see cref="CompatibilitySettings.SqueezesJustifiedLines"/>) and holds a right, centre or decimal stop
/// past the measure at its edge (<see cref="CompatibilitySettings.ClampsTabStops"/>). Without settings
/// nothing is squeezed and stops are clamped.</para>
///
/// <para>A character its run's font lacks is set in a font that has it (<see cref="GlyphBorrower"/>), and
/// named so on the segment the painters draw. Without a borrower every character is its run's font's, and
/// one it lacks is as wide as its missing-glyph box. <see cref="LayoutFonts.Measurer"/> makes the measurer a
/// conversion lays out with.</para>
/// </summary>
sealed partial class CanonicalParagraphMeasurer(Func<string, bool, bool, FontMetrics?> resolveFont, double fontWidthScale = 1.0, CompatibilitySettings? compatibility = null, Func<string, bool>? ownsFace = null, GlyphBorrower? borrower = null) : IParagraphMeasurer
{
    readonly bool squeezeJustifiedLines = compatibility?.SqueezesJustifiedLines == true;
    readonly bool clampsTabStops = compatibility?.ClampsTabStops ?? true;
    readonly bool hangingIndentTabStop = compatibility?.NoHangingIndentTabStop != true;
    readonly bool slideLinePitch = compatibility?.UsesSlideLinePitch == true;

    // Whether a line's text is drawn by Word's pen (DrawAtWordPixels).
    readonly bool drawsAtWordPixels = compatibility is not ({UsesSlideLinePitch: true} or {DrawsAtLinearAdvances: true});

    // The single-spaced pitch a run of this face and size sets its line on: the face's own line box,
    // or on a slide PowerPoint's 1.2 em (CompatibilitySettings.UsesSlideLinePitch).
    float SinglePitch(FontMetrics metrics, double sizePoints)
    {
        if (slideLinePitch)
        {
            return (float) (sizePoints * slideLineEms);
        }

        return (float) metrics.LinePitchPoints(sizePoints);
    }

    const double slideLineEms = 1.2;

    /// <summary>The text boxes sized to their text so far, by the box as it was read (<see cref="TextBoxSize"/>).</summary>
    public ConditionalWeakTable<FloatingTextBoxElement, FloatingTextBoxElement> SizedTextBoxes { get; } = [];

    /// <summary>
    /// What sets the text of a chart. A chart on a slide does not take the slide's line: its text stands on
    /// the line Word would give it, the face's own. Probed in PowerPoint 16 (2026-12-24) with a title of
    /// three lines at 24pt and 48pt: 1.151 em apart in Arial, 1.221 in Calibri, 1.299 in Batang and 1.948 in
    /// Meiryo, the first baseline in each at Word's ascent under one top.
    /// </summary>
    public CanonicalParagraphMeasurer ChartText =>
        slideLinePitch ? chartText ??= new(resolveFont, fontWidthScale, new() {DrawsAtLinearAdvances = true}, ownsFace, borrower) : this;

    CanonicalParagraphMeasurer? chartText;

    /// <summary>
    /// The ascent and descent of a face at a size, with neither the line's gap nor East Asian leading: what
    /// a chart's legend stands its entries by. 1.2 em for a face that is not found.
    /// </summary>
    public float CellPoints(string family, double sizePoints, bool bold, bool italic)
    {
        var (ascent, descent) = ExtentPoints(family, sizePoints, bold, italic);
        return ascent + descent;
    }

    /// <summary>
    /// The two that <see cref="CellPoints"/> adds up, of which the marks on a chart's axis go by the first.
    /// </summary>
    public (float Ascent, float Descent) ExtentPoints(string family, double sizePoints, bool bold, bool italic)
    {
        if (resolveFont(family, bold, italic) is not { } metrics)
        {
            return ((float) sizePoints, (float) (sizePoints * (slideLineEms - 1)));
        }

        var (ascent, descent) = metrics.SlideExtentUnits;
        return ((float) (sizePoints * ascent / metrics.UnitsPerEm), (float) (sizePoints * descent / metrics.UnitsPerEm));
    }

    // A run that declares its own line (RunProperties.LinePitchPoints: a sheet's wrapped cell) sets
    // it on that; any other on its face's.
    float RunPitch(FontMetrics metrics, RunProperties properties)
    {
        if (properties.LinePitchPoints is { } declared)
        {
            return (float) declared;
        }

        return SinglePitch(LineMetrics(properties) ?? metrics, properties.FontSizePoints);
    }

    // The metrics a run's line box comes from: its font's, also where it is borrowed, so that a line of
    // Calibri holding one ideograph is as deep as MS Mincho's. Word has one exception: Cambria Math, whose
    // own box is five times its em, gives the line Cambria's (probed 2026-12-23: a ∑ in a line of 24pt
    // Calibri sets the next line where a line holding a word of Cambria does). PowerPoint takes Cambria's
    // for any text in Cambria Math (SlideAscent's probe).
    FontMetrics? LineMetrics(RunProperties properties) =>
        resolveFont(
            properties.FontFamily == GlyphLenders.Maths && (slideLinePitch || properties.Borrower != null) ? GlyphLenders.MathsLine : properties.FontFamily,
            properties.Bold,
            properties.Italic);

    // Where the baseline sits in the line box (CanonicalTextMeasurer.LineAscentPoints). Word stands
    // it at the face's own ascent and puts what an expanding multiple adds below it. PowerPoint has two
    // places for it, both probed in PowerPoint 16 (2026-11-22, and on 38 faces 2026-12-24, at 50 to 200%
    // and at exact spacings of 40, 72 and 120pt for 72pt text):
    // - A line no deeper than the single one keeps the text's descent (SlideAscent) under the baseline and
    //   takes its space off the top: 72pt Arial at 90% stands 0.854 em down, Batang 0.910.
    // - Any other line stands its baseline at three quarters of its depth, whatever the face: 1.35 em at
    //   150% in 36 of the faces. So does a line pressed so far that this is the lower of the two, as Arial
    //   at 70%.
    // A descent of more than a quarter of the single line lifts that second place by the excess, and the
    // first holds for as long as it is more than a quarter of the line itself: Meiryo, 0.352 em of whose
    // 1.2 is descent, stands 1.299 em down at 150%, and at 110% where the first rule puts it.
    double LineAscent(double naturalAscent, ParagraphProperties props, double naturalPitch)
    {
        if (!slideLinePitch)
        {
            return CanonicalTextMeasurer.LineAscentPoints(naturalAscent, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints, naturalPitch);
        }

        var depth = CanonicalTextMeasurer.LineHeightPoints(naturalPitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints);
        var descent = naturalPitch - naturalAscent;
        var byShare = depth * (1 - slideDescentShare) - Math.Max(0, descent - naturalPitch * slideDescentShare);
        if (depth <= naturalPitch ||
            descent > depth * slideDescentShare)
        {
            return Math.Max(depth - descent, byShare);
        }

        return byShare;
    }

    const double slideDescentShare = 0.25;

    // The part of a slide's single line over its baseline. PowerPoint's line is 1.2 em of its largest text
    // in every face (SinglePitch), and it divides that in the proportions of the text's own ascent and
    // descent: 72pt Batang, 0.142 em of whose 1 is descent, stands 1.030 em down where Arial, 0.212 of
    // 1.117, stands 0.972. Text in several faces or sizes brings each run's line so divided, and the
    // tallest ascent and the deepest descent among them are scaled to the line together: Arial beside
    // Batang stands 0.983 em down, beside Meiryo 0.881, and beside Batang at twice its size where Batang
    // alone would. Probed in PowerPoint 16 (2026-12-24): 38 faces and ten pairs, every baseline within a
    // pixel of this at 2px a point.
    float SlideAscent(ParagraphElement paragraph, WrapLine line, float pitch)
    {
        var (ascent, descent) = (0d, 0d);
        foreach (var segment in line.Segments)
        {
            if (!segment.Blank)
            {
                Grow(segment.Properties);
            }
        }

        if (ascent + descent <= 0)
        {
            Grow(MarkProperties(paragraph));
        }

        if (ascent + descent <= 0)
        {
            return pitch;
        }

        return (float) (pitch * ascent / (ascent + descent));

        void Grow(RunProperties properties)
        {
            if (LineMetrics(properties) is not {SlideExtentUnits: var (above, below)} ||
                above + below <= 0)
            {
                return;
            }

            ascent = Math.Max(ascent, properties.FontSizePoints * above / (above + below));
            descent = Math.Max(descent, properties.FontSizePoints * below / (above + below));
        }
    }

    /// <summary>
    /// What comes off the paragraph's last line where the paragraph is the last of a slide's text body.
    /// PowerPoint ends the body at that line's descent, which is short of the line where it is spaced out
    /// (72pt Arial at 150%: 1.578 em of 1.8) and past it where it is pressed (Meiryo at 80%: 1.02 of 0.96),
    /// so text centred in its shape or stood on its foot moves by it, and a table's row is as much
    /// shorter. Nought outside a slide. Probed in PowerPoint 16 (2026-12-24): one line and two, in
    /// Arial, Batang and Meiryo at 80, 100 and 150% in the middle and at the foot of a box, and in
    /// a row of a table.
    /// </summary>
    public float BodyEndTrim(ParagraphElement paragraph, float maxWidth)
    {
        if (!slideLinePitch ||
            TakesNoLine(paragraph) ||
            Wrap(paragraph, maxWidth) is not [.., {Images.Count: 0} last])
        {
            return 0;
        }

        var props = paragraph.Properties;
        var pitch = last.Segments.Count == 0 ? MarkPitch(paragraph) : last.Pitch;
        var ascent = SlideAscent(paragraph, last, pitch);
        var depth = CanonicalTextMeasurer.LineHeightPoints(pitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints);
        return (float) (depth - LineAscent(ascent, props, pitch) - (pitch - ascent));
    }

    public List<float> LayoutParagraphForMeasurement(ParagraphElement paragraph, float maxWidth)
    {
        var lines = LayoutLines(paragraph, maxWidth);
        var heights = new List<float>(lines.Count);
        foreach (var line in lines)
        {
            heights.Add(line.Height);
        }

        return heights;
    }

    /// <summary>
    /// The paragraph's wrapped lines with both width and laid-out height — the fragmenter's richer view
    /// over <see cref="LayoutParagraphForMeasurement"/> (which returns heights only for the shared
    /// table-height math).
    /// </summary>
    public IReadOnlyList<MeasuredLine> LayoutLines(ParagraphElement paragraph, float maxWidth)
    {
        if (TakesNoLine(paragraph))
        {
            return [];
        }

        var props = paragraph.Properties;
        var wrapped = Wrap(paragraph, maxWidth);

        // Where a lowered picture's foot comes below its line depends on where the baseline lands in it.
        if (wrapped.Any(_ => Hang(_.Images, props.LineSpacingRule) > 0))
        {
            return [.. LayoutLineContents(paragraph, maxWidth).Select(_ => new MeasuredLine(_.Width, _.Height))];
        }

        var result = new MeasuredLine[wrapped.Count];
        for (var i = 0; i < wrapped.Count; i++)
        {
            var grid = OnGrid(props, wrapped[i].Pitch);
            var (raised, lowered) = PositionGrown(wrapped[i], props);
            var emphasis = EmphasisGrown(paragraph, wrapped[i], last: i == wrapped.Count - 1);
            var height = (grid?.Height ?? (float) CanonicalTextMeasurer.LineHeightPoints(
                             wrapped[i].Pitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints))
                         + RunBorderGrowth(wrapped[i])
                         + raised
                         + lowered
                         + emphasis.Height;

            // An inline image grows the line exactly as LayoutLineContents places it, or a cell's row
            // height omits its image. The image sits on the baseline, so the line keeps the text
            // descent under it (ImageLineHeight).
            var tallestImage = 0f;
            foreach (var image in wrapped[i].Images)
            {
                tallestImage = Math.Max(tallestImage, Reach(image, props.LineSpacingRule));
            }

            if (tallestImage > 0)
            {
                var natural = NaturalAscent(paragraph, wrapped[i], first: i == 0);
                var ascent = (grid == null
                                 ? (float) LineAscent(natural, props, wrapped[i].Pitch)
                                 : natural + grid.Value.AscentShift)
                             + raised
                             + emphasis.Ascent;
                // A picture alone on its line has no pitch of its own in the wrap: its line is the
                // mark line (MarkProperties: in a cell, the picture's own run) floored on the picture,
                // with the leading a multiple adds under it — must match LayoutLineContents.
                if (wrapped[i].Segments.Count == 0)
                {
                    var markPitch = MarkPitch(paragraph);
                    var markLine = OnGrid(props, markPitch)?.Height ?? (float) CanonicalTextMeasurer.LineHeightPoints(
                        markPitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints);
                    height = ImageLineHeight(markLine + RunBorderGrowth(wrapped[i]), ascent, tallestImage, props.LineSpacingRule, false, markPitch);
                }
                else
                {
                    height = ImageLineHeight(height, ascent, tallestImage, props.LineSpacingRule, HasText(wrapped[i]), wrapped[i].Pitch);
                }
            }

            // A fraction's denominator hangs below the baseline, and the line keeps room for it.
            if (FractionBelow(wrapped[i].Images) is > 0 and var fractionBelow)
            {
                var textAscent = (float) LineAscent(
                    NaturalAscent(paragraph, wrapped[i], first: i == 0), props, wrapped[i].Pitch);
                var above = Math.Max(textAscent, tallestImage);
                height = Math.Max(height, above + fractionBelow);
            }

            result[i] = new(wrapped[i].Width, height);
        }

        return result;
    }

    /// <summary>
    /// The paragraph's wrapped lines with the run segments to paint (text + font per source run) and the
    /// baseline offset — the fragmenter's view for building <see cref="PlacedLine"/>s. Same wrap as
    /// <see cref="LayoutLines"/>, so heights and page counts are unchanged; this adds only the content.
    /// </summary>
    public IReadOnlyList<LaidOutLine> LayoutLineContents(ParagraphElement paragraph, float maxWidth, DropCapCut cut = default)
    {
        if (TakesNoLine(paragraph))
        {
            return [];
        }

        var wrapped = Wrap(paragraph, maxWidth, cut);
        var result = new LaidOutLine[wrapped.Count];
        for (var i = 0; i < wrapped.Count; i++)
        {
            result[i] = Contents(paragraph, wrapped[i], first: i == 0, last: i == wrapped.Count - 1);
        }

        return result;
    }

    // A wrapped line's height, baseline and what is painted on it. The first line of a list paragraph rises to
    // its label, and the last carries the paragraph's mark.
    LaidOutLine Contents(ParagraphElement paragraph, WrapLine line, bool first, bool last)
    {
        var props = paragraph.Properties;
        var textHeight = (float) CanonicalTextMeasurer.LineHeightPoints(
            line.Pitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints);

        var segments = line.Segments;
        var runs = new LaidOutRun[segments.Count];
        var textAscent = 0f;
        for (var segment = 0; segment < segments.Count; segment++)
        {
            runs[segment] = new(segments[segment].X, segments[segment].Width, segments[segment].Text, segments[segment].Properties, segments[segment].Leader, segments[segment].BaselineShift, segments[segment].BorderInside, segments[segment].GlyphX, segments[segment].Glyphs, segments[segment].Ruby?.Guide);
            if (!segments[segment].Blank)
            {
                textAscent = Math.Max(textAscent, AscentPoints(segments[segment]));
            }
        }

        AlignToLargest(runs, props.FontAlignment);

        // An empty mark line has no runs; its baseline still needs the mark's ascent, and its height the
        // mark font's line pitch, so an image-only line (resumes/18's section rules) keeps the
        // paragraph's own font-height row rather than collapsing to the image. A line of blanks alone
        // (a lone leadered tab) is sized by its mark the same way (SetsNoHeight).
        if (segments.All(_ => _.Blank))
        {
            textAscent = AscentPoints(ParagraphFont(paragraph));
            textHeight = (float) CanonicalTextMeasurer.LineHeightPoints(
                MarkPitch(paragraph), props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints);
        }
        else if (first)
        {
            // The first line of a list paragraph rises to its label (RaiseForLabel).
            textAscent = Math.Max(textAscent, LabelAscentPoints(paragraph));
        }

        // A compressed multiple takes its space off the ascent too, so the baseline rides up with the
        // box rather than staying at the font's natural ascent; exact boxes hard-set the baseline at
        // 80% of the declared height, and an at-least box that grows anchors its ink at the bottom —
        // see LineAscentPoints for the probes.
        var naturalPitch = segments.Count == 0 ? MarkPitch(paragraph) : line.Pitch;
        if (slideLinePitch)
        {
            textAscent = SlideAscent(paragraph, line, naturalPitch);
        }

        // On the document grid the box is whole grid pitches and the text is centred in it.
        if (OnGrid(props, naturalPitch) is { } grid)
        {
            textHeight = grid.Height;
            textAscent += grid.AscentShift;
        }
        else
        {
            textAscent = (float) LineAscent(textAscent, props, naturalPitch);
        }

        // A run border (w:bdr) reserves its stack plus w:space above the font's line box and 1.3 times
        // that below it, as LayoutLines charged (BorderStroke.RunBorderReserve, RunBorderBelowScale).
        var runBorderPad = RunBorderPad(line);
        var runBorderGrowth = (float) BorderStroke.LineGrowth(runBorderPad);
        textHeight += runBorderGrowth;
        textAscent += runBorderPad;

        // A run w:position raises or lowers adds its reach above or below, after the spacing rule
        // (PositionGrowth), as LayoutLines charged.
        var (raised, lowered) = PositionGrown(line, props);
        textHeight += raised + lowered;
        textAscent += raised;

        // So do the marks of w:em (EmphasisGrown).
        var emphasis = EmphasisGrown(paragraph, line, last: last);
        textHeight += emphasis.Height;
        textAscent += emphasis.Ascent;

        // An inline image sits with its bottom on the baseline: the ascent is the larger of the text's
        // and the tallest image, and the line keeps the text DESCENT under it (ImageLineHeight).
        var images = line.Images;
        var maxImageHeight = 0f;
        foreach (var image in images)
        {
            maxImageHeight = Math.Max(maxImageHeight, Reach(image, props.LineSpacingRule));
        }

        var hasText = HasText(line);
        var lineHeight = maxImageHeight > 0 ? ImageLineHeight(textHeight, textAscent, maxImageHeight, props.LineSpacingRule, hasText, naturalPitch) : textHeight;

        // A line holding only images puts its baseline on the line BOTTOM — the image sits on the
        // bottom of a line that is max(mark pitch, image) tall, not on the mark font's baseline.
        // XPS-read on _probe_r12 (2026-09-05): a 3.6pt inline rectangle alone in a 12pt Calibri
        // Light paragraph has its baseline 14.8pt under the line top (the full 14.65 pitch), where a
        // text line's sits 11.4. The leading a multiple adds lies under the image, as under text.
        var imageOnlyLeading = props.LineSpacingRule == LineSpacingRule.Auto ? Math.Max(0f, textHeight - naturalPitch) : 0f;
        var ascent = maxImageHeight > 0 &&
                     !hasText
            ? lineHeight - imageOnlyLeading
            : Math.Max(textAscent, maxImageHeight);

        // An exact line's baseline is where its text has it, four fifths of the way down, whatever else
        // stands in the line and whether or not text does. Word-probed (Word 16's XPS, 2026-12-24): a 60pt
        // picture, shape, text box or group has its foot 16, 40 and 80pt down lines of 20, 50 and 100pt,
        // alone in the line and beside text, whose baseline that is.
        if (props.LineSpacingRule == LineSpacingRule.Exactly &&
            images.All(_ => _.Fraction == null))
        {
            ascent = textAscent;
        }

        // The leading an expanding multiple adds under the baseline may hang past the bottom margin;
        // the natural box above it has to fit (see Fragmenter's fit loop for the probe). It never
        // exceeds what lies under the baseline, which an image-only line does not have.
        var overhang = 0f;
        if (props.LineSpacingRule == LineSpacingRule.Auto)
        {
            var leading = textHeight - runBorderGrowth - raised - lowered - naturalPitch - emphasis.Room;
            overhang = Math.Clamp(leading, 0f, Math.Max(0f, lineHeight - ascent));
        }

        // The foot of a lowered picture takes the place of the text's descent, over the leading.
        if (Hang(images, props.LineSpacingRule) is > 0 and var hang)
        {
            lineHeight = Math.Max(lineHeight, ascent + hang + overhang);
        }

        lineHeight = Math.Max(lineHeight, ascent + FractionBelow(images));
        return new(line.Width, lineHeight, ascent, runs, images, line.FootnoteReferenceIds, line.EndnoteReferenceIds, overhang, WrappedInsidePad(line));
    }

    // w:textAlignment: each run moves by a fixed fraction of how much smaller it is than the line's
    // largest — up for top and center, down for bottom (FontAlignment, Word-probed). The runs stay inside
    // the largest run's box, so the line keeps its height.
    static void AlignToLargest(LaidOutRun[] runs, FontAlignment alignment)
    {
        if (alignment == FontAlignment.Baseline ||
            runs.Length < 2)
        {
            return;
        }

        var factor = alignment switch
        {
            FontAlignment.Top => 0.895f,
            FontAlignment.Center => 0.34f,
            _ => -0.105f
        };
        var largest = runs.Max(_ => (float) _.Properties.FontSizePoints);
        for (var index = 0; index < runs.Length; index++)
        {
            var smaller = largest - (float) runs[index].Properties.FontSizePoints;
            if (smaller > 0)
            {
                runs[index] = runs[index] with
                {
                    BaselineShift = runs[index].BaselineShift + factor * smaller
                };
            }
        }
    }

    // The height a line takes on the document grid and how far its baseline drops for it under the text's
    // own ascent (CanonicalTextMeasurer.GridLine), which LineAscent then has no part in; null when the
    // paragraph is not on the grid or its line is an exact one, which Word lays out off the grid.
    //
    // An at-least line is no shorter than the grid lines its text takes, and keeps its text where those
    // would set it, at the foot of the box with the rest of the box above. Read off Word 16's XPS
    // (2026-12-27, Arial at 12, 24 and 36pt on grids of 15.6, 18 and 36pt, at least 5 to 80pt): 12pt text at
    // least 10 to 32pt is 36pt tall on a 36pt grid and 24pt at least 5 to 30pt is 31.2 on a 15.6pt one, where
    // at least 50pt it is 50 with its baseline 42.4 down (_probe_gridleast, 2026-11-28, has two more).
    static (float Height, float AscentShift)? OnGrid(ParagraphProperties props, float naturalPitch)
    {
        if (props.GridLinePitchPoints <= 0 ||
            props.LineSpacingRule == LineSpacingRule.Exactly)
        {
            return null;
        }

        if (props.LineSpacingRule == LineSpacingRule.AtLeast)
        {
            var (cells, centred) = CanonicalTextMeasurer.GridLine(naturalPitch, props.GridLinePitchPoints, 1);
            var least = Math.Max(cells, props.LineSpacingPoints);
            return ((float) least, (float) (least - cells + centred));
        }

        var (height, shift) = CanonicalTextMeasurer.GridLine(naturalPitch, props.GridLinePitchPoints, props.LineSpacingMultiplier);
        return ((float) height, (float) shift);
    }

    /// <summary>
    /// The height of a line carrying an inline image or shape: the image's bottom sits on the
    /// baseline, its height becomes the line's ascent when it is the taller, and the text's descent
    /// stays under the baseline. XPS-read on <c>_probe_inline</c> (2026-09-05; 6/24/48pt pictures and
    /// 4/12/30pt inline rectangles in a 10pt Calibri line): beside a 24pt picture the line is 24 + 2.7
    /// (the text's descent), not 24. An exact rule pins the line whatever it holds.
    ///
    /// <para>The descent is the TEXT runs', so a line holding only the image keeps none: charging one
    /// drifted cards/16, postcards/02, labels/13 and resumes/11's image-only paragraphs from Word.</para>
    ///
    /// <para>A line-spacing MULTIPLE adds to a picture line what it adds to the mark's own line,
    /// <c>(multiple − 1)</c> of the mark font's pitch, under the picture. <c>_probe_picline</c>
    /// (2026-10-11, a 72pt picture alone in a paragraph): under a 10pt Arial mark (11.5pt pitch) the
    /// line is 71.9 single, 77.9 at 1.5 and 83.9 double; under a 30pt mark (34.5) 71.9, 89.3 and 106.7,
    /// and 65.3 at 0.8. Beside two letters of text the three read 74.3, 79.7 and 113.3.</para>
    /// </summary>
    static float ImageLineHeight(float textHeight, float textAscent, float tallestImage, LineSpacingRule rule, bool hasText, float naturalPitch)
    {
        if (rule == LineSpacingRule.Exactly)
        {
            return textHeight;
        }

        if (!hasText &&
            rule == LineSpacingRule.Auto)
        {
            return Math.Max(naturalPitch, tallestImage) + (textHeight - naturalPitch);
        }

        var descent = hasText ? Math.Max(0f, textHeight - textAscent) : 0f;
        return Math.Max(textHeight, tallestImage + descent);
    }

    /// <summary>
    /// The line a box takes standing alone in its paragraph — an inline WordArt's, sized as a picture
    /// alone on its line (<see cref="ImageLineHeight"/>): the mark's line floored on the box, with the
    /// leading a multiple adds under it, and the box at the top of the mark's pitch where the mark is
    /// the taller. Word's XPS (2026-10-27) gives business/06's 32.3pt LOGO box on a 1.2-spaced 12pt
    /// Calibri Light mark the 37.5pt line this gives.
    /// </summary>
    internal (float Height, float BoxTop) BoxLine(ParagraphElement host, float boxHeight)
    {
        var props = host.Properties;
        var markPitch = MarkPitch(host);
        var markLine = OnGrid(props, markPitch)?.Height ?? (float) CanonicalTextMeasurer.LineHeightPoints(
            markPitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints);
        var height = ImageLineHeight(markLine, 0, boxHeight, props.LineSpacingRule, false, markPitch);
        if (props.LineSpacingRule == LineSpacingRule.Exactly)
        {
            return (height, 0);
        }

        return (height, Math.Max(0f, markPitch - boxHeight));
    }

    // Whether a wrapped line carries any text glyphs beside its images.
    static bool HasText(WrapLine line)
    {
        foreach (var segment in line.Segments)
        {
            if (!string.IsNullOrWhiteSpace(segment.Text))
            {
                return true;
            }
        }

        return false;
    }

    // The natural baseline ascent of a wrapped line: the tallest of its segments, or the mark font for a
    // line with no text (or measured widths-only, with no segments built).
    float NaturalAscent(ParagraphElement paragraph, WrapLine line, bool first)
    {
        if (slideLinePitch)
        {
            return SlideAscent(paragraph, line, line.Pitch);
        }

        var ascent = SegmentAscent(line);
        if (ascent > 0)
        {
            // The first line of a list paragraph rises to its label (RaiseForLabel).
            if (first)
            {
                return Math.Max(ascent, LabelAscentPoints(paragraph));
            }

            return ascent;
        }

        return AscentPoints(MarkProperties(paragraph));
    }

    // The reserve of a line that starts with the letters of a bordered run whose leading space hung on
    // the line above (LaidOutLine.DrawPad) — zero for every other line. XPS-read on _probe_bdrwrap
    // (2026-10-31, a 7.5pt single with 10pt space, its run wrapped onto a line of its own): Word drew
    // that line's baseline 22.2pt under a plain line's (the 22pt reserve) and the paragraph's next line
    // 51pt under (2.3 times it), yet the paragraph after sat where plain lines put it, over the box.
    static float WrappedInsidePad(WrapLine line)
    {
        if (line.Segments.Count == 0 ||
            line.Segments[0] is not {BorderInside: true, Properties.Border: { } border, Ruby: null} first ||
            first.Text.StartsWith(' '))
        {
            return 0;
        }

        return (float) BorderStroke.RunBorderReserve(border);
    }

    // How much a line's run borders grow it (BorderStroke.LineGrowth).
    static float RunBorderGrowth(WrapLine line) =>
        (float) BorderStroke.LineGrowth(RunBorderPad(line));

    // The tallest run-border reserve on a line, in points — zero when no run on it carries a w:bdr.
    static float RunBorderPad(WrapLine line)
    {
        var pad = 0d;
        foreach (var segment in line.Segments)
        {
            // A run whose text begins with a space draws its box inside the line and reserves nothing
            // (BorderStroke.RunBorderReserves).
            if (segment.Properties.Border is { } border &&
                !segment.BorderInside)
            {
                pad = Math.Max(pad, BorderStroke.RunBorderReserve(border));
            }
        }

        return (float) pad;
    }

    // The widest line's UNROUNDED width (WrapLine.LinearWidth), which is what a caller that sizes a box
    // to its text needs: the fit test compares the unrounded width against the measure, so a column
    // sized to the pen-rounded width would wrap its own text whenever the rounding went down.
    public float MeasureParagraphNaturalWidth(ParagraphElement paragraph, float maxWidth) =>
        WidestLine(Wrap(paragraph, maxWidth));

    // The autofit MINIMUM (TableLayout.MeasureCellContentWidth): the widest line at a 1pt measure, where
    // every word lands on its own line, with its indents. It wraps widths-only and caches the number rather than the
    // lines, since the wrap memo would retain one WrapLine per word for the whole conversion.
    readonly ConcurrentDictionary<ParagraphElement, float> longestTokenCache = [];

    public float MeasureLongestTokenWidth(ParagraphElement paragraph) =>
        longestTokenCache.GetOrAdd(
            paragraph,
            static (key, measurer) => measurer.WidestIndentedLine(key, measurer.BuildWrap(key, minimumMeasure, buildItems: false, splitOverlong: false)),
            this);

    public float MeasureUnwrappedWidth(ParagraphElement paragraph) =>
        WidestIndentedLine(paragraph, Wrap(paragraph, float.MaxValue / 4));

    // The widest line with the indents that stand beside it, which an autofit column holds too: the first
    // line's text starts where w:firstLine, w:hanging or a list's marker puts it, and the others' at the
    // left indent. Read over COM (2026-12-24, _probe_tables4): "Alpha two three" widens its column by 50pt
    // under a left, a right or a first-line indent of 50; a column kept to its longest word is 36.55pt, and
    // 85.05 under a hanging indent of 50, which "Alpha" stands clear of and "three" does not. A right
    // indent out of the cell leaves the column as it is.
    float WidestIndentedLine(ParagraphElement paragraph, IReadOnlyList<WrapLine> lines)
    {
        var properties = paragraph.Properties;
        var beside = (float) (properties.LeftIndentPoints + Math.Max(0, properties.RightIndentPoints));
        var widest = 0f;
        for (var index = 0; index < lines.Count; index++)
        {
            var first = index == 0 ? FirstLineTextStart(paragraph) : 0;
            widest = Math.Max(widest, lines[index].LinearWidth + beside + first);
        }

        return widest;
    }

    // 1pt: narrow enough that no word fits beside another, so every word breaks onto its own line.
    const float minimumMeasure = 1f;

    static float WidestLine(IReadOnlyList<WrapLine> lines)
    {
        var widest = 0f;
        foreach (var line in lines)
        {
            if (line.LinearWidth > widest)
            {
                widest = line.LinearWidth;
            }
        }

        return widest;
    }

    LaidOutFraction FractionBox(MathFraction fraction)
    {
        float Width(IReadOnlyList<Run> level) =>
            (float) CanonicalTextMeasurer.PixelsToPoints(level.Sum(_ => InFonts(_.Text, _.Properties).Sum(piece => TextPixels(piece.Properties, piece.Text))));

        var numeratorAscent = fraction.Numerator.Count > 0 ? MathFractionLayout.NumeratorAscent * (float) fraction.Numerator[0].Properties.FontSizePoints : 0;
        var denominatorDescent = 0f;
        var denominator = fraction.Denominator;
        if (denominator.Count > 0 &&
            resolveFont(denominator[0].Properties.FontFamily, denominator[0].Properties.Bold, denominator[0].Properties.Italic) is { } metrics)
        {
            denominatorDescent = (float) ((double) metrics.DescentUnits / metrics.UnitsPerEm * denominator[0].Properties.FontSizePoints);
        }

        return new(
            fraction,
            Width(fraction.Numerator),
            Width(denominator),
            MathFractionLayout.NumeratorBaseline + numeratorAscent,
            MathFractionLayout.DenominatorBaseline(fraction.SizePoints) + denominatorDescent);
    }

    // How far a picture's box reaches above its line's baseline. w:position moves a picture as it moves
    // text (PositionGrowth), on an exact line without a word in the line's height. Word-probed
    // (2026-12-24, PDF-read, a 40pt picture beside 11pt Calibri, alone, at single and double spacing and
    // on an exact 50pt line): raised 24pt it stood 24pt above the text's baseline and pushed its line
    // down by as much, and lowered 24pt the next line's.
    static float Reach(LaidOutImage image, LineSpacingRule rule) =>
        rule == LineSpacingRule.Exactly ? image.BoxHeight : image.BoxHeight + image.Raised;

    // How far the pictures w:position lowers hang under their line's baseline.
    static float Hang(IReadOnlyList<LaidOutImage> images, LineSpacingRule rule)
    {
        var hang = 0f;
        if (rule != LineSpacingRule.Exactly)
        {
            foreach (var image in images)
            {
                hang = Math.Max(hang, -image.Raised);
            }
        }

        return hang;
    }

    // How far a line's fractions reach under its baseline: a line holding one keeps that much below it.
    static float FractionBelow(IReadOnlyList<LaidOutImage> images)
    {
        var below = 0f;
        foreach (var image in images)
        {
            below = Math.Max(below, image.Fraction?.Below ?? 0);
        }

        return below;
    }

    // The baseline sits (line box − descent) below the line-box top — the line gap stacks above the text,
    // the descent below it (FontMetrics.BaselineAscentUnits, Word-probed across 23 faces). Neither the hhea
    // ascender (0.2 em high on Calibri) nor usWinAscent (0.07 em low on Aptos) is that quantity. The line
    // PITCH is the same box, so the two agree by construction.
    float AscentPoints(RunProperties fontProperties)
    {
        var metrics = LineMetrics(fontProperties);
        if (metrics == null)
        {
            return 0;
        }

        return (float) (metrics.BaselineAscentPoints(fontProperties.FontSizePoints) + DeclaredRise(metrics, fontProperties)) + ShadowRise(fontProperties);
    }

    /// <summary>
    /// How far a run's font reaches above its baseline and how tall its line box is, at the size the run is
    /// written in: a superscript's own, not the smaller one it is drawn at.
    /// </summary>
    public (float Ascent, float Height) FontBox(RunProperties properties)
    {
        if (LineMetrics(properties) is not { } metrics)
        {
            return ((float) properties.FontSizePoints, (float) (properties.FontSizePoints * slideLineEms));
        }

        return ((float) metrics.BaselineAscentPoints(properties.FontSizePoints), (float) metrics.LinePitchPoints(properties.FontSizePoints));
    }

    // The same ascent before its descent is put on the pixel grid: what a line's box is made of, as
    // against where its baseline is drawn.
    float UnsnappedAscentPoints(RunProperties fontProperties)
    {
        var metrics = LineMetrics(fontProperties);
        if (metrics == null)
        {
            return 0;
        }

        return (float) ((double) metrics.BaselineAscentUnits / metrics.UnitsPerEm * fontProperties.FontSizePoints + DeclaredRise(metrics, fontProperties)) + ShadowRise(fontProperties);
    }

    // A run that declares its own line (RunProperties.LinePitchPoints) puts the share of what the line
    // adds over the face's box that LinePitchShareAbove says above its text: Excel prints a wrapped
    // cell of one line where it prints the same text unwrapped, business-plan-checklist's top-aligned
    // first lines 3-4px under the row's rule as before and a bottom-aligned cell's line no higher.
    static double DeclaredRise(FontMetrics metrics, RunProperties properties)
    {
        if (properties.LinePitchPoints is { } declared)
        {
            return (declared - metrics.LinePitchPoints(properties.FontSizePoints)) * properties.LinePitchShareAbove;
        }

        return 0;
    }

    // A run's w14:shadow takes room in its line: Word deepens the line by the shadow's vertical offset,
    // under the text for a shadow cast down and over it for one cast up. Probed on menus/07's 66pt
    // Rockwell Bold title over a 6pt cell rule (_probe_m07s, read off Word's pages): without its shadow
    // the rule stands 5px (150 DPI) higher and matches the line alone (_probe_bigline: 77.5pt); a 12pt
    // shadow cast straight down sets the rule 24px lower, cast straight up 24px lower too with the
    // glyphs 24px lower in the line, and cast at 44 degrees 16px lower (TextEffectGeometry.ShadowOffset is
    // 11.3pt there, 23.6px, and 16.4 at 44 degrees).
    static float ShadowReach(RunProperties properties)
    {
        if (properties.Shadow is { } shadow)
        {
            return (float) Math.Abs(TextEffectGeometry.ShadowOffset(shadow, properties.FontSizePoints).Y);
        }

        return 0f;
    }

    static float ShadowRise(RunProperties properties)
    {
        if (properties.Shadow is {DirectionDegrees: var direction} &&
            Math.Sin(direction * Math.PI / 180) < 0)
        {
            return ShadowReach(properties);
        }

        return 0f;
    }

    /// <summary>
    /// The font's strikethrough stroke at a run's size: how far its top sits ABOVE the baseline, and its
    /// thickness (at least one pixel), each to the whole pixel of the 120-dpi grid, of the em as drawn. Word
    /// strikes text through there, whatever the line it is on: XPS-read 2026-12-24 for Arial, Calibri, Times
    /// New Roman, Aptos, Verdana and Consolas at 9, 11, 16, 24 and 48pt, all 30 to the pixel (24pt Arial 10
    /// and 2, 48pt Calibri 20 and 5). A footnote or endnote separator is the same stroke of the separator
    /// paragraph's font — XPS-read 2026-09-05 on <c>_probe_fn_l/_m/_o</c>: Calibri 20pt puts the rule 4.8pt
    /// above the baseline at 1.2pt thick, Calibri 40pt 10.2 / 2.4, Times New Roman 40pt 10.2 / 1.8 and Aptos
    /// 12pt 4.2 / 0.6. A font with no <c>OS/2</c> stroke falls back to a quarter em, one pixel thick.
    /// </summary>
    public (float Above, float Thickness) StrikeoutBand(RunProperties fontProperties)
    {
        var size = CanonicalTextMeasurer.DrawnEmPoints(VerticalRunPosition.RenderSizePoints(fontProperties));
        var metrics = resolveFont(fontProperties.FontFamily, fontProperties.Bold, fontProperties.Italic);
        if (metrics is not {StrikeoutSize: > 0})
        {
            return ((float) (size * 0.25), (float) pixelPoints);
        }

        var em = CanonicalTextMeasurer.PixelsFromPoints(size) / metrics.UnitsPerEm;
        return (Whole(metrics.StrikeoutPosition * em), Math.Max((float) pixelPoints, Whole(metrics.StrikeoutSize * em)));

        static float Whole(double pixels) =>
            (float) (Math.Round(pixels, MidpointRounding.AwayFromZero) * pixelPoints);
    }

    /// <summary>
    /// Where a run is struck through (<see cref="PlacedRun.Strike"/>): by the run's own font under a piece in
    /// one it borrows from, and at the run's whole size through its small capitals. Null for one that is not,
    /// and in a slide or a sheet, whose strikes have not been measured.
    /// </summary>
    public (float Above, float Thickness)? Strike(RunProperties properties)
    {
        if (!drawsAtWordPixels ||
            !(properties.Strikethrough || properties.DoubleStrikethrough))
        {
            return null;
        }

        var font = properties.Borrower ?? properties;
        return StrikeoutBand(
            font with
            {
                FontSizePoints = properties.RuledSizePoints ?? properties.FontSizePoints
            });
    }

    /// <summary>
    /// The font a paragraph's mark line takes — a note separator paragraph carries no runs, and its rule
    /// is drawn against this font's baseline (<see cref="StrikeoutBand"/>).
    /// </summary>
    public static RunProperties MarkFont(ParagraphElement paragraph) => MarkProperties(paragraph);

    // The horizontal scale a run's advances measure at: the conversion's own font width scale, then the
    // run's w:w (RunProperties.CharacterScalePercent).
    double WidthScale(RunProperties properties) =>
        fontWidthScale * properties.CharacterScalePercent / 100;

    /// <summary>
    /// The width in points of a short run of text in the given font, and in those it borrows from — for
    /// placing a right-aligned list marker just before its text. Zero when the font does not resolve.
    /// </summary>
    public float MeasureRunWidth(string text, RunProperties properties)
    {
        var metrics = resolveFont(properties.FontFamily, properties.Bold, properties.Italic);
        if (metrics == null)
        {
            return 0;
        }

        if (borrower?.Split(text, properties, metrics) is not { } fontPieces)
        {
            return Width(text, metrics);
        }

        return fontPieces.Sum(_ => Width(_.Text, _.Metrics));

        float Width(string piece, FontMetrics font) =>
            (float) (CanonicalTextMeasurer.MeasureWidthPoints(font, piece, VerticalRunPosition.RenderSizePoints(properties), WidthScale(properties), Kerning(font, properties), GlyphFeatures.Of(properties)) +
                     properties.CharacterSpacingPoints * piece.Length);
    }

    /// <summary>
    /// Text that is set outside a paragraph's own lines (a list marker, a level of a fraction) in the pieces
    /// it is drawn in: the whole of it, or a piece for each font where its own lacks some of it. The text of
    /// a paragraph is split where its lines are made (<see cref="Flatten"/>).
    /// </summary>
    internal IReadOnlyList<(string Text, RunProperties Properties)> InFonts(string text, RunProperties properties)
    {
        if (borrower != null &&
            resolveFont(properties.FontFamily, properties.Bold, properties.Italic) is { } metrics &&
            borrower.Split(text, properties, metrics) is { } fontPieces)
        {
            return [.. fontPieces.Select(_ => (_.Text, _.Borrowed ?? properties))];
        }

        return [(text, properties)];
    }

    /// <summary>
    /// The font a list marker draws in — a Word list's own (<see cref="NumberingInfo.Look"/>), or the
    /// paragraph's first-run properties at the level's own size when it declares one — swapped to the
    /// bullet face for glyph markers. Shared by the fragmenter's marker placement and the first-line
    /// shift below so measure and paint agree.
    /// </summary>
    internal static RunProperties MarkerProperties(ParagraphElement paragraph, NumberingInfo numbering)
    {
        var useBulletFont = FontHelpers.UseBulletFont(numbering.Text, numbering.FontFamily);
        if (numbering.Look is { } look)
        {
            if (!useBulletFont)
            {
                return look;
            }

            return look with
            {
                FontFamily = "Morph Bullets",
                Bold = false,
                Italic = false
            };
        }

        var firstProperties = paragraph.Runs.Count > 0 ? paragraph.Runs[0].Properties : new();
        return new()
        {
            FontFamily = useBulletFont
                ? "Morph Bullets"
                : numbering is {DrawsInOwnFont: true, FontFamily: { } own}
                    ? own
                    : firstProperties.FontFamily,
            FontSizePoints = numbering.FontSizePoints ?? firstProperties.FontSizePoints,
            Bold = !useBulletFont &&
                   firstProperties.Bold,
            ColorHex = numbering.ColorHex ?? firstProperties.ColorHex
        };
    }

    /// <summary>
    /// How far over its line's baseline a list marker is drawn, in points: a superscript's raise, and what
    /// <c>w:position</c> lifts it by.
    /// </summary>
    internal float MarkerShift(RunProperties properties)
    {
        var shift = (float) properties.BaselineShiftPoints;
        if (properties.VerticalAlignment != VerticalRunAlignment.Baseline &&
            resolveFont(properties.FontFamily, properties.Bold, properties.Italic) is { } metrics)
        {
            shift += VerticalRunPosition.BaselineShiftPoints(properties, (double) metrics.DescentUnits / metrics.UnitsPerEm * properties.FontSizePoints);
        }

        return shift;
    }

    /// <summary>
    /// How far a list label rises above its line's baseline, in points: the ascent of the face the
    /// label is declared in (<c>w:lvl/w:rPr/w:rFonts</c>) at the label's size. Word sets the label
    /// on the first line as it would a run, except that only its ascent counts — the line's descent
    /// stays the text's. Word-probed 2026-10-11 (<c>_probe_bullet</c>, <c>_probe_bulletcal</c>: one-line
    /// list paragraphs of 24pt Arial and of 24pt Calibri, pitch read between their baselines):
    ///
    /// <list type="bullet">
    /// <item>A Symbol bullet at the text's size sets Arial lines 29.4pt apart against the text's own
    /// 27.6 — Symbol's ascent (1.0054 em) over Arial's descent — and Calibri lines 30.4 against
    /// 29.3. A continuation line of the same paragraph keeps the text's pitch.</item>
    /// <item>The same bullet declared 48pt, or a 48pt "1.", sets the lines 53.4pt and 50.2pt apart:
    /// the label's ascent at its own size over the text's descent, and nothing for the label's
    /// descent (which alone would have taken the Symbol line to 58.8).</item>
    /// <item>A label smaller than the text (8pt), one in a face with less ascent (Courier New,
    /// Wingdings) and one with no face of its own change nothing.</item>
    /// <item>A label in Microsoft YaHei carries that face's East Asian leading above it (35.2pt).</item>
    /// </list>
    ///
    /// Symbol and Wingdings are not bundled (their glyphs draw from the embedded bullet subset), so
    /// their ascents are the faces' own <c>usWinAscent</c> over 2048: 2059 and 1841. Zero when the
    /// paragraph has no label, or the label's face is the text's and its size is not declared. Zero on a
    /// slide too: PowerPoint's line is as deep under a bullet of four times the text's size, in Arial,
    /// Batang or Meiryo, as under none (probed 2026-12-24).
    /// </summary>
    float LabelAscentPoints(ParagraphElement paragraph)
    {
        if (slideLinePitch || paragraph.Properties.Numbering is not { } numbering || string.IsNullOrEmpty(numbering.Text))
        {
            return 0;
        }

        var firstProperties = paragraph.Runs.Count > 0 ? paragraph.Runs[0].Properties : MarkProperties(paragraph);
        var family = numbering.FontFamily;
        var raised = Math.Max(0, (float) (numbering.Look?.BaselineShiftPoints ?? 0));
        if (numbering.Look is { } look &&
            !FontHelpers.IsProprietaryBulletFont(family))
        {
            // In the text's own face and size it changes nothing, unless it is raised
            if (raised == 0 &&
                look.FontSizePoints <= firstProperties.FontSizePoints &&
                look.FontFamily.Equals(firstProperties.FontFamily, StringComparison.OrdinalIgnoreCase))
            {
                return 0;
            }

            return AscentPoints(look) + raised;
        }

        var size = numbering.Look?.FontSizePoints ?? numbering.FontSizePoints ?? firstProperties.FontSizePoints;
        if (family == null)
        {
            // The label is in the text's face: it only stands taller when it is declared larger.
            if (numbering.FontSizePoints == null)
            {
                return 0;
            }

            return AscentPoints(
                firstProperties with
                {
                    FontSizePoints = size
                });
        }

        if (family.Equals("Symbol", StringComparison.OrdinalIgnoreCase))
        {
            return (float) (size * 2059 / 2048.0) + raised;
        }

        if (family.Equals("Wingdings", StringComparison.OrdinalIgnoreCase))
        {
            return (float) (size * 1841 / 2048.0) + raised;
        }

        if (FontHelpers.IsProprietaryBulletFont(family))
        {
            return 0;
        }

        var metrics = resolveFont(family, false, false);
        if (metrics == null)
        {
            return 0;
        }

        return (float) metrics.BaselineAscentPoints(size);
    }

    /// <summary>
    /// How far the FIRST line's text starts right of the paragraph's LeftIndent (negative: left of
    /// it), past the list marker. Continuation lines stay at the LeftIndent.
    /// </summary>
    public float MarkerTextShift(ParagraphElement paragraph) =>
        MarkerPlacement(paragraph).TextShift;

    /// <summary>
    /// Where a list paragraph's first line puts its marker and its text, both relative to the
    /// paragraph's LeftIndent.
    ///
    /// The marker starts at the first line's own indent (left + firstLine − hanging), or ends there
    /// when right-aligned. What follows it is the level's suffix (<c>w:lvl/w:suff</c>), Word-probed in
    /// <c>_probe_list_suffix</c> at 28pt over three hanging indents:
    /// * a tab runs to the first stop past the marker's end — the hanging indent's own stop at the
    ///   LeftIndent when the marker ends before it (the ordinary case), else the next DEFAULT-interval
    ///   stop. <c>_probe_numtab</c>: a "888." ending 96.5pt from the margin put its text at exactly 108pt,
    ///   the next 36pt multiple. With no hanging indent there is no stop at the LeftIndent, so the text
    ///   goes to the next default stop: "1." at 36pt with its text at 72pt.
    /// * a space sets the text one space (in the marker's font) after the marker's end;
    /// * nothing sets the text against it.
    /// Custom tab stops are not consulted.
    ///
    /// Beside a float the marker starts where the text may, at <paramref name="startAt"/>, and what follows
    /// it goes on from there: Word (its XPS, 2026-12-25) stood the number of a paragraph indented 36pt and
    /// hanging as far at the edge of a 100pt picture at the margin and its text at 144pt, the default stop
    /// past it, and beside a picture of 80pt at 108.
    /// </summary>
    public (float MarkerOffset, float TextShift) MarkerPlacement(ParagraphElement paragraph, float? startAt = null)
    {
        var properties = paragraph.Properties;
        if (properties.Numbering is not {TakesRoom: true} numbering)
        {
            return (0, 0);
        }

        var markerProperties = MarkerProperties(paragraph, numbering);
        var markerWidth = MeasureRunWidth(numbering.Text, markerProperties);
        var hanging = (float) properties.HangingIndentPoints;
        var start = (float) properties.FirstLineIndentPoints - hanging;
        if (startAt is { } moved)
        {
            start = numbering.MarkerRightAligned ? moved + markerWidth : moved;
        }

        // w:lvlJc="right" anchors the marker's RIGHT edge at the number position, the numeral
        // growing leftward into the margin so the periods of I./VIII./XVIII. line up —
        // _probe_numtab's right edges landed within 3px of the position at two geometries.
        float markerOffset;
        float markerEnd;
        if (numbering.MarkerRightAligned)
        {
            markerOffset = start - markerWidth;
            markerEnd = start;
        }
        else
        {
            markerOffset = start;
            markerEnd = start + markerWidth;
        }

        switch (numbering.Suffix)
        {
            case ListMarkerSuffix.Nothing:
                return (markerOffset, markerEnd);
            case ListMarkerSuffix.Space:
                return (markerOffset, markerEnd + MeasureRunWidth(" ", markerProperties));
        }

        // A right-aligned marker that ends at the LeftIndent with no hanging indent sets its text at the
        // LeftIndent too: agendas-minutes/14's List Number (left=288 firstLine=0, its level's "I." right-
        // aligned) puts "CALL TO ORDER" at 288 and its numeral just before it in Word, where taking the next
        // default stop stood the text 44px right
        if ((start < -0.01f && markerEnd <= -0.01f) ||
            (numbering.MarkerRightAligned && markerEnd <= 0.01f))
        {
            return (markerOffset, 0);
        }

        var interval = properties.DefaultTabStopPoints > 0.01 ? properties.DefaultTabStopPoints : 36.0;
        var absoluteEnd = properties.LeftIndentPoints + markerEnd;
        var stop = (Math.Floor(absoluteEnd / interval) + 1) * interval;
        return (markerOffset, (float) (stop - properties.LeftIndentPoints));
    }

    /// <summary>A run's text measured as the line measures it, in points: what places a fraction's runs.</summary>
    internal float TextWidthPoints(RunProperties properties, string text) =>
        (float) CanonicalTextMeasurer.PixelsToPoints(TextPixels(properties, text));

    // A piece of text measured as Flatten measures a token of its run: the run's face at its render
    // size, width scale, kerning and tracking. What a hyphenated word's head and tail measure.
    double TextPixels(RunProperties properties, string text)
    {
        var metrics = resolveFont(properties.FontFamily, properties.Bold, properties.Italic);
        if (metrics is not {AdvanceWidths.Count: > 0})
        {
            return 0;
        }

        return TextPixels(metrics, properties, text);
    }

    double TextPixels(FontMetrics metrics, RunProperties properties, string text)
    {
        var features = GlyphFeatures.Of(properties);
        var pixels = CanonicalTextMeasurer.LinearPixels(metrics, text, VerticalRunPosition.RenderSizePoints(properties), WidthScale(properties), Kerning(metrics, properties), features);
        if (properties.CharacterSpacingPoints != 0)
        {
            // Tracking follows each glyph, one that draws several characters once (GlyphFeatures).
            var count = metrics.Substitute(text, features)?.Count ?? text.Length;
            pixels += CanonicalTextMeasurer.PixelsFromPoints((float) (properties.CharacterSpacingPoints * count));
        }

        return pixels;
    }

    // Word applies pair kerning to a run whose size reaches the resolved w:kern threshold; zero (the
    // spec default when docDefaults declare no kern) disables it. The parser resolves the threshold,
    // including the built-in-Normal default (_probe_kern_*, _probe_kerncascade).
    internal static bool KerningEnabled(RunProperties properties) =>
        properties.KerningMinFontSizePoints > 0 &&
        properties.FontSizePoints >= properties.KerningMinFontSizePoints;

    // The pairs a run set in the font takes: none where it does not kern, and GPOS's alone where it asks
    // for a typographic feature (RunProperties.HasTypographicFeatures). The painters ask the same question
    // to kern what they draw (CanonicalTextMeasurer.KernShiftsPoints).
    internal static PairKerning? Kerning(FontMetrics metrics, RunProperties properties)
    {
        if (!KerningEnabled(properties))
        {
            return null;
        }

        if (properties.HasTypographicFeatures)
        {
            return metrics.KernPairs?.OpenTypeOnly;
        }

        return metrics.KernPairs;
    }

    // Whether Word draws a run of compatibility mode 15 at its font's hinted widths, or at the plain
    // advances rounded to the pixel, which is how it draws one it sets by the font's OpenType tables: one
    // that asks for a typographic feature, whatever comes of it, or is kerned by GPOS. A run of the bold
    // simulation is drawn at the hinted widths all the same. Read off Word's XPS (Word 16, 2026-12-24):
    // Century Gothic's 10pt i is 4px and 3 where the run asks; Verdana's 9pt g 10px and 9 where it kerns;
    // Rockwell's 12pt h 12px kerned or not, by a kern table; Franklin Gothic Demi's 12pt s 10px, 9 where it
    // asks, and 11 in the bold simulation asking or not. The plain advance is rounded as it stands and the
    // hinted one by way of its 64ths: Verdana's 9pt h, 9.492px, is 9px kerned and 10 otherwise.
    static bool IsDrawnAtHintedWidths(RunProperties properties, PairKerning? kerning) =>
        properties.SyntheticBold == SyntheticBold.Simulated ||
        !properties.HasTypographicFeatures &&
        kerning is not { IsOpenType: true };

    /// <summary>
    /// The glyphs a run's font makes of a text for the features the run asks for (<see cref="PlacedRun.Glyphs"/>);
    /// null where each character is drawn by its own.
    /// </summary>
    internal IReadOnlyList<GlyphCluster>? Glyphs(RunProperties properties, string text)
    {
        var features = GlyphFeatures.Of(properties);
        if (features.IsNone)
        {
            return null;
        }

        return resolveFont(properties.FontFamily, properties.Bold, properties.Italic)?.Substitute(text, features);
    }

    public float MeasureParagraphHeightWithWidth(ParagraphElement paragraph, float maxWidth)
    {
        var props = paragraph.Properties;
        var lines = LayoutLines(paragraph, maxWidth);
        var total = (float) props.SpacingBeforePoints;
        foreach (var line in lines)
        {
            total += line.Height;
        }

        // An empty paragraph is a visual spacer — Word emits its mark's line but not the after-spacing.
        if (lines.Count != 1 || lines[0].Width > 0)
        {
            total += (float) props.SpacingAfterPoints;
        }

        return total;
    }

    // Pixels: the unrounded linear advance, summed per line and quantized once (pen-position rounding).
    // Text, Properties: carried for the line's segments; never in the width/pitch arithmetic.
    // BreaksBefore: may start a line though the piece before is not a space (after a hyphen, TokenizeText;
    // on either side of a drawing, BreakBesideDrawings; beside an ideograph, BreakBesideIdeographs).
    // IsSpace with no text: the gap between East Asian text and Latin, where the line may break there.
    // BaselineShift: the run's super/subscript shift (VerticalRunPosition).
    // IsInset: a run border's side reserve (BorderStroke.RunBorderGlyphInset) — moves the pen, joins the
    // neighbouring word, belongs to no segment. Closes: the reserve after the run's text, not before.
    // FitPixels: what the piece costs the line OVER what it moves the pen (a run border's full reserve).
    // BorderInside: text of a bordered run that begins with a space, whose border grows no line
    // (BorderStroke.RunBorderReserves); on every piece of the run, since the RUN's first character decides.
    // Continues: the rest of the word the piece before it began, in another font (GlyphBorrower), or an East
    // Asian letter or a mark beside one where the line may not break (BreakBesideIdeographs).
    // Ruby: a phonetic guide and its base, which the piece holds whole and in place of text of its own.
    // Footnote/EndnoteReferenceId: the note the run cites, on its first text piece only.
    readonly record struct Piece(bool IsSpace, double Pixels, float Pitch, string Text, RunProperties Properties, LaidOutImage? Image, bool IsBreak, bool IsTab, PositionalTab? Positional = null, bool BreaksBefore = false, float BaselineShift = 0, bool IsInset = false, string? FootnoteReferenceId = null, string? EndnoteReferenceId = null, double FitPixels = 0, bool Closes = false, bool BorderInside = false, bool Continues = false, RubyBox? Ruby = null);

    // Blank: the segment holds only spaces, or is a tab's leader — what sets no line's height (IsBlank).
    // Ruby: the phonetic guide over it and any more of the guide's base that follows it.
    readonly record struct WrapSegment(float X, float Width, string Text, RunProperties Properties, TabLeader Leader = TabLeader.None, float BaselineShift = 0, bool BorderInside = false, IReadOnlyList<float>? GlyphX = null, bool Blank = false, IReadOnlyList<GlyphCluster>? Glyphs = null, RubyBox? Ruby = null);

    // Width is the pen position the line reached, rounded once onto the pixel grid — where a painter
    // and an alignment place things. LinearWidth is the same total unrounded, which is the quantity Word
    // tests against the measure and sizes an autofit column from.
    readonly record struct WrapLine(float Width, float LinearWidth, float Pitch, IReadOnlyList<WrapSegment> Segments, IReadOnlyList<LaidOutImage> Images, IReadOnlyList<string>? FootnoteReferenceIds = null, IReadOnlyList<string>? EndnoteReferenceIds = null, float Raised = 0, float Lowered = 0, (bool Above, bool Below) Marked = default);

    // The same (paragraph, width) is wrapped over and over (a cell's height then its placement, a header
    // or footer per page). The wrap is a pure function of the two: ParagraphElement is init-only and a
    // per-page paragraph (a PAGE field) is cloned, not mutated (Fragmenter.SubstitutePageFields), so
    // reference identity is a sound key. Concurrent because the layout spec tests share one static
    // measurer across parallel tests; a racing duplicate build is simply discarded. Results are shared,
    // so nothing downstream may mutate a WrapLine's lists.
    readonly ConcurrentDictionary<(ParagraphElement Paragraph, float MaxWidth, DropCapCut Cut), IReadOnlyList<WrapLine>> wrapCache = [];

    IReadOnlyList<WrapLine> Wrap(ParagraphElement paragraph, float maxWidth, DropCapCut cut = default) =>
        wrapCache.GetOrAdd(
            (paragraph, maxWidth, cut),
            static (key, measurer) => measurer.RaiseForLabel(key.Paragraph, measurer.BuildWrap(key.Paragraph, key.MaxWidth, buildItems: true, cut: key.Cut)),
            this);

    /// <summary>
    /// The tables' geometries a layout by this measurer works out (<c>Fragmenter.TableGeometry</c>), kept
    /// for as long as the measurer where it outlives a layout (<see cref="MeasureMemory"/>); null where
    /// each layout keeps its own. A geometry is the table's, the width's and the measurer's alone.
    /// </summary>
    internal Dictionary<(TableElement Table, float Width), (float[] ColWidths, float[] RowHeights)>? TableGeometries { get; set; }

    /// <summary>
    /// Hands what was measured of each paragraph in <paramref name="kept"/> on to the paragraph it is
    /// paired with, and forgets everything else: for a measurer that outlives one parse of a document
    /// (<see cref="MeasureMemory"/>), each parse making its paragraphs afresh. The pairing is the
    /// caller's word that the two are measured alike. Returns how many wraps were handed on.
    /// </summary>
    public int Carry(IReadOnlyDictionary<ParagraphElement, ParagraphElement> kept)
    {
        var carried = 0;
        var wraps = wrapCache.ToArray();
        wrapCache.Clear();
        foreach (var (key, lines) in wraps)
        {
            if (kept.TryGetValue(key.Paragraph, out var now))
            {
                wrapCache[(now, key.MaxWidth, key.Cut)] = lines;
                carried++;
            }
        }

        var tokens = longestTokenCache.ToArray();
        longestTokenCache.Clear();
        foreach (var (paragraph, width) in tokens)
        {
            if (kept.TryGetValue(paragraph, out var now))
            {
                longestTokenCache[now] = width;
            }
        }

        return carried;
    }

    /// <summary>
    /// Forgets every paragraph measured so far, for a layout that has let go of the pages they stand
    /// on (<c>Fragmenter.Pages</c>): what is measured is a function of the paragraph and the width
    /// alone, so one measured again comes out the same.
    /// </summary>
    public void Forget()
    {
        wrapCache.Clear();
        longestTokenCache.Clear();
    }

    // How many wraps are kept, for the tests that see Forget let them go.
    internal int WrapCount => wrapCache.Count;

    // A list paragraph's first line is as tall as its label needs: the label's ascent over the text's
    // descent, where that is more than the text's own box (LabelAscentPoints).
    IReadOnlyList<WrapLine> RaiseForLabel(ParagraphElement paragraph, IReadOnlyList<WrapLine> lines)
    {
        if (lines.Count == 0 || lines[0].Segments.Count == 0)
        {
            return lines;
        }

        // Against the text's ascent as the box has it, unsnapped: the probe's pitches are the label's
        // ascent over the text's fractional descent (Calibri's 6.45pt at 24pt, not the 6.6 its baseline
        // is drawn at).
        var textAscent = 0f;
        foreach (var segment in lines[0].Segments)
        {
            if (!segment.Blank)
            {
                textAscent = Math.Max(textAscent, Math.Max(UnsnappedAscentPoints(segment.Properties), segment.Ruby?.Reach ?? 0));
            }
        }

        var rise = LabelAscentPoints(paragraph) - textAscent;
        if (rise <= 0 || textAscent <= 0)
        {
            return lines;
        }

        var raised = new WrapLine[lines.Count];
        for (var index = 0; index < lines.Count; index++)
        {
            raised[index] = lines[index];
        }

        raised[0] = lines[0] with
        {
            Pitch = lines[0].Pitch + rise
        };
        return raised;
    }

    // The tallest ascent among a wrapped line's own runs; zero when it has none.
    float SegmentAscent(WrapLine line)
    {
        var ascent = 0f;
        foreach (var segment in line.Segments)
        {
            if (!segment.Blank)
            {
                ascent = Math.Max(ascent, AscentPoints(segment));
            }
        }

        return ascent;
    }

    /// <summary>
    /// How far a line's runs that w:position moves reach past the rest: a raised run's top above the
    /// tallest top where they stand, and a lowered run's foot below the deepest foot. The line takes both
    /// on AFTER its spacing rule, unscaled, and an exact line neither (PositionGrown). Word-probed
    /// (_probe_position, _position2 against _position3 with nothing moved, 2026-12-17, XPS-read, 12pt
    /// Calibri): a word raised 6, 12 or 24pt put its line's baseline exactly that much further under the
    /// line above, and lowered put the next line that much further down — at single, 1.5 and double
    /// spacing and at least 18 and 40pt alike, where growing the box the rule scales put the line under a
    /// raised double one 1.9pt too far down; an exact line kept its height, the word still drawn 24pt off.
    ///
    /// <para>Where every word of the line is moved, as a style's w:position moves them, nothing is left
    /// where they stood, and the line gives up what they left on the other side, down to its baseline.
    /// Word-probed (2026-12-24, PDF-read, 11pt Calibri, 10.3pt over the baseline and 3 under it): raised 2,
    /// 6 and 24pt the line took 13.4, 16.3 and 34.3pt, and lowered as much 13.4, 13.4 and 27.</para>
    /// </summary>
    (float Raised, float Lowered) PositionGrowth(IReadOnlyList<WrapSegment> segments)
    {
        var moved = false;
        foreach (var segment in segments)
        {
            if (!segment.Blank &&
                segment.Properties.BaselineShiftPoints != 0)
            {
                moved = true;
                break;
            }
        }

        if (!moved)
        {
            return (0, 0);
        }

        float top = 0, raisedTop = 0, foot = 0, loweredFoot = 0;
        foreach (var segment in segments)
        {
            if (segment.Blank ||
                resolveFont(segment.Properties.FontFamily, segment.Properties.Bold, segment.Properties.Italic) is not { } metrics)
            {
                continue;
            }

            var ascent = AscentPoints(segment.Properties);
            var below = RunPitch(metrics, segment.Properties) + ShadowReach(segment.Properties) - ascent;
            ascent = Math.Max(ascent, segment.Ruby?.Ascent ?? 0);
            top = Math.Max(top, ascent);
            raisedTop = Math.Max(raisedTop, ascent + (float) segment.Properties.BaselineShiftPoints);
            foot = Math.Max(foot, below);
            loweredFoot = Math.Max(loweredFoot, below - (float) segment.Properties.BaselineShiftPoints);
        }

        return (raisedTop - top, loweredFoot - foot);
    }

    // What w:position adds to the line above and below its baseline: nothing on an exact line, and an
    // at-least one, whose box is not the text's, gives nothing up.
    static (float Raised, float Lowered) PositionGrown(WrapLine line, ParagraphProperties props) =>
        props.LineSpacingRule switch
        {
            LineSpacingRule.Exactly => (0, 0),
            LineSpacingRule.AtLeast => (Math.Max(0, line.Raised), Math.Max(0, line.Lowered)),
            _ => (line.Raised, line.Lowered)
        };

    /// <summary>
    /// What the marks of <c>w:em</c> add to a line: a quarter of its natural height above for any over its
    /// text, and as much below for any under. Read off Word 16's XPS (2026-12-24, Arial and MS Mincho at 10.5
    /// to 48pt, the same in compatibility modes 12, 14 and 15):
    /// <list type="bullet">
    /// <item>24pt Arial, 27.6pt tall, is 34.5pt under a dot (6.9 more), as much over one, and 41.4 between
    /// the two; a line of mixed sizes, or with raised text, goes by the whole line's height.</item>
    /// <item>The box is what its spacing rule makes it, and the marks stand on top of that, where it has
    /// not the room for text and marks together: at least 30pt is 36.9 and not 34.5. Where it has, it stays
    /// as tall: at least 50pt, or 1.25 lines and more, where the baseline comes down for a dot (an
    /// at-least line, whose text stands at its foot, comes up for one under instead).</item>
    /// <item>On the document grid the same, against the whole grid lines the text takes: 10.5pt MS Mincho
    /// (13.8pt) in a grid line of 15.6pt is 19.0 with a dot, and in one of 18pt stays 18, its text no
    /// higher than the mark lets it.</item>
    /// <item>A multiple under one takes its share of the marks as of the text, and an exact line keeps its
    /// height.</item>
    /// <item>Marked spaces alone deepen the line, though they have no marks, and so does a marked paragraph
    /// mark: the last line's, and an empty paragraph's.</item>
    /// </list>
    /// Height and Ascent are what the box and its baseline move by; Room what the marks take of the box,
    /// whether it had it or not.
    /// </summary>
    static (float Height, float Ascent, float Room) EmphasisGrown(ParagraphElement paragraph, WrapLine line, bool last)
    {
        var props = paragraph.Properties;
        var (above, below) = line.Marked;
        if (last)
        {
            var (markAbove, markBelow) = EmphasisMarks.Sides(props.ParagraphMarkRunProperties?.EmphasisMark ?? EmphasisMark.None);
            above |= markAbove;
            below |= markBelow;
        }

        // A picture alone is on its mark's line, which it stands on whatever the mark's look
        if ((!above && !below) ||
            props.LineSpacingRule == LineSpacingRule.Exactly ||
            line is {Segments.Count: 0, Images.Count: > 0})
        {
            return default;
        }

        var (raised, lowered) = PositionGrown(line, props);
        var natural = line.Pitch + raised + lowered;
        var over = above ? natural / 4 : 0;
        var under = below ? natural / 4 : 0;
        var room = over + under;
        if (props is {LineSpacingRule: LineSpacingRule.Auto, LineSpacingMultiplier: < 1, GridLinePitchPoints: <= 0})
        {
            var share = (float) props.LineSpacingMultiplier;
            return (room * share, over * share, room * share);
        }

        var grid = OnGrid(props, line.Pitch);
        var height = (grid?.Height ?? (float) CanonicalTextMeasurer.LineHeightPoints(
                         line.Pitch, props.LineSpacingRule, props.LineSpacingMultiplier, props.LineSpacingPoints))
                     + raised
                     + lowered;
        if (height < natural + room - 0.01f)
        {
            return (room, over, room);
        }

        if (props.LineSpacingRule == LineSpacingRule.AtLeast)
        {
            return (0, -under, room);
        }

        var shift = grid?.AscentShift ?? 0;
        return (0, Math.Max(over, shift - under) - shift, room);
    }

    // Spaces and tabs set no line's height or baseline: Word sizes a line on what it shows. XPS-read on
    // _probe_blanks (2026-11-25, 12pt Times New Roman lines with 48pt blanks, in compatibility modes 12
    // and 15 alike), every line 13.8pt — as a 12pt line alone — with 48pt spaces between two words or
    // between runs, trailing at a wrap or at the paragraph's end, a 48pt tab in the middle or at the end,
    // with or without a dot leader; a paragraph of nothing but 48pt spaces or a 48pt tab took its 12pt
    // mark's line. A no-break space is not a blank: three of them at 48pt grew the line to 55.2pt, as did
    // an empty paragraph whose mark is 48pt. This is LibreOffice's IGNORE_TABS_AND_BLANKS_FOR_LINE_CALCULATION.
    // Wrap leaves spaces and tabs out of a line's pitch, and a segment of only spaces, or a leader, is
    // Blank and sets no ascent.
    static bool SetsNoHeight(Piece piece) =>
        piece.IsSpace || piece.IsTab;

    // How far a line may run past its measure and still fit: a three-hundredth of a layout pixel. An
    // autofit column is sized to its content plus the cell's chrome, which the cell takes back off, so
    // the text is wrapped a few millionths of a point short of the width read from it; compared exactly,
    // a cell's last word wrapped (table_cell_margin_per_cell and seven more). It must stay well under
    // what Word resolves: at 0.012pt eight of the bordered-run probe's lines fitted a measure Word wraps
    // them at, 0.017px short of it.
    const double fitTolerancePoints = 0.002;

    // A line's width as Word tests it against the measure: the linear pixels, NOT rounded onto the
    // pixel grid. Probed 2026-10-02 by stepping a right indent a pixel at a time: the narrowest
    // measure a sentence still fits is ceil(linear width) on all 54 logged thresholds; the pen-rounded
    // width matches none of the 31 whose fraction is under one half. What is sized FROM a line (an
    // autofit column, a frame) reads the same width off WrapLine.LinearWidth; Word's own columns run
    // 0.3px over it in compatibility mode 12 and 0.7px over in mode 15.
    static float LinearPoints(double pixels) =>
        (float) (pixels * 72.0 / CanonicalTextMeasurer.ReferenceDpi);

    // The two limits of the justified squeeze (BuildWrap.FitsSqueezed): how much of its width a space
    // gives up at most, and how large the squeeze per space may be against the stretch per space of
    // the line one word shorter. The tolerance is for a squeeze that lands on a limit exactly, as
    // Times New Roman's 5px space does, after the widths have been summed in floating point.
    const double squeezeLimit = 0.25;
    const double squeezeToStretch = 0.5;
    const double squeezeTolerancePixels = 1e-6;

    static bool HasTab(List<Piece> pieces)
    {
        foreach (var piece in pieces)
        {
            if (piece.IsTab)
            {
                return true;
            }
        }

        return false;
    }

    // More characters than a line of any paper holds, so that an overlong word is not shaped to its end for
    // each of its lines.
    const int maxLineGlyphs = 1024;

    /// <summary>
    /// A word wider than the line breaks where it overflows, as Word breaks it (business-plans/13's
    /// "Marketing/Advertising" in a 90pt cell sets as "Marketing/Advertis" and "ing"). A piece wider than
    /// <paramref name="widthPoints"/> is cut into the longest prefixes that fit, each after the first
    /// marked as a break opportunity. A piece no wider than the line is left alone, as is one that is
    /// not text. A word whose characters are in several fonts is several pieces, filled into the lines as
    /// one.
    /// </summary>
    List<Piece> SplitOverlong(List<Piece> pieces, float widthPoints)
    {
        // The wrap's own fit test, tolerance and all: a column autofit sized to its longest word holds
        // that word only within the tolerance, and must not see it split.
        bool Fits(double pixels) => LinearPoints(pixels) <= widthPoints + fitTolerancePoints;

        // The word that starts at a piece: where it ends, and whether it is wider than the line.
        (int End, bool Overlong) Word(int start)
        {
            var piece = pieces[start];
            var pixels = piece.Pixels + piece.FitPixels;
            var end = start + 1;
            while (end < pieces.Count &&
                   pieces[end].Continues)
            {
                pixels += pieces[end].Pixels + pieces[end].FitPixels;
                end++;
            }

            var overlong = piece is
                           {
                               IsSpace: false,
                               Image: null,
                               IsTab: false,
                               IsInset: false
                           } &&
                           (piece.Text.Length > 1 || end > start + 1) &&
                           !Fits(pixels);
            return (end, overlong);
        }

        bool AnyOverlong()
        {
            var start = 0;
            while (start < pieces.Count)
            {
                var (end, overlong) = Word(start);
                if (overlong)
                {
                    return true;
                }

                start = end;
            }

            return false;
        }

        if (widthPoints <= 0 || !AnyOverlong())
        {
            return pieces;
        }

        var result = new List<Piece>(pieces.Count + 4);
        var wordEnd = 0;
        var splits = false;
        // What the pieces of the word before this one have taken of the line it ends on, and whether
        // the next of it starts a line.
        var used = 0.0;
        var breaks = false;
        for (var index = 0; index < pieces.Count; index++)
        {
            var piece = pieces[index];
            var properties = piece.Properties;
            if (index == wordEnd)
            {
                (wordEnd, splits) = Word(index);
                used = 0;
                breaks = false;
            }

            if (!splits ||
                piece.IsInset ||
                resolveFont(properties.FontFamily, properties.Bold, properties.Italic) is not { } metrics)
            {
                result.Add(piece);
                used += piece.Pixels;
                continue;
            }

            var size = VerticalRunPosition.RenderSizePoints(properties);
            var scale = WidthScale(properties);
            var tracking = properties.CharacterSpacingPoints;
            var features = GlyphFeatures.Of(properties);

            double Width(long units, int length) =>
                CanonicalTextMeasurer.PixelsFromUnits(metrics, units, size, scale) +
                (tracking != 0 ? CanonicalTextMeasurer.PixelsFromPoints((float) (tracking * length)) : 0);

            var text = piece.Text;

            // Letters tracked closer than they are wide draw the pen back, and a text too wide for the
            // line can come to fit it again further on.
            var drawsBack = tracking < 0 && DrawsBack();
            var start = 0;
            while (start < text.Length)
            {
                var (take, pixels) = Fill(start, used);
                if (used > 0 &&
                    !Fits(used + pixels))
                {
                    // Not even its first character goes beside the pieces of the word before it.
                    breaks = true;
                    used = 0;
                    continue;
                }

                var first = start == 0;
                if (take == text.Length)
                {
                    pixels = piece.Pixels;
                }

                result.Add(piece with
                {
                    Text = text.Substring(start, take),
                    Pixels = pixels,
                    BreaksBefore = breaks || (first && piece.BreaksBefore),
                    FootnoteReferenceId = first ? piece.FootnoteReferenceId : null,
                    EndnoteReferenceId = first ? piece.EndnoteReferenceId : null
                });
                start += take;
                breaks = start < text.Length;
                used = breaks ? 0 : used + pixels;
            }

            // The longest stretch of the text from here that fits, and how wide it is. It divides no
            // character as the reader sees it (a surrogate pair, a letter from its accent, an emoji of
            // several), and holds at least the first, so the line always advances. Its width is added up
            // character by character: measured afresh for each length that might fit, from the whole text
            // down, one word of 16,000 characters took 24 seconds. Word cuts through a ligature as it does
            // between letters, and each line has those its own letters make: until the last of a ligature's
            // letters is in, the others are as wide as they are apart.
            (int Length, double Pixels) Fill(int from, double taken)
            {
                long units = 0;
                long clustered = 0;
                var cluster = 0;
                // Of as much of the text as a line could hold
                var glyphs = metrics.Substitute(text.Substring(from, Math.Min(text.Length - from, maxLineGlyphs)), features);
                var end = from;
                var length = 0;
                double pixels = 0;
                while (end < text.Length)
                {
                    var element = Element(end);
                    units += CanonicalTextMeasurer.AdvanceUnits(metrics, element);
                    end += element.Length;
                    while (cluster < glyphs?.Count &&
                           glyphs[cluster].End <= end - from)
                    {
                        clustered += metrics.GlyphAdvanceUnits(glyphs[cluster].Glyph);
                        units = clustered;
                        cluster++;
                    }

                    var width = Width(units, end - from);
                    if (length == 0 ||
                        Fits(taken + width))
                    {
                        length = end - from;
                        pixels = width;
                    }
                    else if (!drawsBack)
                    {
                        break;
                    }
                }

                return (length, pixels);
            }

            CharSpan Element(int at) =>
                text.AsSpan(at, StringInfo.GetNextTextElementLength(text.AsSpan(at)));

            bool DrawsBack()
            {
                var at = 0;
                while (at < text.Length)
                {
                    var element = Element(at);
                    if (Width(CanonicalTextMeasurer.AdvanceUnits(metrics, element), element.Length) < 0)
                    {
                        return true;
                    }

                    at += element.Length;
                }

                return false;
            }
        }

        return result;
    }

    // buildItems false skips BuildLineItems and leaves every line's segments and images empty. A line's
    // WIDTH is the pen pixels quantized in CommitLine, so the widths a caller reads are identical either way.
    // With a walk only one line is set, from its place and in its room (NextLine), and the paragraph's words
    // come from there.
    IReadOnlyList<WrapLine> BuildWrap(ParagraphElement paragraph, float maxWidth, bool buildItems, bool splitOverlong = true, DropCapCut cut = default, LineWalk? walk = null)
    {
        var wrapWidth = maxWidth - (float) paragraph.Properties.LeftIndentPoints - (float) paragraph.Properties.RightIndentPoints;

        var firstLineWidth = FirstLineWidth(paragraph, wrapWidth);

        // Not for the autofit minimum: Word sizes a column to its longest word whole, never to a piece of it.
        var pieces = walk?.Window ?? (splitOverlong ? WholeWords(paragraph, maxWidth, cut) : BreakBesideDrawings(Flatten(paragraph)));

        var lines = new List<WrapLine>();

        // The lines beside a drop cap are its inset narrower (DropCapCut); the Fragmenter moves them in.
        float LineWrapWidth()
        {
            if (walk?.Room.Beside is { } beside)
            {
                return beside.Width;
            }

            var number = lines.Count + (walk?.Room.Row ?? 0);
            var width = number == 0 ? firstLineWidth : wrapWidth;
            if (cut.Cuts(number))
            {
                return width - cut.Inset;
            }

            return width;
        }

        // Where the line's text starts, right of the LeftIndent
        float LineTextStart()
        {
            if (walk == null)
            {
                return lines.Count == 0 ? FirstLineTextStart(paragraph) : 0;
            }

            return walk.Room.Beside?.TextStart ?? (walk.Room.Row == 0 ? FirstLineTextStart(paragraph) : 0);
        }

        // Where a float cuts the line short its tabs find their stops as at the end of the measure: Word 16
        // (its XPS, 2026-12-25) ended the text after a tab to a right stop at 468pt, a centre one at 350 and a
        // decimal one at 400 alike at 150, the edge of a picture that stood there. In modes 12 and 14, where
        // no stop is held to the measure, each stood where it is, out past the picture or over it.
        var lineEnd = walk?.Room.Beside?.End;
        var tabWidth = lineEnd ?? maxWidth;
        var tabRightIndent = lineEnd == null ? paragraph.Properties.RightIndentPoints : 0;

        // The pen at the end of these pieces set as the current line, as the measure is charged for it. A
        // tab counts nought in its Pixels: where it goes depends on where it stands, so only laying the
        // line out (BuildLineItems) says how far it moves the pen. Without this a line with a tab was
        // fitted as if the tab took no room, and ran past the measure by the tab's advance (a justified
        // "2.1⇥clause text …" in three columns, hanging 705, stood its first lines 25pt into the gap).
        // Only a tab to a left or default stop is charged: text set against a right, centre or decimal
        // stop does not wrap the line in Word, which lets it run past the measure. Word-probed over COM
        // (Word 16, modes 14 and 15, 2026-12-06, Arial 12 on a 468pt measure): "Title⇥WXYZ" to a right stop
        // at 520pt, and "Title⇥" then text to a centre or a decimal stop at 460pt that runs past the margin,
        // all stay on one line (table_of_contents/03's page numbers, aligned at a stop outside their cell,
        // are the same rule). A left tab after them charges everything again (BuildLineItems). ReachPixels is
        // how far past the measure the line may run (BuildLineItems), which the fit takes off what it charges.
        (double FitPixels, bool EndsAligned, double ReachPixels) TabbedPixels(List<Piece> sequence)
        {
            var (_, _, fitPixels, endsAligned, reachPixels) = BuildLineItems(
                sequence,
                0,
                paragraph.Properties.TabStops,
                paragraph.Properties.DefaultTabStopPoints,
                paragraph.Properties.LeftIndentPoints,
                tabRightIndent,
                tabWidth,
                LineTextStart(),
                clampsTabStops,
                measureOnly: true);
            return (fitPixels, endsAligned, reachPixels);
        }

        // Whether a line charged these pixels, allowed to run this far past the measure, fits it.
        bool FitsLine(double chargedPixels, double reachPixels) =>
            LinearPoints(chargedPixels - reachPixels) <= LineWrapWidth() + fitTolerancePoints;

        // A word that holds a tab, broken where the line it is set on overflows, when it cannot go on to a
        // fresh line: at a line's start, or after a tab to a stop that lets the line reach the margin
        // (TabStopResolver.ReachesMargin). The text after the word's tab is cut after the last character
        // that fits, and what follows the cut opens the next line. Null where the word fits. Word-probed by rendering (Word 16, modes 14 and 15, 2026-12-16, read off
        // its XPS): "NameName…" (eight, 256pt) then a tab and 300pt of "M", Arial 12 on a 468pt measure. A
        // left stop at 440pt sent the tab to the next line with two "M"s, and the rest to the line after,
        // although they would have fitted a line of their own; a left stop at the margin, or past it under a
        // 36pt right indent, took the tab to a line of its own. A right stop at 432pt under the indent kept
        // the tab and broke 300pt of "M" at the margin, 21 on the line. A word longer than the measure has
        // already been cut into pieces as long as the measure (SplitOverlong), and is broken from those.
        List<Piece>? BreakTabbedWord(List<Piece> before, List<Piece> word)
        {
            var lastTab = word.FindLastIndex(_ => _.IsTab);
            if (lastTab < 0 ||
                lastTab == word.Count - 1)
            {
                return null;
            }

            List<Piece> sequence =
            [
                .. before,
                .. word.GetRange(0, lastTab + 1)
            ];
            var (used, _, reachPixels) = TabbedPixels(sequence);
            foreach (var piece in sequence)
            {
                used += piece.FitPixels;
            }

            for (var offset = lastTab + 1; offset < word.Count; offset++)
            {
                var piece = word[offset];
                var next = used + piece.Pixels + piece.FitPixels;
                if (FitsLine(next, reachPixels))
                {
                    used = next;
                    continue;
                }

                // Only text was probed: a picture or a border's reserve that overflows leaves the word whole.
                if (piece is not {IsTab: false, IsInset: false, Image: null})
                {
                    return null;
                }

                var take = 0;
                if (piece.Text.Length > 1)
                {
                    take = piece.Text.Length - 1;
                    while (take > 0 &&
                           !FitsLine(used + TextPixels(piece.Properties, piece.Text[..take]), reachPixels))
                    {
                        take--;
                    }

                    if (take > 0 &&
                        char.IsHighSurrogate(piece.Text[take - 1]))
                    {
                        take--;
                    }
                }

                var broken = word.GetRange(0, offset);
                if (take == 0)
                {
                    broken.Add(piece with
                    {
                        BreaksBefore = true
                    });
                }
                else
                {
                    var head = piece.Text[..take];
                    var tail = piece.Text[take..];
                    broken.Add(piece with
                    {
                        Text = head,
                        Pixels = TextPixels(piece.Properties, head)
                    });
                    broken.Add(piece with
                    {
                        Text = tail,
                        Pixels = TextPixels(piece.Properties, tail),
                        BreaksBefore = true,
                        FootnoteReferenceId = null,
                        EndnoteReferenceId = null
                    });
                }

                broken.AddRange(word.GetRange(offset + 1, word.Count - offset - 1));
                return broken;
            }

            return null;
        }

        // The line, gap and word laid out together for TabbedPixels, in one list kept for the paragraph
        var tabbedSequence = new List<Piece>();

        // The pen (linePixels, gapPixels) is where things are drawn; the fit totals beside it are what a
        // line is charged over and above that when it is tested against the measure (Piece.FitPixels).
        double linePixels = 0, gapPixels = 0;
        double lineFit = 0, gapFit = 0;
        float linePitch = 0, gapPitch = 0;
        var lineHasWord = false;
        var linePieces = new List<Piece>();
        var gapPieces = new List<Piece>();

        // What the squeeze test below needs to know about the line so far: how many spaces it holds,
        // how wide they are, whether a tab sits on it (a tab's advance is not known until the line is
        // built, so such a line is never squeezed), and whether its last word was taken squeezed.
        var squeezes = squeezeJustifiedLines &&
                       paragraph.Properties.Alignment == TextAlignment.Justify;
        double lineSpacePixels = 0;
        var lineSpaces = 0;
        var lineHasTab = false;
        var lineSqueezed = false;

        // Whether the line's last tab went to a right, centre or decimal stop. Text after it moves that
        // tab's destination as it grows, so the line is laid out again for each word; after a tab to a left
        // or default stop the pen is fixed, and each word only adds its pixels to it.
        var lineEndsAligned = false;

        // How far past the measure the line may run (TabbedPixels).
        double lineReach = 0;

        // Whether the word about to open a line comes to it by a wrap, its gap left behind on the line before
        // (OpenLine). A word with a tab that wraps is taken again as the first of the new line, where it may
        // have to be broken (BreakTabbedWord).
        var reopening = false;

        void StartLine(double wordPixels, double wordFit, float wordPitch, List<Piece> wordPieces)
        {
            linePixels = wordPixels;
            lineFit = wordFit;
            linePitch = wordPitch;
            linePieces.Clear();
            linePieces.AddRange(wordPieces);
            lineSpacePixels = 0;
            lineSpaces = 0;
            lineHasTab = HasTab(wordPieces);
            lineEndsAligned = false;
            lineReach = 0;
            lineSqueezed = false;
            if (lineHasTab)
            {
                (linePixels, lineEndsAligned, lineReach) = TabbedPixels(linePieces);
            }
        }

        void ClearGap()
        {
            gapPixels = 0;
            gapFit = 0;
            gapPitch = 0;
            gapPieces.Clear();
        }

        // The spaces waiting in the gap: how many, and how wide. A bordered run's opening reserve can
        // wait there too (see the loop), and is not one, and nor is a gap beside an ideograph.
        (int Count, double Pixels) GapSpaces()
        {
            var count = 0;
            var pixels = 0.0;
            foreach (var piece in gapPieces)
            {
                if (IsSpaces(piece))
                {
                    count += piece.Text.Length;
                    pixels += piece.Pixels;
                }
            }

            return (count, pixels);
        }

        // Opens a line with a word. At a wrap what waited in the gap ahead of it is left behind on the
        // line before, except a bordered run's opening reserve, which belongs to the word: the reserve
        // alone comes along (Word leaves the run's leading space hanging at the end of the line above
        // and opens the next with the box). Where nothing was wrapped — the paragraph's own start, or
        // after a break — the spaces stay and push the word along, as Word sets them (_probe_lead,
        // 2026-11-28: four spaces at 24pt Aptos stand the text 40px in at a paragraph's start and
        // after a w:br alike, and eight move a centred line 40px), and as Excel prints a cell's:
        // modern-basic-purple-timesheet-invoice's " INVOICE" stands a space in from its cell's edge.
        void OpenLine(double wordPixels, double wordFit, float wordPitch, List<Piece> wordPieces, bool wrapped)
        {
            var opening = new List<Piece>();
            var pixels = 0.0;
            var fit = 0.0;
            var pitch = wordPitch;
            foreach (var piece in gapPieces)
            {
                if (wrapped &&
                    !piece.IsInset)
                {
                    continue;
                }

                opening.Add(piece);
                pixels += piece.Pixels;
                fit += piece.FitPixels;
                if (!SetsNoHeight(piece))
                {
                    pitch = Math.Max(pitch, piece.Pitch);
                }
            }

            opening.AddRange(wordPieces);
            StartLine(pixels + wordPixels, fit + wordFit, pitch, opening);
            foreach (var piece in opening)
            {
                if (IsSpaces(piece))
                {
                    lineSpaces += piece.Text.Length;
                    lineSpacePixels += piece.Pixels;
                }
            }
        }

        // A justified line in compatibility mode 15 takes one more word than fits, its spaces narrowed
        // to make room, when both hold (_probe_just15, _probe_just15b, 2026-10-11: 30 sentences in
        // Calibri, Times New Roman and Arial at 10 to 48pt, set once per pixel of measure, and in mode 12):
        //  - the squeeze is at most a QUARTER of each space: accepted at 0.250, refused at 0.251 (Times
        //    New Roman's 5.000px space takes exactly 1.250px).
        //  - the squeeze per space is at most HALF the stretch per space the line would need without
        //    that word: fifteen thresholds bracket the factor between 0.497 and 0.503. Per space, not a
        //    ratio of totals (as totals the same cases accept 0.634 and refuse 0.587).
        // A line with no space left once the word is taken off has nothing to stretch, and only the
        // quarter applies (accepted at 0.229, refused at 0.451). The paragraph's last line is squeezed by
        // the same test although it is not justified. In mode 12 all 16 thresholds sit at ceil(linear
        // width), as left-aligned text does in either mode.
        bool FitsSqueezed(double candidatePixels, List<Piece> wordPieces)
        {
            if (lineHasTab || HasTab(wordPieces))
            {
                return false;
            }

            var (gapSpaces, gapSpacePixels) = GapSpaces();
            var spaces = lineSpaces + gapSpaces;
            if (spaces == 0)
            {
                return false;
            }

            var measurePixels = CanonicalTextMeasurer.PixelsFromPoints(LineWrapWidth());
            var over = candidatePixels - measurePixels;
            if (over > squeezeLimit * (lineSpacePixels + gapSpacePixels) + squeezeTolerancePixels)
            {
                return false;
            }

            if (lineSpaces == 0)
            {
                return true;
            }

            var stretch = (measurePixels - linePixels - lineFit) / lineSpaces;
            return over / spaces <= squeezeToStretch * stretch + squeezeTolerancePixels;
        }

        // A line that wrapped naturally (the next word did not fit) is justified when the paragraph is;
        // a line ended by a break or the paragraph's last line is not (Word leaves those at their natural
        // spacing). Justify distributes the leftover width evenly across the inter-word gaps. A squeezed
        // line gives its overrun back the same way whether it is justified or not, and ends at the measure.
        void CommitLine(bool justify)
        {
            // A line of tabs alone has no pitch of its own (SetsNoHeight) and is its mark's line, as an
            // empty paragraph is. A picture's line keeps its pitch of nought: its height is worked out
            // from the mark where it is measured (LayoutLines).
            if (linePitch == 0 &&
                !linePieces.Any(_ => _.Image != null))
            {
                linePitch = MarkPitch(paragraph);
            }

            var measurePixels = CanonicalTextMeasurer.PixelsFromPoints(LineWrapWidth());
            var endPixels = lineSqueezed ? Math.Min(linePixels, measurePixels) : linePixels;

            // What a box sized to this line has to be for the line to fit it again: the pen and what the
            // line is charged beyond it.
            var linearWidth = lineSqueezed ? LinearPoints(endPixels) : LinearPoints(linePixels + lineFit);
            if (!buildItems)
            {
                lines.Add(new((float) CanonicalTextMeasurer.PixelsToPoints(endPixels), linearWidth, linePitch, [], []));
                return;
            }

            var extraGapPixels = 0.0;
            var extraLetterPixels = 0.0;
            if (lineSqueezed || (justify &&
                                 paragraph.Properties.Alignment == TextAlignment.Justify))
            {
                (extraGapPixels, extraLetterPixels) = Spread(linePieces, measurePixels - linePixels, lineSqueezed);
            }

            var (segments, images, _, _, _) = BuildLineItems(
                linePieces,
                extraGapPixels,
                paragraph.Properties.TabStops,
                paragraph.Properties.DefaultTabStopPoints,
                paragraph.Properties.LeftIndentPoints,
                tabRightIndent,
                tabWidth,
                LineTextStart(),
                clampsTabStops,
                extraLetterPixels: extraLetterPixels);

            // The notes this line cites, in order — the fragmenter opens their page-bottom area when the
            // line lands. Null for the ordinary line, so nothing allocates.
            List<string>? footnoteIds = null;
            List<string>? endnoteIds = null;
            var marked = (Above: false, Below: false);
            foreach (var piece in linePieces)
            {
                if (piece.Image == null)
                {
                    var (above, below) = EmphasisMarks.Sides(piece.Properties.EmphasisMark);
                    marked = (marked.Above | above, marked.Below | below);
                }

                if (piece.FootnoteReferenceId is { } footnoteId)
                {
                    (footnoteIds ??= []).Add(footnoteId);
                }

                if (piece.EndnoteReferenceId is { } endnoteId)
                {
                    (endnoteIds ??= []).Add(endnoteId);
                }
            }

            var width = (float) CanonicalTextMeasurer.PixelsToPoints(endPixels);
            // Word's drawing grid is Word's: PowerPoint draws a line at its linear advances, and its
            // bold simulation thickens strokes without widening a glyph. Probed in PowerPoint 16
            // (2026-11-22): 25 glyphs of Franklin Gothic Book, which has no bold face, at 40pt and
            // 12pt are 4px and 1px wider bold than regular, where the 0.6pt a glyph Word adds would
            // make them 20px wider; drawn at Word's pixels the regular 40pt line was 4px wide too.
            if (drawsAtWordPixels &&
                extraGapPixels == 0 &&
                images.Count == 0 &&
                !HasTab(linePieces))
            {
                width += DrawAtWordPixels(segments, CanonicalTextMeasurer.PixelsToPoints(measurePixels - endPixels - lineFit));
            }

            var (raised, lowered) = PositionGrowth(segments);
            lines.Add(new(width, linearWidth, RubyPitch(linePitch, segments), segments, images, footnoteIds, endnoteIds, raised, lowered, marked));
        }

        // Automatic hyphenation (w:autoHyphenation, ParagraphProperties.AutoHyphenation): a word that
        // does not fit is broken at the latest of its hyphenation points (Hyphenator) whose head, with
        // its hyphen, still fits — but only where wrapping it whole would leave more than the
        // hyphenation zone empty at the line's end, only while fewer than the consecutive-hyphen limit
        // of lines above it already end in one, and never in a word of capitals when the document says
        // not to. One run's word only: a word whose letters straddle runs is left whole.
        var hyphenation = paragraph.Properties.AutoHyphenation;
        var hyphenatedLines = walk?.From.HyphenatedLines ?? 0;

        (Piece Head, Piece Tail)? Hyphenate(List<Piece> word, double usedPixels)
        {
            if (hyphenation is not { } ||
                word is not [{IsSpace: false, IsInset: false, IsTab: false, Image: null} piece] ||
                (hyphenation.ConsecutiveHyphenLimit > 0 && hyphenatedLines >= hyphenation.ConsecutiveHyphenLimit) ||
                (hyphenation.DoNotHyphenateCaps && piece.Text.Any(char.IsLetter) && piece.Text.All(_ => !char.IsLower(_))))
            {
                return null;
            }

            var room = LineWrapWidth() - LinearPoints(usedPixels);
            if (room < hyphenation.HyphenationZonePoints)
            {
                return null;
            }

            // Trailing punctuation stays with the word's tail and takes no part in finding its points.
            var letters = piece.Text.TrimEnd('.', ',', ';', ':', '!', '?', ')', '"', '\'', '”', '’');
            var points = Hyphenator.Points(letters);
            for (var index = points.Count - 1; index >= 0; index--)
            {
                var headText = piece.Text[..points[index]] + "-";
                var headPixels = TextPixels(piece.Properties, headText);
                if (LinearPoints(usedPixels + headPixels) > LineWrapWidth() + fitTolerancePoints)
                {
                    continue;
                }

                var tailText = piece.Text[points[index]..];
                return (
                    piece with
                    {
                        Text = headText,
                        Pixels = headPixels,
                        FitPixels = 0,
                        EndnoteReferenceId = null
                    },
                    piece with
                    {
                        Text = tailText,
                        Pixels = TextPixels(piece.Properties, tailText),
                        FitPixels = 0,
                        BreaksBefore = true,
                        FootnoteReferenceId = null
                    });
            }

            return null;
        }

        if (walk != null)
        {
            gapPieces.AddRange(walk.From.Gap);
            reopening = walk.From.Reopening;
        }

        var index = 0;
        while (index < pieces.Count)
        {
            if (pieces[index].IsBreak)
            {
                // A soft line break: whatever has accumulated becomes a line, then a fresh line starts. A
                // break with no preceding word emits a blank line at the break's pitch.
                if (!lineHasWord)
                {
                    linePitch = pieces[index].Pitch;
                }

                CommitLine(justify: false);
                index++;
                if (walk != null)
                {
                    walk.Finish(index, reopening: false, afterBreak: true, [], hyphenatedLines);
                    return lines;
                }

                StartLine(0, 0, 0, []);
                lineHasWord = false;
                ClearGap();
                continue;
            }

            // A space waits in the gap. So does a bordered run's opening reserve when the run's own
            // text begins with a space (" boxed "): it belongs to the word after that space, and must
            // not be left on a line the word does not fit.
            if (pieces[index].IsSpace ||
                (pieces[index] is
                 {
                     IsInset: true,
                     Closes: false
                 } &&
                 index + 1 < pieces.Count &&
                 pieces[index + 1].IsSpace))
            {
                gapPixels += pieces[index].Pixels;
                gapFit += pieces[index].FitPixels;
                if (!SetsNoHeight(pieces[index]))
                {
                    gapPitch = Math.Max(gapPitch, pieces[index].Pitch);
                }

                gapPieces.Add(pieces[index]);
                index++;
                continue;
            }

            // Gather the whole word — every adjacent non-space piece, even across a run boundary (but not
            // across a forced break). A piece marked BreaksBefore ends the gather: it is the text after a
            // hyphen, which Word may move to the next line. So does a tab: Word breaks a line before a tab
            // whose text does not fit, even inside a word, and the tab goes on with that text as one word.
            // Word-probed over COM (Word 16, modes 14 and 15, 2026-12-15, Arial 12 on a 468pt measure):
            // "NameName…" (eight, 249.6pt) then a tab and 300pt of "M" sends the tab to the next line, from
            // where the text stands at a left stop at 300pt or the 36pt default; with 100 or 160pt of "M",
            // which fits after the stop, the tab stays. The first piece is always taken, so a word that
            // begins at a break opportunity still advances. A line breaks on either side of a phonetic guide
            // too (BreaksAtRuby).
            double wordPixels = 0;
            double wordFit = 0;
            float wordPitch = 0;
            var wordPieces = new List<Piece>();
            while (index < pieces.Count &&
                   !pieces[index].IsSpace &&
                   !pieces[index].IsBreak &&
                   (wordPieces.Count == 0 ||
                    !(pieces[index].BreaksBefore || pieces[index].IsTab || BreaksAtRuby(pieces[index - 1], pieces[index]))))
            {
                wordPixels += pieces[index].Pixels;
                wordFit += pieces[index].FitPixels;
                if (!SetsNoHeight(pieces[index]))
                {
                    wordPitch = Math.Max(wordPitch, pieces[index].Pitch);
                }

                wordPieces.Add(pieces[index]);
                index++;
            }

            // A bordered run's closing reserve that its own trailing spaces part from the word: the
            // word has already been charged for it (below), so it follows the word onto the line
            // unasked, the spaces between them with it.
            var closesAfterSpaces = lineHasWord &&
                                    gapPieces.Count > 0 &&
                                    wordPieces is [{IsInset: true, Closes: true}];

            // The closing reserve this word has to fit WITH, when spaces stand between the two. Word
            // charges a bordered run both its sides before the run's trailing space is counted.
            var closingReserve = 0.0;
            var ahead = index;
            while (ahead < pieces.Count &&
                   pieces[ahead].IsSpace)
            {
                ahead++;
            }

            if (ahead > index &&
                ahead < pieces.Count &&
                pieces[ahead] is
                {
                    IsInset: true,
                    Closes: true
                } closing)
            {
                closingReserve = closing.Pixels + closing.FitPixels;
                ahead++;
                while (ahead < pieces.Count &&
                       pieces[ahead].IsSpace)
                {
                    ahead++;
                }
            }

            // And the next bordered run's, when that run begins with a space. The space will hang at
            // the end of this line whether or not the run's word follows it here, and Word charges the
            // line both sides of the piece of the box the space stands in: of the probe's two-run
            // lines, the FIRST run stays up only from the measure that also holds the second run's
            // reserve (triple at 2.25pt: from 412px, where it alone needs 371).
            if (ahead > index &&
                ahead + 1 < pieces.Count &&
                pieces[ahead] is
                {
                    IsInset: true,
                    Closes: false
                } opening &&
                pieces[ahead + 1].IsSpace)
            {
                closingReserve += 2 * (opening.Pixels + opening.FitPixels);
            }

            // What a word is set by reaches past it, to the piece after the next
            if (walk?.RunsShort(ahead + 1) == true)
            {
                return lines;
            }

            var wordStart = index - wordPieces.Count;
            if (!lineHasWord &&
                walk?.Room.MayRefuse == true)
            {
                OpenLine(wordPixels, wordFit, wordPitch, wordPieces, wrapped: reopening);
                if (!FitsLine(linePixels + lineFit + closingReserve, lineReach))
                {
                    walk.Refuse();
                    return lines;
                }

                reopening = false;
                lineHasWord = true;
            }
            else if (!lineHasWord)
            {
                // A word with a tab that overflows the line it opens has nowhere further to go, and is broken.
                if (HasTab(wordPieces) &&
                    BreakTabbedWord(reopening ? gapPieces.FindAll(_ => _.IsInset) : gapPieces, wordPieces) is { } broken)
                {
                    pieces.RemoveRange(wordStart, wordPieces.Count);
                    pieces.InsertRange(wordStart, broken);
                    walk?.Replaced(wordStart, wordPieces.Count, broken.Count);
                    index = wordStart;
                    continue;
                }

                OpenLine(wordPixels, wordFit, wordPitch, wordPieces, wrapped: reopening);
                reopening = false;
                lineHasWord = true;
            }
            else
            {
                // linePixels is already the line's charged pen (StartLine, below), so a word with no tab of
                // its own after a left or default tab only adds to it.
                var penPixels = linePixels + gapPixels + wordPixels;
                var endsAligned = lineEndsAligned;
                var reachPixels = lineReach;
                if (HasTab(wordPieces) ||
                    lineEndsAligned)
                {
                    tabbedSequence.Clear();
                    tabbedSequence.AddRange(linePieces);
                    tabbedSequence.AddRange(gapPieces);
                    tabbedSequence.AddRange(wordPieces);
                    (penPixels, endsAligned, reachPixels) = TabbedPixels(tabbedSequence);
                }

                var candidatePixels = penPixels + lineFit + gapFit + wordFit + closingReserve;
                var fits = closesAfterSpaces || FitsLine(candidatePixels, reachPixels);
                var squeezed = !fits &&
                               squeezes &&
                               FitsSqueezed(candidatePixels, wordPieces);
                if (fits || squeezed)
                {
                    var (gapSpaces, gapSpacePixels) = GapSpaces();
                    linePixels = penPixels;
                    lineFit += gapFit + wordFit;
                    linePitch = Math.Max(linePitch, Math.Max(gapPitch, wordPitch));
                    linePieces.AddRange(gapPieces);
                    linePieces.AddRange(wordPieces);
                    lineSpacePixels += gapSpacePixels;
                    lineSpaces += gapSpaces;
                    lineHasTab |= HasTab(wordPieces);
                    lineEndsAligned = endsAligned;
                    lineReach = reachPixels;
                    lineSqueezed |= squeezed;
                }
                else if (reachPixels > lineReach &&
                         HasTab(wordPieces) &&
                         BreakTabbedWord([.. linePieces, .. gapPieces], wordPieces) is { } broken)
                {
                    // The word's tab went to a stop that lets the line reach the margin, and the tab stays
                    // on the line: what follows it is broken at the margin.
                    pieces.RemoveRange(wordStart, wordPieces.Count);
                    pieces.InsertRange(wordStart, broken);
                    walk?.Replaced(wordStart, wordPieces.Count, broken.Count);
                    index = wordStart;
                    continue;
                }
                else if (Hyphenate(wordPieces, linePixels + lineFit + gapPixels + gapFit) is var (head, tail))
                {
                    // The word breaks at a hyphen: its head ends this line and its tail starts the
                    // next. Put the two back in the word's place and take them from there, the gap
                    // before the word still waiting.
                    var start = index - 1;
                    pieces[start] = head;
                    pieces.Insert(start + 1, tail);
                    walk?.Replaced(start, 1, 2);
                    index = start;
                    hyphenatedLines++;
                    continue;
                }
                else
                {
                    hyphenatedLines = 0;
                    CommitLine(justify: true);
                    if (walk != null)
                    {
                        walk.Finish(wordStart, reopening: true, afterBreak: false, gapPieces.FindAll(_ => _.IsInset), hyphenatedLines);
                        return lines;
                    }

                    if (HasTab(wordPieces))
                    {
                        // Taken again as the first word of the new line, where it may not fit either.
                        StartLine(0, 0, 0, []);
                        lineHasWord = false;
                        reopening = true;
                        index = wordStart;
                        continue;
                    }

                    OpenLine(wordPixels, wordFit, wordPitch, wordPieces, wrapped: true);
                }
            }

            ClearGap();
        }

        if (walk?.RunsShort(pieces.Count) == true)
        {
            return lines;
        }

        walk?.Finish(pieces.Count, reopening: false, afterBreak: false, [], hyphenatedLines);
        if (lineHasWord)
        {
            CommitLine(justify: false);
        }
        else if (walk?.From.AfterBreak ?? (pieces.Count > 0 && pieces[^1].IsBreak))
        {
            // A paragraph ENDING in an explicit line break still carries its paragraph mark on the
            // line after it: a cell of seven <w:br/> runs is EIGHT line boxes in Word's render
            // (nonstandard_main_part_name's "Notes:" cell).
            lines.Add(new(0, 0, MarkPitch(paragraph), [], []));
        }

        if (lines.Count == 0 &&
            walk?.From.Started != true)
        {
            // An empty paragraph still occupies one line at its mark's pitch, with no runs to paint.
            lines.Add(new(0, 0, MarkPitch(paragraph), [], []));
        }

        return lines;
    }

    // Only the FIRST line is re-sized by paragraph indents: w:firstLine narrows it and w:hanging widens
    // it. A LIST paragraph's first line is narrowed by its marker instead (its hanging indent only
    // positions the marker). The Fragmenter shifts the first line's X by the same amount.
    float FirstLineWidth(ParagraphElement paragraph, float wrapWidth)
    {
        var properties = paragraph.Properties;
        if (properties.Numbering is {TakesRoom: true})
        {
            return wrapWidth - MarkerTextShift(paragraph);
        }

        return wrapWidth
               - (float) properties.FirstLineIndentPoints
               + (float) properties.HangingIndentPoints;
    }

    // A paragraph's pieces, with every word too long for its measure cut to it
    List<Piece> WholeWords(ParagraphElement paragraph, float maxWidth, DropCapCut cut)
    {
        var wrapWidth = maxWidth - (float) paragraph.Properties.LeftIndentPoints - (float) paragraph.Properties.RightIndentPoints;
        return SplitOverlong(
            BreakBesideDrawings(Flatten(paragraph)),
            Math.Min(wrapWidth, FirstLineWidth(paragraph, wrapWidth)) - (cut.Cuts(0) ? cut.Inset : 0));
    }

    // Where the first line's text starts, in points right of the LeftIndent: Fragmenter.LineRuns puts a
    // list paragraph's text past its marker (MarkerTextShift) and FirstLineIndentOffset moves any other
    // paragraph's first line by firstLine − hanging. A tab on that line resolves from there, not from the
    // LeftIndent. Right-to-left lines are not shifted (Fragmenter.StartShift).
    float FirstLineTextStart(ParagraphElement paragraph)
    {
        var properties = paragraph.Properties;
        if (properties.IsRightToLeft)
        {
            return 0;
        }

        if (properties.Numbering is {TakesRoom: true})
        {
            return MarkerTextShift(paragraph);
        }

        return (float) (properties.FirstLineIndentPoints - properties.HangingIndentPoints);
    }

    // Word stops a tab on a hanging first line at the LeftIndent, the hanging indent's own stop, as it
    // stops one at any custom stop: "5.1⇥De" with left=570 hanging=570 and a centre stop at 4153 sets
    // "De" at the LeftIndent, not at the centre stop.
    static IReadOnlyList<TabStop> WithHangingStop(IReadOnlyList<TabStop> tabStops, double leftIndentPoints)
    {
        foreach (var stop in tabStops)
        {
            if (TabStopResolver.IsStop(stop) &&
                Math.Abs(stop.PositionPoints - leftIndentPoints) < 0.01)
            {
                return tabStops;
            }
        }

        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = leftIndentPoints
            },
            .. tabStops
        ];
        stops.Sort((a, b) => a.PositionPoints.CompareTo(b.PositionPoints));
        return stops;
    }

    // Coalesces a line's pieces (in order) into one segment per contiguous source run, and anchors each
    // inline image at the pen position it reached. A segment's X is PixelsToPoints of the pixels before
    // it, its Width the pen distance to the next boundary — the same rounding as the line width, so a
    // painter draws each font (and each image) at the right offset and strokes decorations across the
    // right span. An image breaks any running text segment.
    //
    // FitPixels is the pen the measure is charged for, EndsAligned whether the line's last tab went to a
    // right, centre or decimal stop or runs over (BuildWrap.TabbedPixels), and ReachPixels how far past the
    // measure the line may run: the right indent, once a tab on it went to a stop that reaches the margin
    // (TabStopResolver.ReachesMargin). Under measureOnly no segment or image is built, only those worked out.
    (List<WrapSegment> Segments, IReadOnlyList<LaidOutImage> Images, double FitPixels, bool EndsAligned, double ReachPixels) BuildLineItems(
        List<Piece> linePieces,
        double extraGapPixels,
        IReadOnlyList<TabStop> tabStops,
        double defaultTabStopPoints,
        double leftIndentPoints,
        double rightIndentPoints,
        double columnWidthPoints,
        double lineStartPoints,
        bool clampsStops,
        bool measureOnly = false,
        double extraLetterPixels = 0)
    {
        var segments = new List<WrapSegment>();
        var images = new List<LaidOutImage>();
        double cursor = 0, segmentStart = 0;
        // What tabs to right, centre and decimal stops advanced the pen since the line's last tab to a left
        // or default stop, which the measure is not charged for (BuildWrap.TabbedPixels). A left tab lands
        // at its stop wherever the pen stood, so what follows it is charged from there and this starts over.
        double alignedAdvance = 0;
        var endsAligned = false;
        var reachesMargin = false;
        // The line's origin from the margin, and the stops on it: a hanging first line starts left of the
        // LeftIndent and has the hanging indent's stop besides its own.
        var lineOrigin = leftIndentPoints + lineStartPoints;
        if (lineStartPoints < -0.01 &&
            hangingIndentTabStop)
        {
            tabStops = WithHangingStop(tabStops, leftIndentPoints);
        }

        // Where the last tab ended: the pen it left, and the stop it went to. A second tab from that pen
        // starts at that stop, not at the pen rounded onto the pixel grid, which can fall just short of it
        // and send the tab to the same stop again ("Bijlage 3:⇥⇥Pensioenregeling" with default stops
        // 39.7pt apart).
        double? lastTabPen = null;
        var lastTabDestination = 0d;
        var segmentText = new StringBuilder();
        RunProperties? segmentFont = null;
        var segmentShift = 0f;
        var segmentInside = false;
        // Whether only spaces have gone into the segment: its text cannot say, since a no-break space,
        // which does count, is measured and drawn as a space (Flatten).
        var segmentBlank = true;

        void FlushSegment()
        {
            if (segmentFont == null ||
                measureOnly)
            {
                return;
            }

            var x = (float) CanonicalTextMeasurer.PixelsToPoints(segmentStart);
            var width = (float) CanonicalTextMeasurer.PixelsToPoints(cursor) - x;
            var text = segmentText.ToString();
            segments.Add(new(x, width, text, segmentFont, BaselineShift: segmentShift, BorderInside: segmentInside, Blank: segmentBlank && segmentText.Length > 0, Glyphs: Glyphs(segmentFont, text)));
            segmentText.Clear();
            segmentFont = null;
            segmentBlank = true;
        }

        for (var pieceIndex = 0; pieceIndex < linePieces.Count; pieceIndex++)
        {
            var piece = linePieces[pieceIndex];

            // A run border's side reserve: the pen moves, no segment grows — the glyph run starts after
            // it and ends before it, and the painters stroke the box outward from the glyphs into it.
            if (piece.IsInset)
            {
                FlushSegment();
                cursor += piece.Pixels;
                continue;
            }

            // A tab advances the pen to its resolved stop — the shared resolver handles left / centre /
            // right / decimal by measuring the text up to the next tab (or line end), and clamps a stop
            // past the column to the column edge. Position-dependent, so it happens here, not in Flatten.
            if (piece.IsTab)
            {
                FlushSegment();
                var afterTab = pieceIndex + 1;
                var tabStart = cursor;
                var cursorFromMargin = lastTabPen == cursor
                    ? lastTabDestination
                    : lineOrigin + CanonicalTextMeasurer.PixelsToPoints(cursor);

                double destinationFromMargin;
                TabStop? matchedStop;
                var runsOver = false;
                if (piece.Positional is { } positional)
                {
                    // w:ptab snaps to no stop list — it jumps to a position taken from the text area
                    // and aligns the following text there. Word offers margin / indent / page bases;
                    // margin and page coincide with the measure the paragraph is laid out in here,
                    // while indent starts at the paragraph's own left indent.
                    var basePosition = positional.RelativeTo == PositionalTabBase.Indent ? leftIndentPoints : 0;
                    destinationFromMargin = positional.Alignment switch
                    {
                        TabAlignment.Right => columnWidthPoints - MeasureFollowing(linePieces, afterTab),
                        TabAlignment.Center => basePosition + (columnWidthPoints - basePosition - MeasureFollowing(linePieces, afterTab)) / 2,
                        _ => basePosition
                    };

                    // A ptab that would pull the text back behind the pen collapses, as a stop does.
                    destinationFromMargin = Math.Max(destinationFromMargin, cursorFromMargin);
                    matchedStop = positional.Leader == TabLeader.None
                        ? null
                        : new TabStop
                        {
                            PositionPoints = destinationFromMargin,
                            Leader = positional.Leader
                        };
                }
                else
                {
                    var resolution = TabStopResolver.Resolve(
                        cursorFromMargin,
                        () => MeasureFollowing(linePieces, afterTab),
                        tabStops,
                        defaultTabStopPoints,
                        leftIndentPoints,
                        decimalPrefixWidth: tabStops.Any(_ => _.Alignment == TabAlignment.Decimal) ? MeasureDecimalPrefix(linePieces, afterTab) : null,
                        availableEndX: clampsStops ? columnWidthPoints : null,
                        indentEndX: columnWidthPoints - rightIndentPoints);
                    (destinationFromMargin, matchedStop, runsOver) = resolution;
                    reachesMargin |= resolution.ReachesMargin;
                }

                var advanced = CanonicalTextMeasurer.PixelsFromPoints((float) (destinationFromMargin - lineOrigin));
                var aligned = piece.Positional is { } ptab
                    ? ptab.Alignment != TabAlignment.Left
                    : matchedStop is {Alignment: not TabAlignment.Left};
                if (aligned || runsOver)
                {
                    alignedAdvance += Math.Max(0, advanced - cursor);

                    // Text that runs over (mode 14, a stop at the right indent: TabStopResolver.RunsOver)
                    // is not charged at all, so it never wraps the line, however far it runs; nor, from a
                    // left stop there, is the tab.
                    if (runsOver)
                    {
                        alignedAdvance += CanonicalTextMeasurer.PixelsFromPoints((float) MeasureFollowing(linePieces, afterTab));
                    }
                }
                else
                {
                    // Word-probed (TabAdvanceWrapTests): after a right stop at 200pt, a left stop at 250pt
                    // puts the text there and the line wraps at the margin as from any left stop.
                    alignedAdvance = 0;
                }

                endsAligned = aligned || runsOver;
                cursor = Math.Max(cursor, advanced);
                lastTabPen = cursor;
                lastTabDestination = Math.Max(cursorFromMargin, destinationFromMargin);

                // A leadered stop (a TOC's dot leader, a signature underscore) leaves a filler across the gap
                // the tab opened; the painter tiles the glyph or strokes the rule. No leader on a default stop.
                if (!measureOnly &&
                    matchedStop is
                    {
                        Leader: not TabLeader.None
                    } &&
                    cursor > tabStart)
                {
                    var leaderX = (float) CanonicalTextMeasurer.PixelsToPoints(tabStart);
                    var leaderWidth = (float) CanonicalTextMeasurer.PixelsToPoints(cursor) - leaderX;
                    segments.Add(new(leaderX, leaderWidth, "", piece.Properties, matchedStop.Leader, Blank: true));
                }

                continue;
            }

            if (piece.Image is { } image)
            {
                FlushSegment();
                if (!measureOnly)
                {
                    images.Add(
                        image with
                        {
                            X = (float) CanonicalTextMeasurer.PixelsToPoints(cursor)
                        });
                }

                cursor += piece.Pixels;
                continue;
            }

            if (piece.Ruby is { } ruby)
            {
                FlushSegment();
                if (!measureOnly)
                {
                    var left = (float) CanonicalTextMeasurer.PixelsToPoints(cursor);
                    for (var index = 0; index < ruby.Base.Count; index++)
                    {
                        segments.Add(
                            ruby.Base[index] with
                            {
                                X = left + ruby.Base[index].X,
                                BorderInside = piece.BorderInside,
                                Ruby = index == 0 ? ruby : null
                            });
                    }
                }

                cursor += piece.Pixels;
                continue;
            }

            // When justifying, a space is a widened gap between words, not part of a segment: end the
            // current word and advance past the space plus its even share of the leftover width. On a
            // squeezed line the share is negative and the gap is narrowed by it. The gap beside an
            // ideograph has no text to draw it with.
            if (piece.IsSpace &&
                !IsSpread(piece) &&
                (extraGapPixels != 0 || piece.Text.Length == 0))
            {
                FlushSegment();
                cursor += piece.Pixels + extraGapPixels;
                continue;
            }

            // A segment runs on for as long as the pieces hold one properties record. The parse gives
            // runs formatted alike one record (SharedRecords), so neighbouring runs formatted alike are
            // one segment, drawn as Word's pen draws them, without starting over where a run ends. Scored
            // against Word's renders of the corpus (2026-12-16), that stands closer than a segment per run.
            if (segmentFont == null)
            {
                segmentFont = piece.Properties;
                segmentStart = cursor;
                segmentShift = piece.BaselineShift;
                segmentInside = piece.BorderInside;
            }
            else if (!ReferenceEquals(piece.Properties, segmentFont))
            {
                FlushSegment();
                segmentFont = piece.Properties;
                segmentStart = cursor;
                segmentShift = piece.BaselineShift;
                segmentInside = piece.BorderInside;
            }

            if (!measureOnly)
            {
                segmentText.Append(piece.Text);
            }

            segmentBlank &= piece.IsSpace;
            cursor += piece.Pixels;

            // A justified line is spread after each of its ideographs too
            if (extraLetterPixels != 0 &&
                pieceIndex < linePieces.Count - 1 &&
                IsSpread(piece))
            {
                cursor += extraLetterPixels;
                FlushSegment();
            }
        }

        FlushSegment();
        var reachPixels = reachesMargin ? CanonicalTextMeasurer.PixelsFromPoints((float) rightIndentPoints) : 0;
        return (segments, images, cursor - alignedAdvance, endsAligned, reachPixels);
    }

    // Points of text following a tab, up to the next tab or the line end — what a right / centre / decimal
    // stop aligns against.
    static double MeasureFollowing(List<Piece> linePieces, int startIndex)
    {
        double sum = 0;
        for (var index = startIndex; index < linePieces.Count && !linePieces[index].IsTab; index++)
        {
            sum += linePieces[index].Pixels;
        }

        return CanonicalTextMeasurer.PixelsToPoints(sum);
    }

    // Points of text following a tab up to its decimal point, which a decimal stop stands on the stop's
    // position, or null when the text has none and the stop aligns its end as a right stop does. Word
    // sets decimal_tabs/01's prices with their points on the 3.5in stop, where aligning their ends
    // there stood them 29px left.
    double? MeasureDecimalPrefix(List<Piece> linePieces, int startIndex)
    {
        double sum = 0;
        for (var index = startIndex; index < linePieces.Count && !linePieces[index].IsTab; index++)
        {
            var piece = linePieces[index];
            var point = piece.Image == null ? piece.Text.IndexOf('.') : -1;
            if (point < 0)
            {
                sum += piece.Pixels;
                continue;
            }

            var properties = piece.Properties;
            if (resolveFont(properties.FontFamily, properties.Bold, properties.Italic) is not {UnitsPerEm: > 0} metrics)
            {
                return null;
            }

            sum += TextPixels(metrics, properties, piece.Text[..point]);
            return CanonicalTextMeasurer.PixelsToPoints(sum);
        }

        return null;
    }

    static RunProperties ParagraphFont(ParagraphElement paragraph) => MarkProperties(paragraph);

    // A picture's run properties where a tracked change inserted or deleted it (LaidOutImage.Revision).
    static RunProperties? Revised(Run run)
    {
        if (run.Properties.IsRevisionMark)
        {
            return run.Properties;
        }

        return null;
    }

    // Word breaks a line on either side of a picture, a shape, a text box or a chart in it, with no space
    // there and whatever character is. Word-probed (Word 16's XPS, 2026-12-24, modes 12 and 15 alike): of four
    // 150pt pictures, shapes or boxes side by side on a 468pt line the fourth goes to the next; a 200pt one
    // straight after or before a 290pt word is parted from it; and beside a picture that leaves it no room a
    // comma, a full stop, a bracket, a quote, a hyphen and a no-break space each go to the next line. An
    // autofit column is kept by them to the widest, not to their sum. A built-up fraction is a letter of its
    // equation, and stays with what is beside it.
    static List<Piece> BreakBesideDrawings(List<Piece> pieces)
    {
        var afterDrawing = false;
        for (var index = 0; index < pieces.Count; index++)
        {
            var piece = pieces[index];

            // What closes a run's border stays with the run
            if (piece is {IsInset: true, Closes: true})
            {
                continue;
            }

            var isDrawing = piece.Image is {Fraction: null};
            if ((isDrawing || afterDrawing) &&
                piece is {IsSpace: false, IsBreak: false, BreaksBefore: false})
            {
                pieces[index] = piece with
                {
                    BreaksBefore = true
                };
            }

            afterDrawing = isDrawing;
        }

        return pieces;
    }

    // A line breaks on either side of an ideograph, and a gap stands between one and a Latin letter
    // (EastAsianText). Where the line may break the gap is dropped as a space is, and where it may not, as beside
    // Hangul, it is part of the word, and so is what stands on its other side.
    static List<Piece> BreakBesideIdeographs(List<Piece> pieces, EastAsianLayout layout)
    {
        var result = new List<Piece>(pieces.Count + 8);
        foreach (var piece in pieces)
        {
            if (result.Count == 0 ||
                !IsText(piece) ||
                !IsText(result[^1]))
            {
                result.Add(piece);
                continue;
            }

            var previous = result[^1];
            var before = EastAsianText.Ends(previous.Text).Last;
            var after = EastAsianText.Ends(piece.Text).First;
            var breaks = EastAsianText.Breaks(before, after, piece.Properties.Languages?.EastAsian, layout);
            var parted = EastAsianText.Parts(before, after, layout);
            if (parted)
            {
                var gap = CanonicalTextMeasurer.PixelsFromPoints((float) previous.Properties.FontSizePoints) / 4;
                result.Add(new(breaks, gap, previous.Pitch, "", previous.Properties, null, false, false, IsInset: !breaks, Continues: !breaks));
            }

            result.Add(piece with
            {
                BreaksBefore = piece.BreaksBefore || breaks,
                Continues = piece.Continues || (!breaks && !piece.BreaksBefore && (EastAsianText.IsOne(before) || EastAsianText.IsOne(after)))
            });
        }

        return result;

        static bool IsText(Piece piece) =>
            piece is
            {
                IsSpace: false,
                IsBreak: false,
                IsTab: false,
                IsInset: false,
                Image: null,
                Text.Length: > 0
            };
    }

    // The spaces a justified line is widened or narrowed at, and not an ideographic one, nor a gap with no text
    static bool IsSpaces(Piece piece) =>
        piece is {IsSpace: true, Text: [' ', ..]};

    // A wide letter, which a justified line is spread after
    static bool IsSpread(Piece piece) =>
        piece.Text.Length > 0 &&
        EastAsianText.IsWide(EastAsianText.Ends(piece.Text).Last);

    // How a justified line's leftover width is shared: how much each space is widened by, and each ideograph.
    // With no ideograph on the line the spaces take it all alike. With one, a space first takes up to an eighth of
    // an em, and then every space and every ideograph but the line's last takes the same. Word 16's XPS (2026-12-27,
    // MS Mincho at 20pt, six lines in six measures): four ideographs, a Latin word and three spaces with 21px to
    // spare took a pixel after each ideograph and five at each space, and with 30px two and six; four ideographs
    // and a space with 109 took 26 and 30.
    static (double Gap, double Letter) Spread(List<Piece> pieces, double slackPixels, bool squeezed)
    {
        var gaps = 0;
        var letters = 0;
        for (var index = 0; index < pieces.Count; index++)
        {
            if (IsSpread(pieces[index]))
            {
                if (index < pieces.Count - 1)
                {
                    letters++;
                }
            }
            else if (pieces[index].IsSpace)
            {
                gaps++;
            }
        }

        if (slackPixels <= 0 && !squeezed)
        {
            return default;
        }

        if (letters == 0 || squeezed)
        {
            return gaps == 0 ? default : (slackPixels / gaps, 0);
        }

        var eighth = CanonicalTextMeasurer.PixelsFromPoints((float) pieces[0].Properties.FontSizePoints) / 8;
        var first = gaps == 0 ? 0 : Math.Min(slackPixels / gaps, eighth);
        var share = (slackPixels - first * gaps) / (gaps + letters);
        return (first + share, share);
    }

    List<Piece> Flatten(ParagraphElement paragraph)
    {
        var pieces = new List<Piece>();
        var eastAsian = paragraph.Properties.EastAsianLayout;
        var hasEastAsian = (eastAsian & EastAsianLayout.BreaksWords) != 0;
        string? pendingFootnoteId = null;
        string? pendingEndnoteId = null;
        // A small-caps run lays its lowercase out as smaller capitals (SmallCapsExpander), which the
        // engine never did until 2026-11-28: small_caps drew in plain mixed case
        foreach (var paragraphRun in SmallCapsExpander.Expand(paragraph.Runs))
        {
            var run = paragraphRun.Symbol is { } symbol ? SymbolRun(paragraphRun, symbol) : paragraphRun;

            // An inline image is an unbreakable box: it counts its display width toward the line width
            // (no text pitch — its height grows the line separately) and carries the drawable bytes.
            if (run.InlineImageData is {Length: > 0} || run.InlineImageRasterFallbackData is {Length: > 0})
            {
                var data = run.InlineImageContentType == "image/svg+xml"
                    ? run.InlineImageRasterFallbackData
                    : run.InlineImageData ?? run.InlineImageRasterFallbackData;

                // An SVG picture carries its drawing too, when the reader could take the whole document:
                // the painters draw that and leave the fallback alone. It is also what lets a picture
                // stored as SVG only — no fallback to decode — take its place on the line at all.
                var vector = SvgDrawing.For(run.InlineImageData, run.InlineImageContentType);
                if (data is {Length: > 0} || vector != null)
                {
                    var imageWidth = (float) (run.InlineImageWidthPoints > 0 ? run.InlineImageWidthPoints : 12);
                    var imageHeight = (float) (run.InlineImageHeightPoints > 0 ? run.InlineImageHeightPoints : 12);

                    // The line reserves the picture's layout box — the extent plus its wp:effectExtent on
                    // every side (ImageEffectExtent) — and the picture draws inside it.
                    var image = new LaidOutImage(0, imageWidth, imageHeight, data, run.InlineImageRotationDegrees, run.InlineImageFlipHorizontal, run.InlineImageFlipVertical, run.InlineImageCrop, Recolor: run.InlineImageRecolor, Opacity: run.InlineImageOpacity, Outline: run.InlineImageOutline, Softening: run.InlineImageSoftening, EffectExtent: run.InlineImageEffectExtent, Vector: vector, Metafile: run.InlineMetafile ?? MetafileDrawing.For(run.InlineImageData, run.InlineImageContentType), ClipToEllipse: run.InlineImageClipToEllipse, ClipSubpaths: run.InlineImageClipSubpaths, Revision: Revised(run), Raised: (float) run.Properties.BaselineShiftPoints, Uncut: run.InlineImageUncut);
                    pieces.Add(new(false, CanonicalTextMeasurer.PixelsFromPoints(image.BoxWidth), 0, "", run.Properties, image, false, false));
                }

                continue;
            }

            // A built-up fraction is a box as wide as its wider level, reaching from its numerator's top
            // above the baseline to its denominator's foot below it (MathFractionLayout). The box sits
            // on the line as a picture does, its bottom lowered under the baseline by the part below.
            if (run.InlineFraction is { } fraction)
            {
                var fractionBox = FractionBox(fraction);
                var fractionImage = new LaidOutImage(0, Math.Max(fractionBox.NumeratorWidth, fractionBox.DenominatorWidth), fractionBox.Above + fractionBox.Below, null, EffectExtent: new(0, 0, 0, -fractionBox.Below), Fraction: fractionBox);
                pieces.Add(new(false, CanonicalTextMeasurer.PixelsFromPoints(fractionImage.Width), 0, "", run.Properties, fractionImage, false, false));
                continue;
            }

            // An inline shape group or chart is measured like an inline image: an unbreakable box carried
            // on a LaidOutImage with no bytes, its size on the run's inline-image extent (the two are
            // mutually exclusive). A chart is composed into the box at layout.
            if (run.InlineShapeGroup is { } || run.InlineChart is { })
            {
                // A straight connector is a box with no height (or no width), and that is its size on
                // the line: it stands on the baseline (resumes/11's divider lines). The 12pt stand-in
                // is for a group that declares no size either way.
                var sized = run.InlineImageWidthPoints > 0 || run.InlineImageHeightPoints > 0;
                var groupWidth = (float) (sized ? run.InlineImageWidthPoints : 12);
                var groupHeight = (float) (sized ? run.InlineImageHeightPoints : 12);

                // A text box in the line can be of another size than it was saved with
                if (run.InlineShapeGroup is {Members.Count: > 0} drawing)
                {
                    (_, _, groupWidth, groupHeight) = TextBoxSize.Room(drawing, this);
                }

                var group = new LaidOutImage(0, groupWidth, groupHeight, null, ShapeGroup: run.InlineShapeGroup, EffectExtent: run.InlineImageEffectExtent, Chart: run.InlineChart, Revision: Revised(run), Raised: (float) run.Properties.BaselineShiftPoints);
                pieces.Add(new(false, CanonicalTextMeasurer.PixelsFromPoints(group.BoxWidth), 0, "", run.Properties, group, false, false));
                continue;
            }

            // A tab advances the pen to the next tab stop; the advance is position-dependent, so it is
            // resolved in BuildLineItems, not here. Its pitch keeps a tab-only line the right height.
            if (run.IsTab)
            {
                var tabFont = resolveFont(run.Properties.FontFamily, run.Properties.Bold, run.Properties.Italic);
                var tabPitch = tabFont == null ? 0f : SinglePitch(tabFont, run.Properties.FontSizePoints);
                pieces.Add(new(false, 0, tabPitch, "", run.Properties, null, false, true, run.PositionalTab));
                continue;
            }

            if (run.Properties.Hidden)
            {
                continue;
            }

            if (string.IsNullOrEmpty(run.Text))
            {
                // A reference with a custom mark (w:customMarkFollows) is an empty run: the author's own
                // text after it is the mark. The note it cites still has to reach a line, or its body is
                // never placed, so it rides on the text that follows.
                pendingFootnoteId ??= run.FootnoteReferenceId;
                pendingEndnoteId ??= run.EndnoteReferenceId;
                continue;
            }

            var metrics = resolveFont(run.Properties.FontFamily, run.Properties.Bold, run.Properties.Italic);
            if (metrics is not {AdvanceWidths.Count: > 0})
            {
                continue;
            }

            var noteFootnoteId = run.FootnoteReferenceId;
            var noteEndnoteId = run.EndnoteReferenceId;
            if (noteFootnoteId == null)
            {
                noteFootnoteId = pendingFootnoteId;
                pendingFootnoteId = null;
            }

            if (noteEndnoteId == null)
            {
                noteEndnoteId = pendingEndnoteId;
                pendingEndnoteId = null;
            }

            // A bold run in a face that is not bold is emboldened by the painters (BoldSimulation). One
            // copy of the properties per run, so its pieces still coalesce into one segment.
            var emboldened = BoldSimulation.For(run.Properties.Bold, metrics);
            var drawn = emboldened == SyntheticBold.None
                ? run.Properties
                : run.Properties with
                {
                    SyntheticBold = emboldened
                };

            // A superscript or subscript measures at its reduced size and carries its shift; the line
            // pitch stays the run's declared size, since the reduced glyphs sit inside the full box.
            var size = VerticalRunPosition.RenderSizePoints(run.Properties);
            var pitch = RunPitch(metrics, run.Properties) + ShadowReach(run.Properties);
            // w:position raises or lowers the run on top of that, at its full size (PositionGrowth says
            // what it does to the line).
            var baselineShift = VerticalRunPosition.BaselineShiftPoints(
                                    run.Properties,
                                    (double) metrics.DescentUnits / metrics.UnitsPerEm * run.Properties.FontSizePoints)
                                + (float) run.Properties.BaselineShiftPoints;

            // A run border reserves its glyph inset on both sides of the run (BorderStroke.RunBorderGlyphInset):
            // where Word DRAWS the run's first glyph and the run after it. What it costs the LINE is the
            // whole declared stack and space on each side, unfloored (BorderStroke.RunBorderReserve).
            // _probe_runbdr5 (2026-10-11: one or two bordered runs in ten borders, `single` at 0.5 to 6pt
            // with 0 to 8pt of space, `double`, `triple` and thin-thick at 2.25pt, set once per pixel of
            // measure) wraps the last bordered run 2 x (stack + space) past the text on all forty: 3.25pt
            // a side for a 2.25pt `single` with 1pt of space where the pen moves 2.4, 12.25 for the
            // `triple` where it moves 9.6. The difference rides on the piece as FitPixels.
            var insetPixels = run.Properties.Border is { } runBorder
                ? CanonicalTextMeasurer.PixelsFromPoints((float) BorderStroke.RunBorderGlyphInset(runBorder))
                : 0;
            var insetFitPixels = run.Properties.Border is { } chargedBorder
                ? CanonicalTextMeasurer.PixelsFromPoints((float) BorderStroke.RunBorderReserve(chargedBorder)) - insetPixels
                : 0;
            if (insetPixels > 0)
            {
                pieces.Add(new(false, insetPixels, pitch, "", drawn, null, false, false, IsInset: true, FitPixels: insetFitPixels));
            }

            // w:caps upper-cases the run; a soft line break (the parser emits it as "\n") splits the run
            // into parts with a forced break between them.
            var runText = run.Properties.AllCaps ? run.Text.ToUpperInvariant() : run.Text;

            // A soft hyphen (w:softHyphen) shows nothing and takes no room where the word does not break
            // there (_probe_smallcaps: "Soft" and "hyphen" stand flush in Word's XPS). Breaking at one is
            // not modelled, so it is never shown; drawn glyph by glyph it showed as a hyphen mid-word
            // (hyphenation_soft's "hy-phens"). SourceIndex.Cursor.Find steps over it as it does a space.
            if (runText.Contains('\u00AD'))
            {
                runText = runText.Replace("\u00AD", string.Empty);
            }

            hasEastAsian |= EastAsianText.MayBeIn(runText);
            var borderInside = run.Properties.Border != null &&
                               !BorderStroke.RunBorderReserves(runText);
            var ruby = LayRuby(run);
            // A border round a phonetic guide stands inside the line, which has the guide's room for it.
            if (ruby != null)
            {
                pieces.Add(new(false, ruby.Pixels, Math.Max(pitch, ruby.Pitch), "", drawn, null, false, false, FootnoteReferenceId: noteFootnoteId, EndnoteReferenceId: noteEndnoteId, BorderInside: true, Ruby: ruby));
                noteFootnoteId = null;
                noteEndnoteId = null;
            }

            var parts = ruby == null ? runText.Split('\n') : [];
            for (var partIndex = 0; partIndex < parts.Length; partIndex++)
            {
                if (partIndex > 0)
                {
                    pieces.Add(new(false, 0, pitch, "", drawn, null, true, false));
                }

                var previousToken = -1;
                FontMetrics? previousMetrics = null;

                // One piece of the line: a token of the run's text, or as much of one as is in one font.
                void AddPiece(string text, RunProperties pieceProperties, FontMetrics pieceMetrics, float piecePitch, bool isSpace, bool breaksBefore, bool continues)
                {
                    // w:spacing tracking widens every character's advance, so it enters the wrap and
                    // alignment maths through each token's pixel width.
                    var advance = TextPixels(pieceMetrics, run.Properties, text);

                    // The pair that straddles two tokens goes to the earlier one, whose last glyph it
                    // adjusts. Measuring token by token would otherwise drop every pair against a space,
                    // and Word's layout counts those (CanonicalTextMeasurer.PixelsBetween).
                    if (previousToken >= 0 &&
                        ReferenceEquals(previousMetrics, pieceMetrics))
                    {
                        var between = CanonicalTextMeasurer.PixelsBetween(pieceMetrics, Kerning(pieceMetrics, run.Properties), GlyphFeatures.Of(run.Properties), pieces[previousToken].Text, text, size, WidthScale(run.Properties));
                        if (between != 0)
                        {
                            pieces[previousToken] = pieces[previousToken] with
                            {
                                Pixels = pieces[previousToken].Pixels + between
                            };
                        }
                    }

                    previousToken = pieces.Count;
                    previousMetrics = pieceMetrics;

                    // A note reference rides on the run's first piece — the line that takes it opens the
                    // note's page-bottom area (Fragmenter.CommitFootnotes).
                    pieces.Add(new(isSpace, advance, piecePitch, text, pieceProperties, null, false, false, null, breaksBefore, baselineShift, FootnoteReferenceId: noteFootnoteId, EndnoteReferenceId: noteEndnoteId, BorderInside: borderInside, Continues: continues));
                    noteFootnoteId = null;
                    noteEndnoteId = null;
                }

                foreach (var (token, isSpace, breaksBefore) in TokenizeText(parts[partIndex], eastAsian))
                {
                    // A no-break space glues its neighbours into one unbreakable token (TokenizeText
                    // only splits on ' '), but MEASURES and PAINTS as an ordinary space: fonts that do
                    // not map U+00A0 would give it .notdef's wide advance (business-plans/05).
                    var text = token.Contains('\u00A0') ? token.Replace('\u00A0', ' ') : token;

                    // A non-breaking hyphen (w:noBreakHyphen, U+2011) holds its word together the same way
                    // and is drawn as the face's own hyphen, which is how Word draws it: Aptos has no
                    // U+2011, and hyphenation_nonbreaking's "non-breaking" and phone number drew .notdef
                    // boxes. Swapped after the split, so it is still no place to break.
                    if (text.Contains('\u2011'))
                    {
                        text = text.Replace('\u2011', '-');
                    }

                    // A character the run's font lacks is another's (GlyphBorrower): the word is then a piece
                    // for each font it is in, which only its own break opportunities divide between lines.
                    // What it drops of the text (a variation selector) SourceIndex.Cursor.Find steps over.
                    if (borrower?.Split(text, drawn, metrics) is not { } fontPieces)
                    {
                        AddPiece(text, drawn, metrics, pitch, isSpace, breaksBefore, continues: false);
                        continue;
                    }

                    var continues = false;
                    foreach (var (pieceText, borrowed, pieceMetrics) in fontPieces)
                    {
                        AddPiece(
                            pieceText,
                            borrowed ?? drawn,
                            pieceMetrics,
                            borrowed == null ? pitch : RunPitch(pieceMetrics, borrowed) + ShadowReach(borrowed),
                            isSpace,
                            breaksBefore && !continues,
                            continues);
                        continues = true;
                    }
                }
            }

            // A run of nothing but characters that show nothing still cites its note.
            pendingFootnoteId ??= noteFootnoteId;
            pendingEndnoteId ??= noteEndnoteId;

            if (insetPixels > 0)
            {
                pieces.Add(new(false, insetPixels, pitch, "", drawn, null, false, false, IsInset: true, FitPixels: insetFitPixels, Closes: true));
            }
        }

        // A custom mark with no text after it in the paragraph (its mark a picture, or nothing) cites
        // its note from the paragraph's last piece, so the note is still placed.
        if (pendingFootnoteId != null || pendingEndnoteId != null)
        {
            for (var i = pieces.Count - 1; i >= 0; i--)
            {
                var piece = pieces[i];
                if (piece.IsInset ||
                    (pendingFootnoteId != null && piece.FootnoteReferenceId != null) ||
                    (pendingEndnoteId != null && piece.EndnoteReferenceId != null))
                {
                    continue;
                }

                pieces[i] = piece with
                {
                    FootnoteReferenceId = piece.FootnoteReferenceId ?? pendingFootnoteId,
                    EndnoteReferenceId = piece.EndnoteReferenceId ?? pendingEndnoteId
                };
                break;
            }
        }

        if (hasEastAsian)
        {
            return BreakBesideIdeographs(pieces, eastAsian);
        }

        return pieces;
    }

    /// <summary>
    /// What a <c>w:sym</c> run lays out as — the text and face the painters then draw, so every backend
    /// draws what was measured. In order:
    /// <list type="number">
    /// <item>The symbol font, when the face it resolves to has the character: under its (3,0) <c>cmap</c>
    /// code (F0FE for Wingdings' ☑, a lone byte shifted into the F000 block), or as itself when that is
    /// not a byte.</item>
    /// <item>For a text font (a <c>w:sym</c> in Arial), the run as parsed: its text is the character the
    /// code names, in a face the document's other runs are set in.</item>
    /// <item>The run's text — the character's Unicode equivalent — in the embedded
    /// <see cref="SymbolFonts.Fallback"/> face, which carries the checkboxes and bullets a document draws
    /// with Wingdings and Symbol.</item>
    /// <item>Otherwise the text in the default font, so a character the fallback lacks (Symbol's Greek) is
    /// still drawn where that face has it, and shows as its missing-glyph box rather than vanishing where
    /// it does not.</item>
    /// </list>
    /// The last two never name the missing symbol font: the raster painters throw for a family a
    /// <c>FontDirectory</c> does not hold, where the measurer here falls back to the default font
    /// (<see cref="LayoutFonts.ToDelegate"/>). Both faces are embedded in Morph.dll, so every painter
    /// resolves them. <c>SourceIndex.Cursor</c> mirrors this by matching a symbol run's character to
    /// whatever was placed for it.
    /// </summary>
    Run SymbolRun(Run run, RunSymbol symbol)
    {
        var properties = run.Properties;
        var face = resolveFont(symbol.Font, properties.Bold, properties.Italic);
        var code = SymbolFonts.FontCode(symbol.Code);
        if (face != null &&
            face.GlyphId(code) != 0)
        {
            return Laid(code.ToString(), symbol.Font);
        }

        var text = run.Text;
        if (text.Length == 0 ||
            !SymbolFonts.IsSymbolFont(symbol.Font))
        {
            return run;
        }

        var fallback = resolveFont(SymbolFonts.Fallback, properties.Bold, properties.Italic);
        if (fallback != null &&
            fallback.GlyphId(text[0]) != 0)
        {
            return Laid(text, SymbolFonts.Fallback);
        }

        return Laid(text, DefaultFontSettings.DefaultFont);

        Run Laid(string laidText, string family)
        {
            if (laidText == run.Text &&
                family == properties.FontFamily)
            {
                return run;
            }

            return run
                .WithText(laidText)
                .WithProperties(
                    properties with
                    {
                        FontFamily = family
                    });
        }
    }

    /// <summary>
    /// The properties a run outside a paragraph's own text is drawn with (a list marker): flagged for
    /// the bold simulation when it asks for bold in a face that is not bold, as <see cref="Flatten"/>
    /// flags a paragraph's runs.
    /// </summary>
    internal RunProperties Drawn(RunProperties properties)
    {
        if (!properties.Bold || properties.SyntheticBold != SyntheticBold.None)
        {
            return properties;
        }

        var metrics = resolveFont(properties.FontFamily, properties.Bold, properties.Italic);
        if (metrics == null)
        {
            return properties;
        }

        var emboldened = BoldSimulation.For(properties.Bold, metrics);
        if (emboldened == SyntheticBold.None)
        {
            return properties;
        }

        return properties with
        {
            SyntheticBold = emboldened
        };
    }

    // Draws a line's runs as wide as Word draws them. Word breaks a line on the font's linear advances
    // but DRAWS each glyph a whole pixel of its 120-dpi grid wide, at the em rounded to a whole pixel, a
    // glyph of the bold simulation a pixel more (BoldSimulation.AdvancePoints). Read off Word's XPS
    // (2026-11-08): _probe_kerndraw_c12 / _c15 (Aptos and Calibri at 10 to 48pt, kerned by Word's
    // built-in Normal) and four corpus templates that do not kern (letters/13, resumes/06,
    // newsletters/04, business/03).
    // - In modes 12 and 14 a glyph is the 26.6 scaled advance round(units x ppem x 64 / upm) rounded up
    //   from 30/64px; in mode 15 rounded to the nearest pixel, and for a face whose hinting moves its
    //   advances (Century Gothic, Arial, Georgia) the width the hinting gives (NaturalWidths), unless the run
    //   is set by the font's OpenType tables (IsDrawnAtHintedWidths). A run that kerns adds the pair's kern: in
    //   modes 12 and 14 rounded to a whole pixel at the unrounded em and added to that pixel (1360 of
    //   1360 Aptos advances, 1364 of 1364 Calibri); in mode 15 joined to the advance before rounding
    //   (94% at 12pt). A run that does not kern draws the plain pixel (99-100% in the templates).
    // - The pen is never pulled back, and at a space it is brought up by whole pixels to the linear
    //   position (kerned where the run kerns) once it trails by more than 0.6px: 537 of 544 spaces in
    //   the kerned probe, 90-100% of the templates'.
    // Each run is drawn as wide as the pen takes it, every glyph where the pen stands when it reaches it
    // (WrapSegment.GlyphX — the pen does not run evenly along a line), and everything after it on the
    // line moves along. A run stretched by w:w spreads its glyphs evenly instead (CharacterSpacingPoints).
    // Only where the line has the room, and by no more than it: Word narrows the spaces of a line that
    // would overrun its measure, and so does GiveBack. A justified or squeezed line, or one with a tab,
    // a leader or an inline picture, stays as it is. Returns the points the line grew by.
    float DrawAtWordPixels(List<WrapSegment> segments, double roomPoints)
    {
        if (segments.Count == 0 ||
            segments.Any(_ => _.Leader != TabLeader.None))
        {
            return 0;
        }

        // A phonetic guide's base is placed already, under its guide, and only moves along (LayRuby).
        var deltas = new double[segments.Count];
        var glyphCounts = new int[segments.Count];
        var glyphPositions = new float[]?[segments.Count];
        var growth = 0.0;
        for (var index = 0; index < segments.Count; index++)
        {
            var segment = segments[index];
            var properties = segment.Properties;
            // A face that stands in for one not here (business-plans/15's Univers, measured on Tahoma)
            // has its own pixels, not the missing face's, and spread its letters apart: it is drawn as
            // laid out.
            var metrics = resolveFont(properties.FontFamily, properties.Bold, properties.Italic);
            if (segment.GlyphX != null ||
                metrics is not {UnitsPerEm: > 0} ||
                ownsFace?.Invoke(properties.FontFamily) == false)
            {
                continue;
            }

            var sizePoints = VerticalRunPosition.RenderSizePoints(properties);
            var ppem = Math.Round(sizePoints * CanonicalTextMeasurer.ReferenceDpi / 72, MidpointRounding.AwayFromZero);
            var linearEm = CanonicalTextMeasurer.EmPixels(sizePoints);
            var scale = properties.CharacterScalePercent / 100.0;
            // w:spacing tracking is drawn as a whole number of Word's pixels on every glyph, its own
            // amount rounded half away from zero (_probe_track, 2026-11-28, Century Gothic 10pt): 0.1 and
            // 0.2pt add nothing, 0.3pt (half a pixel) adds 1px, as do 0.4, 0.5 and 0.7pt, 1pt adds 2 and
            // 2pt 3, and -0.3pt takes 1 away. A line it draws past its measure gives the excess back out
            // of its spaces: agendas-minutes/07's 0.3pt body text runs to the margin, where adding the
            // tracking unrounded left its lines up to 56px short of Word's. Compatibility mode 15 draws it
            // the same (_probe_track15). A run stretched by w:w keeps it unrounded, as its painters scale
            // the canvas.
            var trackingPixels = scale == 1
                ? (long) Math.Round(properties.CharacterSpacingPoints * CanonicalTextMeasurer.ReferenceDpi / 72, MidpointRounding.AwayFromZero)
                : 0;
            var linearTrackingPixels = scale == 1 ? properties.CharacterSpacingPoints * CanonicalTextMeasurer.ReferenceDpi / 72 : 0;
            var extra = (scale == 1 ? 0 : properties.CharacterSpacingPoints) +
                        (properties.SyntheticBold == SyntheticBold.Simulated ? BoldSimulation.AdvancePoints : 0);
            var pieces = DrawnPieces(metrics, segment.Text, segment.Glyphs);
            var kerning = Kerning(metrics, properties);
            var hinted = IsDrawnAtHintedWidths(properties, kerning);
            // Where each character is drawn, for the painters to put it there. Not for a run stretched by
            // w:w: its painters scale the canvas about the run's start, so it keeps its glyphs spread.
            var positions = scale == 1 ? new float[segment.Text.Length] : null;
            var characters = 0;
            var penPixels = 0L;
            var linearPixels = 0.0;
            for (var position = 0; position < pieces.Count; position++)
            {
                var piece = pieces[position];
                if (positions != null)
                {
                    var at = (float) (penPixels * 72.0 / CanonicalTextMeasurer.ReferenceDpi + extra * position);
                    for (var character = 0; character < piece.Length; character++)
                    {
                        positions[characters + character] = at;
                    }
                }

                // The kern between the piece's last glyph and the next one's first
                var kern = kerning != null && position + 1 < pieces.Count
                    ? kerning.KernUnits(piece.Glyphs[^1].Glyph, pieces[position + 1].Glyphs[0].Glyph)
                    : 0;
                var glyphs = piece.Glyphs.Count;
                var units = 0L;
                var pixels = 0L;
                for (var glyphIndex = 0; glyphIndex < glyphs; glyphIndex++)
                {
                    var (glyph, drawnCharacter) = piece.Glyphs[glyphIndex];
                    var advance = metrics.GlyphAdvanceUnits(glyph);
                    units += advance;
                    if (squeezeJustifiedLines)
                    {
                        // The kern belongs to the piece's last glyph, the one before the next piece.
                        var withKern = advance + (glyphIndex == glyphs - 1 ? kern : 0);
                        if (!hinted)
                        {
                            pixels += (long) Math.Floor(withKern * ppem / metrics.UnitsPerEm + 0.5);
                            continue;
                        }

                        var scaled = (long) Math.Round(withKern * ppem * 64 / metrics.UnitsPerEm, MidpointRounding.AwayFromZero);
                        // A face whose hinting moves its advances is drawn at the hinted width
                        // (NaturalWidths): the rounded advance and what the hinting adds to it.
                        pixels += (scaled + 32) / 64;
                        if (drawnCharacter is { } character)
                        {
                            pixels += metrics.NaturalWidths?.Adjustment((int) ppem, character) ?? 0;
                        }
                    }
                    else
                    {
                        var scaled = (long) Math.Round(advance * ppem * 64 / metrics.UnitsPerEm, MidpointRounding.AwayFromZero);
                        pixels += (scaled + 34) / 64;
                    }
                }

                if (!squeezeJustifiedLines)
                {
                    pixels += (long) Math.Round(kern * linearEm / metrics.UnitsPerEm, MidpointRounding.AwayFromZero);
                }

                penPixels += pixels + trackingPixels;
                linearPixels += (units + kern) * linearEm / metrics.UnitsPerEm + linearTrackingPixels;
                var isSpace = piece.Length == 1 && segment.Text[characters] == ' ';
                characters += piece.Length;
                if (isSpace)
                {
                    penPixels = Math.Max(penPixels, (long) Math.Floor(linearPixels + spaceCatchUpPixels));
                }
            }

            var pen = penPixels * 72.0 / CanonicalTextMeasurer.ReferenceDpi * scale + extra * pieces.Count;
            glyphCounts[index] = pieces.Count;
            glyphPositions[index] = positions;
            deltas[index] = pen - segment.Width;
            growth += deltas[index];
        }

        // A line that would overrun its measure gives back the excess, as Word narrows its spaces.
        var drawnDeltas = (double[]) deltas.Clone();
        if (growth > roomPoints)
        {
            var excess = growth - Math.Max(0, roomPoints);
            var positive = deltas.Where(_ => _ > 0).Sum();
            for (var index = 0; index < deltas.Length; index++)
            {
                if (deltas[index] > 0)
                {
                    deltas[index] -= excess * deltas[index] / positive;
                }
            }
        }

        var shift = 0.0;
        for (var index = 0; index < segments.Count; index++)
        {
            var segment = segments[index];
            var delta = glyphCounts[index] > 0 ? deltas[index] : 0;
            if (glyphPositions[index] is { } positions)
            {
                GiveBack(positions, segment.Text, drawnDeltas[index] - delta);
                segments[index] = segment with
                {
                    X = (float) (segment.X + shift),
                    Width = (float) (segment.Width + delta),
                    GlyphX = positions
                };
            }
            else
            {
                segments[index] = segment with
                {
                    X = (float) (segment.X + shift),
                    Width = (float) (segment.Width + delta),
                    Properties = glyphCounts[index] > 0 && Math.Abs(delta) > 0.001
                        ? segment.Properties with
                        {
                            CharacterSpacingPoints = segment.Properties.CharacterSpacingPoints + delta / glyphCounts[index]
                        }
                        : segment.Properties
                };
            }

            shift += delta;
        }

        return (float) shift;
    }

    // What a run is drawn in, one after another: each character as the reader sees it, with the accents on it,
    // and where the font draws several by one glyph, those together (a ligature, FontMetrics.Substitute; an
    // emoji of several characters, FontMetrics.Compositions).
    static List<DrawnPiece> DrawnPieces(FontMetrics metrics, string text, IReadOnlyList<GlyphCluster>? clusters)
    {
        var pieces = new List<DrawnPiece>(text.Length);
        var cluster = 0;
        var start = 0;
        while (start < text.Length)
        {
            var end = start + StringInfo.GetNextTextElementLength(text.AsSpan(start));
            var glyphs = new List<(ushort Glyph, int? Character)>(1);
            if (clusters is { } substituted)
            {
                while (cluster < substituted.Count &&
                       substituted[cluster].Start < end)
                {
                    var (glyph, at, length) = substituted[cluster];
                    end = Math.Max(end, at + length);
                    glyphs.Add((glyph, null));
                    cluster++;
                }
            }
            else if (metrics.Compositions != null &&
                     metrics.Compose(text[start..end]) is { } composed)
            {
                foreach (var glyph in composed)
                {
                    glyphs.Add((glyph, null));
                }
            }
            else
            {
                foreach (var rune in text.AsSpan(start, end - start).EnumerateRunes())
                {
                    glyphs.Add((metrics.GlyphId(rune.Value), rune.Value));
                }
            }

            pieces.Add(new(end - start, glyphs));
            start = end;
        }

        return pieces;
    }

    /// <summary>
    /// Where each character of a run starts, as <see cref="PlacedRun.GlyphX"/> says it: that, where the run
    /// has it, else at the advances the run was measured by, which is how the painters draw it. Null for a
    /// run whose font does not resolve.
    /// </summary>
    internal IReadOnlyList<float>? CharacterX(PlacedRun run) =>
        CharacterX(run.Text, run.Properties, run.GlyphX, run.Glyphs);

    IReadOnlyList<float>? CharacterX(string text, RunProperties properties, IReadOnlyList<float>? glyphX, IReadOnlyList<GlyphCluster>? clusters)
    {
        if (PlacedRun.Positions(glyphX, text) is { } drawn)
        {
            return drawn;
        }

        if (resolveFont(properties.FontFamily, properties.Bold, properties.Italic) is not {UnitsPerEm: > 0} metrics)
        {
            return null;
        }

        var pointsPerUnit = VerticalRunPosition.RenderSizePoints(properties) * fontWidthScale / metrics.UnitsPerEm;
        var kerning = Kerning(metrics, properties);
        var pieces = DrawnPieces(metrics, text, clusters);
        var positions = new float[text.Length];
        var character = 0;
        var pen = 0.0;
        for (var index = 0; index < pieces.Count; index++)
        {
            var (length, glyphs) = pieces[index];
            Array.Fill(positions, (float) pen, character, length);
            character += length;
            var units = 0L;
            foreach (var (glyph, _) in glyphs)
            {
                units += metrics.GlyphAdvanceUnits(glyph);
            }

            if (kerning != null &&
                index + 1 < pieces.Count)
            {
                units += kerning.KernUnits(glyphs[^1].Glyph, pieces[index + 1].Glyphs[0].Glyph);
            }

            pen += units * pointsPerUnit + properties.CharacterSpacingPoints;
        }

        return positions;
    }

    // Length: of the run's text, in UTF-16. Character: the one a glyph is drawn for, null for a glyph the
    // font put together.
    readonly record struct DrawnPiece(int Length, List<(ushort Glyph, int? Character)> Glyphs);

    // Narrows a run drawn at Word's pen positions by the points its line gave back, out of its spaces as
    // Word narrows them (DrawAtWordPixels), or out of every glyph alike where the run has no space. The
    // characters one glyph draws stay together.
    static void GiveBack(float[] positions, string text, double points)
    {
        if (points <= 0.0001)
        {
            return;
        }

        var spaces = text.Count(_ => _ == ' ');
        var taken = 0.0;
        var pending = 0.0;
        var previous = float.NaN;
        for (var index = 0; index < positions.Length; index++)
        {
            if (positions[index] != previous)
            {
                taken += pending;
                pending = 0;
                previous = positions[index];
            }

            positions[index] -= (float) taken;
            if (spaces == 0)
            {
                pending += points / positions.Length;
            }
            else if (text[index] == ' ')
            {
                taken += points / spaces;
            }
        }
    }

    // At a space Word brings its drawn pen up to the linear position the line was laid out on once it
    // trails that by more than 0.6px, to the whole pixel: the pen goes to floor(linear + 0.4)
    // (DrawAtWordPixels).
    const double spaceCatchUpPixels = 0.4;

    // A runless paragraph that exists only to carry a section break's sectPr contributes its spacing but
    // no line box (ParagraphElement.IsSectionBreakMark). Not keyed on IsAnchorOnlyMark: Word gives a
    // paragraph holding only behind-text art its line, and the art's placement depends on it.
    static bool TakesNoLine(ParagraphElement paragraph) =>
        paragraph is {IsSectionBreakMark: true, Runs.Count: 0};

    float MarkPitch(ParagraphElement paragraph)
    {
        var mark = MarkProperties(paragraph);
        var metrics = resolveFont(mark.FontFamily, mark.Bold, mark.Italic);
        if (metrics == null)
        {
            return 0;
        }

        // A shadowed mark takes its shadow's room as a shadowed run does (ShadowReach): menus/09's
        // empty Title paragraphs beside its "Menu" set the row 2.1pt deeper in Word.
        return RunPitch(metrics, mark) + ShadowReach(mark);
    }

    // The font that sizes a paragraph's mark line. Word sizes a blank line by the mark's own run
    // properties (w:rPr on w:pPr), so they win even over a leading run (resumes/11 parks an empty 11pt
    // run over an 8pt mark). A leading run stands in only when the mark carries no rPr. With neither, a
    // bare ParagraphMarkFontSizePoints still sizes the mark (cards/05's header's empty 2pt-mark paragraph).
    static RunProperties MarkProperties(ParagraphElement paragraph)
    {
        if (paragraph.Properties.ParagraphMarkRunProperties is { } markProperties)
        {
            return markProperties;
        }

        if (paragraph.Runs.Count > 0)
        {
            return paragraph.Runs[0].Properties;
        }

        // Neither: whatever the mark's size and face resolved to. The FACE matters as much as the size,
        // since an auto line box comes straight from the font's metrics.
        var markSize = paragraph.Properties.ParagraphMarkFontSizePoints;
        var markFamily = paragraph.Properties.ParagraphMarkFontFamily;
        var markShadow = paragraph.Properties.ParagraphMarkShadow;
        if (markSize is { } size)
        {
            if (markFamily == null)
            {
                return new()
                {
                    FontSizePoints = size,
                    Shadow = markShadow
                };
            }

            return new()
            {
                FontSizePoints = size,
                FontFamily = markFamily,
                Shadow = markShadow
            };
        }

        if (markFamily == null)
        {
            return new()
            {
                Shadow = markShadow
            };
        }

        return new()
        {
            FontFamily = markFamily,
            Shadow = markShadow
        };
    }

    // Splits text into maximal runs of spaces vs non-spaces (U+0020, the inter-word break, and the
    // ideographic space, each of which is one by itself), then splits each non-space run AFTER every
    // internal hyphen, matching CanonicalTextMeasurer.WrapLines. The pieces after a hyphen carry
    // BreaksBefore so the wrap may start a line at one. Ideographs are pieces of their own, and what may
    // start a line beside one is for BreakBesideIdeographs to say.
    static IEnumerable<(string Text, bool IsSpace, bool BreaksBefore)> TokenizeText(string text, EastAsianLayout layout)
    {
        var start = 0;
        for (var i = 1; i <= text.Length; i++)
        {
            if (i != text.Length &&
                text[start] != EastAsianText.Space &&
                text[i] != EastAsianText.Space &&
                text[i] == ' ' == (text[start] == ' '))
            {
                continue;
            }

            var token = text[start..i];
            if (text[start] is ' ' or EastAsianText.Space)
            {
                yield return (token, true, false);
            }
            else
            {
                var first = true;
                foreach (var piece in CanonicalTextMeasurer.SplitAfterDashes(token))
                {
                    foreach (var letters in EastAsianText.Split(piece, layout))
                    {
                        yield return (letters, false, !first);
                        first = true;
                    }

                    first = false;
                }
            }

            start = i;
        }
    }
}
