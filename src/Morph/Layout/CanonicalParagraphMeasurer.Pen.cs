// Draws a line's runs where Word's pen puts them.
partial class CanonicalParagraphMeasurer
{
    /// <summary>
    /// What moves the pen along a line besides its text, in Word's pixels: a tab, a picture, the room a run's
    /// border takes, the gap beside East Asian text.
    /// </summary>
    /// <param name="Segment">The segment it stands before, or how many there are at the line's end.</param>
    /// <param name="Pixels">How far it moves the pen, but for a tab, which moves it to its stop.</param>
    /// <param name="Linear">How far the line was laid out for it to move, but for a tab: where the line was laid out to stand at it, from its start.</param>
    /// <param name="Tab">What the text after a tab does at the stop; null for what is no tab.</param>
    /// <param name="Stop">Where a tab's stop is, from the line's start.</param>
    readonly record struct PenMove(int Segment, double Pixels, double Linear, TabAlignment? Tab = null, double Stop = 0);

    /// <summary>What a run draws by one glyph or several that stand together, in the pixels of Word's grid.</summary>
    /// <param name="Character">The first character it draws.</param>
    /// <param name="Length">How many it draws.</param>
    /// <param name="Pixels">How wide it is drawn.</param>
    /// <param name="Linear">How wide it is by the font's own advances, which the line was laid out on.</param>
    /// <param name="IsSpace">Whether it is a space.</param>
    readonly record struct PenStep(int Character, int Length, double Pixels, double Linear, bool IsSpace);

    // How far along the pen looks for the text to be, of where it was laid out (Walk)
    const double penShare = 2559d / 2560;

    // How many pixels short of where the text was laid out to be the pen lets a letter end (Walk)
    const double behind = 5.5;

    /// <summary>What a run draws, one glyph after another.</summary>
    /// <param name="Steps">Its glyphs.</param>
    /// <param name="Scale">How wide it is stretched, of 1 (<c>w:w</c>).</param>
    /// <param name="IsFixed">Whether its face is a Latin one whose glyphs are all one width.</param>
    /// <param name="Starts">Where the pen puts each character, from the run's start (Walk).</param>
    sealed record PennedRun(IReadOnlyList<PenStep> Steps, double Scale, bool IsFixed, double[] Starts);

    // Draws a line's runs as wide as Word draws them. Word breaks a line on the font's linear advances but
    // DRAWS each glyph a whole pixel of its 120-dpi grid wide, at the em rounded to a whole pixel (Pen). Each
    // run is drawn as wide as the pen takes it, every glyph where the pen stands when it reaches it
    // (WrapSegment.GlyphX: the pen does not run evenly along a line), and what is after it moves along.
    // Read off Word's XPS, runs of text first on 2026-11-08; tabs and pictures on 2026-12-28, in Arial,
    // Calibri, Times New Roman, Verdana and Century Gothic in modes 12, 14 and 15, all three alike:
    // - Text after a tab to a left or default stop starts on the pixel nearest the stop. A right stop ends its
    //   text there by the width the text is DRAWN at, a centre stop has half that before it, an odd pixel at
    //   the right, and a decimal one what is drawn before the point. None starts its text further left than
    //   the line was laid out to stand.
    // - Text before a left stop that it would run past is narrowed as the end of a line is (Narrow), and stays
    //   past the stop by what is over then. Text before any other stop is held to where it was laid out to be,
    //   whatever room it has, and so is any stretch between two tabs, or a whole line, with nothing in it but
    //   text of Latin faces of one width (Walk).
    // - A picture stands where the line was laid out, on no whole pixel (BuildLineItems), and moves the pen by
    //   its width with what is over a pixel left off: one of 17.3pt, 28.83 pixels, by 28.
    // - A value or a name along a chart's axis, and a name in its legend, is drawn by no pen: each glyph starts
    //   on the pixel nearest to where it was laid out, counted from the line's start (Calibri, Arial, Verdana,
    //   Georgia and Times New Roman at 8 to 14pt: all of 450 glyphs of values, 1,034 of 1,050 in names of
    //   categories and 798 of 810 in a legend). A name turned to run up the page is drawn so too. A chart's
    //   titles and its data labels are drawn as any line is.
    // A justified or squeezed line stays as it is, and so does one with a fraction, or with a phonetic guide
    // beside a tab or a picture. Returns the points the line grew by.
    float DrawAtWordPixels(
        List<WrapSegment> segments,
        IReadOnlyList<LaidOutImage> images,
        List<PenMove>? moves,
        double roomPoints,
        bool isChartLabel = false)
    {
        if (segments.Count == 0 ||
            images.Any(_ => _.Fraction != null))
        {
            return 0;
        }

        // A phonetic guide's base is placed already, under its guide (LayRuby)
        if (moves == null ||
            segments.Any(_ => _.GlyphX != null))
        {
            if (images.Count > 0 ||
                moves?.Any(_ => _.Tab != null) == true)
            {
                return 0;
            }

            moves = Gaps(segments);
        }

        // A phonetic guide's base, a leader and a run whose face is not here are not drawn by the pen (null), and
        // stay as wide as they were laid out
        var runs = segments.Select(Pen).ToArray();
        var starts = new double[segments.Count];
        var widths = segments.Select(_ => _.Width / pixelPoints).ToArray();
        var laidOutEnd = (segments[^1].X + segments[^1].Width) / pixelPoints;
        if (images.Count > 0)
        {
            laidOutEnd = Math.Max(laidOutEnd, Math.Round((images[^1].X + images[^1].BoxWidth) / pixelPoints));
        }

        var pen = 0.0;
        var from = 0;
        var move = 0;
        PenMove? opening = null;
        while (true)
        {
            // From one tab to the next, or to the line's end. A tab's leader is a segment of its own before it.
            var until = move;
            while (until < moves.Count &&
                   moves[until].Tab == null)
            {
                until++;
            }

            PenMove? closing = until < moves.Count ? moves[until] : null;
            var to = closing?.Segment ?? segments.Count;
            var leader = to > from && segments[to - 1].Leader != TabLeader.None ? to - 1 : -1;
            var textEnd = leader < 0 ? to : leader;
            var between = moves[move..until];
            var linear = opening is { Tab: TabAlignment.Left } left ? left.Stop - Whole(left.Stop) : 0;
            var isHeld = closing is { Tab: not TabAlignment.Left } ||
                         runs[from..textEnd].All(_ => _ is { IsFixed: true });
            var width = Walk(from, textEnd, between, linear, isHeld ? null : 0);
            var start = opening switch
            {
                null => 0,
                { Tab: TabAlignment.Left } tab => Whole(tab.Stop),
                { } tab => Math.Max(Whole(tab.Linear), Whole(tab.Stop) - tab.Tab switch
                {
                    TabAlignment.Center => Math.Floor(width / 2),
                    TabAlignment.Decimal => ToPoint(from, textEnd) ?? width,
                    _ => width
                })
            };
            if (opening != null &&
                from > 0 &&
                segments[from - 1].Leader != TabLeader.None)
            {
                widths[from - 1] = Math.Max(0, start - pen);
            }

            if (closing is { Tab: TabAlignment.Left } stop &&
                !isHeld)
            {
                width = Narrow(from, textEnd, between, linear, width, Whole(stop.Stop) - start);
            }
            else if (!isChartLabel &&
                     closing == null &&
                     opening is null or { Tab: TabAlignment.Left })
            {
                var room = Whole(laidOutEnd + Math.Max(0, roomPoints) / pixelPoints) - start;
                if (!isHeld)
                {
                    width = Narrow(from, textEnd, between, linear, width, room);
                }

                width -= Squeeze(from, textEnd, width - room);
            }

            for (var index = from; index < textEnd; index++)
            {
                starts[index] += start;
            }

            pen = start + width;
            if (leader >= 0)
            {
                starts[leader] = pen;
            }

            if (closing == null)
            {
                break;
            }

            (from, move, opening) = (to, until + 1, closing);
        }

        for (var index = 0; index < segments.Count; index++)
        {
            segments[index] = segments[index] with
            {
                X = (float) (starts[index] * pixelPoints),
                Width = (float) (widths[index] * pixelPoints)
            };
            if (runs[index] is { } run)
            {
                segments[index] = segments[index] with
                {
                    // The painters stretch the canvas about the start of a run of w:w, its positions with it
                    GlyphX = [.. run.Starts.Select(_ => (float) (_ * pixelPoints / run.Scale))],
                    Properties = Stretched(segments[index].Properties, run.Scale * 100)
                };
            }
        }

        return (float) ((pen - laidOutEnd) * pixelPoints);

        // Half a pixel is a whole one, whatever became of it on the way here from twips
        static double Whole(double pixels) =>
            Math.Floor(pixels + 0.501);

        // Takes the pen along a stretch of the line, from nought, and returns where it ends. Word looks how far
        // the pen stands from the pixel nearest to where the line was laid out to be, by widths a 2,560th
        // narrower than those it was laid out with:
        // - After a space the pen is brought up to that pixel, if it is behind it.
        // - A letter is widened by what it would end more than five and a half pixels behind, and by one more
        //   where the letter after it still would: in stretched text (w:w), whose drawn widths fall far enough
        //   short (all but 47 of 14,877 glyphs of 8 faces at 40 to 200%, against 180 without; 5.45 and 5.55
        //   leave 56 and 53).
        // - It is taken back only while the stretch has pixels to give back (excess): after a space to that
        //   pixel, by no more than two of the space's pixels in five (2 of 5, 1 of 4); and after anything else
        //   to three pixels past it. A space after a glyph taken back so is taken to two past it.
        // Read off Word's XPS (Word 16, 2026-12-28), modes 12 and 15 alike, 11 faces at 8 to 12pt in 18 measures:
        // of the lines with room, every one of 16,528 spaces and 75,529 other glyphs is where this has it, and
        // any factor under 1 from 0.0003877 to 0.0003916 does as well; with none, 48 of the spaces are not.
        //
        // Text that is held (null) keeps to where it was laid out to be instead: a glyph, a space like any other,
        // gives the pixels, or is given them, that keep the one after it from ending more than a pixel and a
        // half from its place, and the last one ends on the pixel nearest its own. (All of 5,346 glyphs of 9 faces at 8 to 12pt before a right or a centre stop, and
        // of 5 Latin faces of one width on any line. An East Asian one is walked, as MS Gothic, and a line of
        // Consolas with as much as a space of Arial in it.)
        double Walk(int first, int end, List<PenMove> between, double linear, double? excess)
        {
            var position = 0.0;
            var free = 0.0;
            var isMoved = false;
            var at = 0;
            for (var index = first; index <= end; index++)
            {
                while (at < between.Count &&
                       (between[at].Segment <= index || index == end))
                {
                    position += between[at].Pixels;
                    free += between[at].Pixels;
                    linear += between[at].Linear;
                    at++;
                }

                if (index == end)
                {
                    break;
                }

                starts[index] = position;
                if (runs[index] is not { } run)
                {
                    position += widths[index];
                    free += widths[index];
                    linear += widths[index];
                    continue;
                }

                for (var number = 0; number < run.Steps.Count; number++)
                {
                    var step = run.Steps[number];
                    Array.Fill(run.Starts, position - starts[index], step.Character, step.Length);
                    linear += step.Linear;
                    if (isChartLabel)
                    {
                        position = Math.Floor(linear + 0.5);
                        continue;
                    }

                    var next = number + 1 < run.Steps.Count ? run.Steps[number + 1] : FirstStep(index + 1);
                    var ahead = position + step.Pixels + (next?.Pixels ?? 0) - (linear + (next?.Linear ?? 0)) * penShare;
                    if (excess == null)
                    {
                        position += step.Pixels - Math.Sign(ahead) * Math.Max(0, Math.Ceiling(Math.Abs(ahead) - (next == null ? 0.5 : 1.5)));
                        continue;
                    }

                    var nearest = Math.Floor(linear * penShare + 0.5);
                    var pixels = step.Pixels;
                    if (!step.IsSpace)
                    {
                        pixels += Math.Max(0, Math.Ceiling(linear * penShare - position - pixels - behind));
                        if (next is { IsSpace: false } &&
                            step.Pixels - pixels - ahead > behind)
                        {
                            pixels++;
                        }
                    }

                    var unmoved = position + pixels;
                    position = unmoved;
                    free += pixels;
                    if (step.IsSpace)
                    {
                        position = Math.Max(position, nearest);
                        free = Math.Max(free, nearest);
                    }

                    if (excess > free - position)
                    {
                        var (past, most) = (step.IsSpace, isMoved) switch
                        {
                            (false, _) => (3, step.Pixels),
                            (true, true) => (2, Math.Floor(step.Pixels * 0.4)),
                            _ => (0, Math.Floor(step.Pixels * 0.4))
                        };
                        position = Math.Max(Math.Min(position, nearest + past), unmoved - most);
                    }

                    isMoved = !step.IsSpace && position < unmoved;
                }

                widths[index] = position - starts[index];
            }

            return position;

            // What the run at an index draws first, where nothing but text goes before it in the stretch
            PenStep? FirstStep(int index) =>
                index < end &&
                (at >= between.Count || between[at].Segment > index) &&
                runs[index] is { Steps: [var first, ..] }
                    ? first
                    : null;
        }

        double Narrow(int first, int end, List<PenMove> between, double linear, double width, double room) =>
            width > room ? Walk(first, end, between, linear, width - room) : width;

        // What a line is over its measure when its spaces have given what they may comes out of its last glyphs
        // but one, a pixel each. Returns what they gave.
        double Squeeze(int first, int end, double excess)
        {
            var glyphs = new List<(int Segment, int After)>();
            for (var index = first; index < end; index++)
            {
                if (runs[index] is { } run)
                {
                    glyphs.AddRange(run.Steps.Where(_ => !_.IsSpace).Select(_ => (index, _.Character + _.Length)));
                }
            }

            var given = Math.Min((int) Math.Ceiling(excess - 0.5), glyphs.Count - 1);
            if (given <= 0)
            {
                return 0;
            }

            foreach (var (segment, after) in glyphs[^(given + 1)..^1])
            {
                var positions = runs[segment]!.Starts;
                for (var character = after; character < positions.Length; character++)
                {
                    positions[character]--;
                }

                widths[segment]--;
                for (var index = segment + 1; index < end; index++)
                {
                    starts[index]--;
                }
            }

            return given;
        }

        // How far into a stretch its first point stands, or null where there is none
        double? ToPoint(int first, int end)
        {
            for (var index = first; index < end; index++)
            {
                var point = segments[index].Text.IndexOf('.');
                if (point >= 0 &&
                    runs[index] is { } run)
                {
                    return starts[index] + run.Starts[point];
                }
            }

            return null;
        }
    }

    // The gaps of a line laid out without a tab or a picture
    static List<PenMove> Gaps(List<WrapSegment> segments)
    {
        var gaps = new List<PenMove>();
        var end = 0.0;
        for (var index = 0; index < segments.Count; index++)
        {
            var gap = Math.Round((segments[index].X - end) / pixelPoints, 3);
            if (gap != 0)
            {
                gaps.Add(new(index, gap, gap));
            }

            end = segments[index].X + segments[index].Width;
        }

        return gaps;
    }

    // Where Word's pen puts the characters of a run. Read off Word's XPS (Word 16, 2026-11-08 and 2026-12-28).
    // - A glyph is as wide as DirectWrite hints it for GDI at the whole-pixel em (NaturalWidths), in every
    //   compatibility mode: 2,923 of 2,924 glyphs of 78 faces in each of modes 12, 14 and 15. A face its font
    //   does not fit to the grid has its scaled advance rounded up from 30/64px. A glyph of the bold simulation
    //   is a pixel wider.
    // - Of a run that kerns, the pair's kern is rounded to a whole pixel at the size as written and added to
    //   that, but for a mode 15 run set by its font's OpenType tables (IsDrawnAtHintedWidths): there kern and
    //   plain advance are added up and the sum rounded to the nearest pixel (12,540 of 12,540 glyphs of 22
    //   faces at 8 to 14pt).
    // - A run of w:w is stretched by a scale of its own (DrawnScale), and each glyph's pixels with it, rounded
    //   up from 30/64. Its kern and tracking are added unstretched, or, by the OpenType tables, the kern before
    //   the rounding.
    // - Where the text was laid out to be, which the pen is held to (Walk), is kerned where the run kerns, and
    //   without the bold simulation's pixel, which nothing is laid out with. An advance stretched by w:w has
    //   what is over a font unit left off (3,292 of 3,437 spaces, against 3,165 by the advance as it comes).
    PennedRun? Pen(WrapSegment segment)
    {
        var properties = segment.Properties;
        // A face that stands in for one not here (business-plans/15's Univers, measured on Tahoma) has its own
        // pixels, not the missing face's, and spread its letters apart: it is drawn as laid out.
        var metrics = resolveFont(properties.FontFamily, properties.Bold, properties.Italic);
        if (segment.GlyphX != null ||
            segment.Leader != TabLeader.None ||
            metrics is not {UnitsPerEm: > 0} ||
            ownsFace?.Invoke(properties.FontFamily) == false)
        {
            return null;
        }

        var text = segment.Text;
        var sizePoints = VerticalRunPosition.RenderSizePoints(properties);
        var ppem = CanonicalTextMeasurer.DrawnPixels(sizePoints);
        var em = CanonicalTextMeasurer.EmPixels(sizePoints);
        var percent = properties.CharacterScalePercent;
        var scale = DrawnScale(metrics, ppem, percent);
        // w:spacing tracking is drawn as a whole number of Word's pixels on every glyph, its own amount
        // rounded half away from zero (_probe_track, 2026-11-28, Century Gothic 10pt): 0.1 and 0.2pt add
        // nothing, 0.3pt (half a pixel) adds 1px, as do 0.4, 0.5 and 0.7pt, 1pt adds 2 and 2pt 3, and -0.3pt
        // takes 1 away. A line it draws past its measure gives the excess back out of its spaces:
        // agendas-minutes/07's 0.3pt body text runs to the margin, where adding the tracking unrounded left
        // its lines up to 56px short of Word's. Compatibility mode 15 draws it the same (_probe_track15).
        var linearTracking = properties.CharacterSpacingPoints * CanonicalTextMeasurer.ReferenceDpi / 72;
        var tracking = (long) Math.Round(linearTracking, MidpointRounding.AwayFromZero);
        var emboldened = properties.SyntheticBold == SyntheticBold.Simulated ? 1 : 0;
        var pieces = DrawnPieces(metrics, text, segment.Glyphs);
        var kerning = Kerning(metrics, properties);
        var joinsKern = squeezeJustifiedLines && !IsDrawnAtHintedWidths(properties, kerning);
        var steps = new List<PenStep>(pieces.Count);
        var characters = 0;
        for (var position = 0; position < pieces.Count; position++)
        {
            var piece = pieces[position];

            // The kern between the piece's last glyph and the next one's first
            var kern = kerning != null && position + 1 < pieces.Count
                ? kerning.KernUnits(piece.Glyphs[^1].Glyph, pieces[position + 1].Glyphs[0].Glyph)
                : 0;
            var glyphs = piece.Glyphs.Count;
            var units = kern * percent / 100;
            var pixels = 0L;
            for (var index = 0; index < glyphs; index++)
            {
                var (glyph, character) = piece.Glyphs[index];
                var advance = metrics.GlyphAdvanceUnits(glyph);
                units += percent == 100 ? advance : Math.Floor(advance * percent / 100);
                if (joinsKern)
                {
                    // The kern belongs to the piece's last glyph, the one before the next piece.
                    var withKern = advance + (index == glyphs - 1 ? kern : 0);
                    pixels += (long) Math.Floor(withKern * ppem * scale / metrics.UnitsPerEm + 0.5);
                    continue;
                }

                var scaled = (long) Math.Round((double) advance * ppem * 64 / metrics.UnitsPerEm, MidpointRounding.AwayFromZero);
                var hinted = NaturalWidths.Pixels(metrics.NaturalWidths, scaled, ppem, character) + (index == 0 ? emboldened : 0);
                pixels += scale == 1 ? hinted : (long) Math.Floor((hinted * scale * 64 + 34) / 64);
            }

            if (!joinsKern)
            {
                pixels += (long) Math.Round(kern * em / metrics.UnitsPerEm, MidpointRounding.AwayFromZero);
            }

            steps.Add(new(
                characters,
                piece.Length,
                pixels + tracking,
                units * em / metrics.UnitsPerEm + linearTracking,
                piece.Length == 1 && text[characters] == ' '));
            characters += piece.Length;
        }

        return new(steps, scale, metrics.Kind == FontKind.Fixed, new double[text.Length]);
    }

    // How wide a run of w:w is drawn, of 1: Word asks for the font that much wider by the width of its average
    // character (OS/2.xAvgCharWidth) in whole pixels, so what it gets is that width with what is over a pixel
    // left off. Calibri's average character is 10px at 12pt, and any w:w from 101 to 109 draws nothing wider;
    // 110 to 119 is 11 tenths. Read off the matrices of Word's XPS (Word 16, 2026-12-28): 8 faces at 9 to 24pt
    // and 40 to 200%, all 440 in modes 12 and 15 alike.
    static double DrawnScale(FontMetrics metrics, int ppem, double percent)
    {
        if (percent == 100)
        {
            return 1;
        }

        var average = Math.Round((double) metrics.AverageAdvance * ppem / metrics.UnitsPerEm, MidpointRounding.AwayFromZero);
        return average < 1 ? percent / 100 : Math.Max(1, Math.Floor(average * percent / 100)) / average;
    }

    static RunProperties Stretched(RunProperties properties, double percent)
    {
        if (properties.CharacterScalePercent == percent)
        {
            return properties;
        }

        return properties with
        {
            CharacterScalePercent = percent
        };
    }
}
