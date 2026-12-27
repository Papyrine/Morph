/// <summary>
/// Paints a backend-independent <see cref="LaidOutDocument"/> to PNG bitmaps — the ImageSharp analogue of
/// <c>SkiaPainter</c> (docs/layout-engine.md, step 6). A pure draw pass over the tree the
/// <c>Fragmenter</c> produced. ImageSharp records draw ops onto a deferred <see cref="DrawingCanvas"/> per
/// page and flushes them when the canvas is disposed, then encodes the page image to PNG. The tree is in points
/// and ImageSharp draws in pixels, so every coordinate scales by <see cref="RenderContextBase.PointsToPixels"/>;
/// text is drawn with its alphabetic baseline at the engine's <c>PlacedLine.Baseline</c>, like the other painters.
///
/// <para>Covers the block/table/column subset: paragraph text with its run decorations, tables, paragraph
/// shading and borders, inline images (crop/rotation/flip baked by the context), tab leaders, and floating
/// shapes (solid, gradient, pattern or outline fill, freeform or preset). Deferred: cell-anchored image-fill shapes
/// (a body one is routed to a PlacedImage and draws) and per-glyph advances.</para>
/// </summary>
static class ImageSharpPainter
{
    public static void Paint(LaidOutDocument document, ImageSharpRenderContext context, PageCrop crop, Action<Action<Stream>> pageCallback)
    {
        foreach (var laidOutPage in document.Pages)
        {
            PaintPage(laidOutPage, context, crop, pageCallback);
        }
    }

    // One page, drawn and encoded — see SkiaPainter.PaintPage.
    public static void PaintPage(LaidOutPage laidOutPage, ImageSharpRenderContext context, PageCrop crop, Action<Action<Stream>> pageCallback)
    {
        var settings = laidOutPage.Settings;
        var (pageWidth, pageHeight) = context.PagePixels(settings);
        var background = settings.BackgroundColorHex;
        var backgroundColor = string.IsNullOrEmpty(background) ? Color.White : ImageSharpRenderContext.ParseColor(background);

        // An opaque background is what the image starts as, rather than a rectangle filled over a blank
        // one: the pixels are the same, and filling the whole page through the canvas cost ~270 ms a page
        // on the WebAssembly runtime the viewer paints in. A translucent one is blended as before.
        var backgroundPixel = backgroundColor.ToPixel<Rgba32>();
        var opaque = backgroundPixel.A == byte.MaxValue;
        using var image = opaque ? new Image<Rgba32>(pageWidth, pageHeight, backgroundPixel) : new Image<Rgba32>(pageWidth, pageHeight);
        using (var canvas = image.Frames.RootFrame.CreateCanvas(Configuration.Default, new()))
        {
            if (!opaque)
            {
                canvas.Fill(context.GetBrush(backgroundColor), new RectangleF(0, 0, pageWidth, pageHeight));
            }

            // Word prints a page one pixel of its 120-dpi grid larger each way than the paper
            // (PageStretch, SkiaPainter.PaintPage).
            context.Stretch = PageStretch.Of(settings, context.Compatibility);
            context.Transform = Matrix3x2.CreateScale(context.Stretch.X, context.Stretch.Y);
            canvas.Save(
                new()
                {
                    Transform = new(context.Transform)
                });

            foreach (var item in laidOutPage.Items)
            {
                PaintItem(context, canvas, item);
            }

            // Decorative page borders (w:pgBorders) frame every page, over the content (Word's
            // default zOrder is front). Geometry is shared via PageBorders.EdgeRect.
            if (settings.PageBorders is {HasAnyBorder: true} pageBorders)
            {
                var (borderX, borderY, borderWidth, borderHeight) = pageBorders.EdgeRect(settings);
                PaintEdges(context, canvas, borderX, borderY, borderWidth, borderHeight, pageBorders.Edges, BorderStroke.Scope.Page);
            }

            canvas.Restore();
            context.Transform = Matrix3x2.Identity;
        }

        // Cropping the finished image rather than translating the canvas — see SkiaPainter.Encode
        // for why both painters do it this way. It has to follow the canvas's disposal above,
        // since that is what flushes the deferred draw ops into the image.
        var rect = context.PageRect(settings, crop);
        if (rect is not {X: 0, Y: 0} || rect.Width != pageWidth || rect.Height != pageHeight)
        {
            image.Mutate(_ => _.Crop(new(rect.X, rect.Y, rect.Width, rect.Height)));
        }

        // PngWriter picks the smallest PNG form the page's pixels allow (see SkiaPainter.Write).
        var pixels = new byte[image.Width * image.Height * 4];
        image.CopyPixelDataTo(pixels);
        pageCallback(_ => PngWriter.Write(_, pixels, image.Width, image.Height, image.Width * 4));
    }

    static float P(ImageSharpRenderContext context, double points) => context.PointsToPixels((float) points);

    public static void PaintItem(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedItem item)
    {
        switch (item)
        {
            case PlacedLine line:
                PaintLine(context, canvas, line);
                break;
            case PlacedTableRow row:
                PaintTableRow(context, canvas, row);
                break;
            case PlacedImage image:
                PaintPicture(context, canvas, image);
                break;
            case PlacedShape shape:
            {
                var previous = Unstretch(context, canvas);
                PaintShape(context, canvas, shape);
                Restore(context, canvas, previous);
                break;
            }
            case PlacedWordArt wordArt:
            {
                var previous = Unstretch(context, canvas);
                PaintWordArt(context, canvas, wordArt);
                Restore(context, canvas, previous);
                break;
            }
            case PlacedShading shading:
                Fill(context, canvas, shading.X, shading.Y, shading.Width, shading.Height, shading.ColorHex);
                break;
            case PlacedBorder border:
                PaintEdges(context, canvas, border.X, border.Y, border.Width, border.Height, border.Borders);
                break;
            case PlacedRotatedGroup group:
                PaintRotatedGroup(context, canvas, group);
                break;
            case PlacedClipGroup clip:
                PaintClipGroup(context, canvas, clip);
                break;
            case PlacedScaledGroup scaled:
                PaintScaledGroup(context, canvas, scaled);
                break;
        }
    }

    // See SkiaPainter.PaintScaledGroup. Drawn at full size on an image of its own and that image shrunk
    // onto the page, rather than through a transform: DrawingCanvas.Save(DrawingOptions) replaces the
    // transform rather than composing it (PaintRotatedGroup), so every rotated picture, shape and text
    // box inside the group would lose the scale.
    static void PaintScaledGroup(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedScaledGroup group)
    {
        var width = (int) Math.Ceiling(P(context, group.Width / group.Scale));
        var height = (int) Math.Ceiling(P(context, group.Height / group.Scale));
        using var full = new Image<Rgba32>(width, height);
        using (var inner = full.Frames.RootFrame.CreateCanvas(Configuration.Default, new()))
        {
            foreach (var item in group.Items)
            {
                PaintItem(context, inner, item);
            }
        }

        // Shrinking it is the canvas's own work, done as the call is made, so the image can go with it
        // (CanvasDrawingExtensions.DrawImage).
        canvas.DrawImage(
            full,
            new(0, 0, width, height),
            new(
                P(context, group.X),
                P(context, group.Y),
                width * group.Scale,
                height * group.Scale));
    }

    // See SkiaPainter.PaintClipGroup.
    static void PaintClipGroup(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedClipGroup clip)
    {
        canvas.Save();
        IPath outline = new RectanglePolygon(P(context, clip.X), P(context, clip.Y), P(context, clip.Width), P(context, clip.Height));
        if (clip.Figures is { } figures)
        {
            outline = new ComplexPolygon([.. figures.Select(IPath (figure) => new Polygon(new LinearLineSegment([.. figure.Select(_ => new PointF(P(context, clip.X + _.X), P(context, clip.Y + _.Y)))])))]);
        }

        canvas.Clip(outline);
        foreach (var item in clip.Items)
        {
            PaintItem(context, canvas, item);
        }

        canvas.Restore();
    }

    // See SkiaPainter.PaintRotatedGroup. The turn is composed with the transform in force (Push), since
    // DrawingCanvas.Save(DrawingOptions) replaces rather than composes it.
    static void PaintRotatedGroup(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedRotatedGroup group)
    {
        var middle = new Vector2(P(context, group.X + group.Width / 2), P(context, group.Y + group.Height / 2));
        var mirrored = Matrix3x2.CreateScale(group.FlipHorizontal ? -1 : 1, group.FlipVertical ? -1 : 1, middle);
        var previous = Push(context, canvas, mirrored * Rotation(group.RotationDegrees, middle.X, middle.Y));
        foreach (var item in group.Items)
        {
            PaintItem(context, canvas, item);
        }

        Restore(context, canvas, previous);
    }

    static void Fill(ImageSharpRenderContext context, DrawingCanvas canvas, double x, double y, double width, double height, string? colorHex) =>
        canvas.Fill(context.GetBrush(ImageSharpRenderContext.ParseColor(colorHex)), new RectangleF(P(context, x), P(context, y), P(context, width), P(context, height)));

    static void PaintLine(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedLine line)
    {
        // A revised line gets Word's change bar — see SkiaPainter.PaintLine.
        if (line.ChangeBar is var (barTop, barBottom))
        {
            var barX = P(context, context.PageSettings.MarginLeft / 2);
            canvas.DrawLine(context.GetPen(Color.Black, P(context, 0.75)), new PointF(barX, P(context, barTop)), new PointF(barX, P(context, barBottom)));
        }

        PaintLineContent(context, canvas, line);
    }

    static void PaintLineContent(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedLine line)
    {
        var ascent = line.Baseline - line.Y;
        for (var runIndex = 0; runIndex < line.Runs.Count; runIndex++)
        {
            var run = line.Runs[runIndex];
            if (run.Leader != TabLeader.None)
            {
                DrawLeader(context, canvas, run, line.Baseline);
                continue;
            }

            if (string.IsNullOrEmpty(run.Text))
            {
                continue;
            }

            var properties = run.Properties;
            var color = ImageSharpRenderContext.ParseColor(properties.ColorHex);

            if (!string.IsNullOrEmpty(properties.BackgroundColorHex))
            {
                Fill(context, canvas, run.X, line.Y, run.Width, line.Height, properties.BackgroundColorHex);
            }

            // A superscript or subscript sits off the line baseline by its shift (VerticalRunPosition).
            var baseline = line.Baseline - run.BaselineShift;
            DrawTracked(context, canvas, run, baseline);

            if (properties.Underline ||
                properties.Strikethrough ||
                properties.DoubleStrikethrough)
            {
                PaintDecorations(context, canvas, run, properties, color, baseline, ascent);
            }

            // w:bdr — see SkiaPainter.PaintLine.
            if (properties.Border is { } runBorder &&
                BorderStroke.Draws(runBorder) &&
                BorderStroke.RunBorderSpan(line.Runs, runIndex) is var (spanX, spanWidth))
            {
                var (boxX, boxY, boxWidth, boxHeight) = BorderStroke.RunBorderBox(runBorder, spanX, spanWidth, line.Y, line.Height, BorderStroke.LinePad(line.Runs), !run.BorderInside);
                PaintEdges(context, canvas, boxX, boxY, boxWidth, boxHeight, CellBorders.Uniform(runBorder));
            }
        }

        foreach (var image in line.Images)
        {
            PaintPicture(context, canvas, image);
        }
    }

    // A picture, or the items painted for one (see SkiaPainter.PaintPicture).
    static void PaintPicture(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedImage image)
    {
        if ((image.Composed ?? context.SoftPictures.Drawn(image)) is { } items)
        {
            foreach (var item in items)
            {
                PaintItem(context, canvas, item);
            }

            return;
        }

        var previous = Unstretch(context, canvas);
        PaintImage(context, canvas, image);
        Restore(context, canvas, previous);
    }

    // Word leaves pictures, shapes and WordArt out of the page's stretch (PageStretch,
    // SkiaPainter.Unstretch): the inverse scale about the page's corner, composed under whatever
    // transform is in force. Returns that transform, for Restore.
    static Matrix3x2 Unstretch(ImageSharpRenderContext context, DrawingCanvas canvas)
    {
        var (x, y) = PageStretch.Unstretched(context.Stretch);
        return Push(context, canvas, Matrix3x2.CreateScale(x, y));
    }

    // Draws under `local` followed by the transform in force, and makes that the transform in force. What
    // changes only the rule a path is filled by comes here too, since options saved without the transform
    // take it off.
    static Matrix3x2 Push(ImageSharpRenderContext context, DrawingCanvas canvas, Matrix3x2 local, IntersectionRule rule = IntersectionRule.NonZero)
    {
        var previous = context.Transform;
        context.Transform = local * previous;
        canvas.Save(
            new()
            {
                Transform = new(context.Transform),
                IntersectionRule = rule
            });
        return previous;
    }

    static void Restore(ImageSharpRenderContext context, DrawingCanvas canvas, Matrix3x2 previous)
    {
        canvas.Restore();
        context.Transform = previous;
    }

    // The run's underline and strike rules — see SkiaPainter.PaintDecorations.
    static void PaintDecorations(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedRun run, RunProperties properties, Color color, float baseline, float ascent)
    {
        var underlineColor = properties.UnderlineColorHex == null
            ? color
            : ImageSharpRenderContext.ParseColor(properties.UnderlineColorHex);
        var rules = new List<TextDecorations.Rule>();
        var waves = new List<TextDecorations.Wave>();
        TextDecorations.Collect(properties, run.Text, run.X, run.Width, baseline, ascent, _ => run.PrefixWidth(_, prefix => MeasurePrefix(context, properties, prefix)), rules, waves, run.Strike);
        foreach (var rule in rules)
        {
            var y = P(context, rule.Y);
            canvas.DrawLine(RulePen(rule.IsStrike, rule.Box, rule.Thickness), new PointF(P(context, rule.X0), y), new PointF(P(context, rule.X1), y));
        }

        foreach (var wave in waves)
        {
            var points = new PointF[wave.Points.Count];
            for (var index = 0; index < points.Length; index++)
            {
                points[index] = new(P(context, wave.Points[index].X), P(context, wave.Points[index].Y));
            }

            canvas.DrawLine(RulePen(false, wave.Box, wave.Thickness), points);
        }

        Pen RulePen(bool strike, (float X, float Y, float Width, float Height) box, float thickness) =>
            GradientPlacement.OfRule(TextDecorations.Gradient(properties, strike), P(context, box.X), P(context, box.Y), P(context, box.Width), P(context, box.Height)) is { } gradient
                ? Pens.Solid(BuildGradientBrush(gradient), P(context, thickness))
                : context.GetPen(strike ? color : underlineColor, P(context, thickness));
    }

    // The drawn width in points of a prefix of a run's text, as DrawTracked advances it (kerning aside).
    static float MeasurePrefix(ImageSharpRenderContext context, RunProperties properties, string prefix) =>
        (float) (context.MeasureText(context.GetFont(properties), prefix) + properties.CharacterSpacingPoints * prefix.Length);

    // Text is anchored at the engine's baseline (TextBaseline.Alphabetic in Options), as Skia and PDF
    // draw at PlacedLine.Baseline. Anchoring at the top would not do: SixLabors' LineBox placement
    // does not put the baseline at origin + ascender. Per-character tracking mirrors
    // SkiaPainter.DrawTracked, surrogate-safe, and so does a run drawn at Word's pen (PlacedRun.GlyphX):
    // each cluster where the layout put it.
    static void DrawTracked(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedRun run, double baseline)
    {
        var (text, properties, penX) = (run.Text, run.Properties, (double) run.X);
        var positions = PlacedRun.Positions(run.GlyphX, text);
        var font = context.GetFont(positions == null ? properties : PlacedRun.GlyphFont(properties));
        var glyphs = DrawnGlyphs(context, run, font, CanonicalParagraphMeasurer.KerningEnabled(properties));
        var baselineY = P(context, baseline);

        // An italic run whose family bundles no italic face resolved a non-italic style
        // (PickAvailableStyle): Word synthesizes an oblique, so shear the glyphs right about
        // the baseline by the Word-measured skew. Advances are unchanged, matching Word.
        //
        // w:w stretches the run about its own start, glyphs and advances alike (SkiaPainter.PaintLine).
        // The shear and the stretch go in as one matrix, x' = scale * (x - skew * (y - baseline) - penX) + penX,
        // composed with the transform in force (Push).
        var oblique = properties.Italic &&
                      !font.IsItalic;
        var scale = (float) (properties.CharacterScalePercent / 100);
        var transformed = oblique || scale != 1;
        var previous = context.Transform;
        if (transformed)
        {
            var skew = oblique ? (float) FontHelpers.SyntheticItalicSkew : 0;
            var penPixels = P(context, penX);
            previous = Push(context, canvas, new(scale, 0, -scale * skew, 1, scale * skew * baselineY + penPixels * (1 - scale), 0));
        }

        // A bold run in a face that is not bold: the glyphs are filled and their outlines stroked, which
        // thickens every stem by the pen's width (BoldSimulation).
        // The canvas takes a shape's brush along with the shape through its transform, and leaves a glyph's
        // where it is, so a gradient goes in where it stands on the page.
        var brush = run.Gradient(baseline, context.Scale) is { } gradient
            ? BuildGradientBrush(gradient.Transformed(previous))
            : context.GetBrush(ImageSharpRenderContext.ParseColor(properties.ColorHex));
        var pen = properties.SyntheticBold == SyntheticBold.None
            ? null
            : Pens.Solid(brush, P(context, BoldSimulation.StrokeWidthPoints(properties.SyntheticBold, VerticalRunPosition.RenderSizePoints(properties), 72.0 / context.Dpi)));

        // w14:shadow under the glyphs, offset along its direction (TextEffectGeometry). Drawn crisp: a
        // blurred shadow is drawn unblurred here, where SkiaPainter softens it.
        if (TextEffectGeometry.DrawnShadow(properties) is { } shadow)
        {
            var (offsetX, offsetY) = TextEffectGeometry.ShadowOffset(shadow, properties.FontSizePoints);
            var shadowColor = ImageSharpRenderContext.ParseColor(shadow.ColorHex).WithAlpha(TextEffectGeometry.ShadowAlpha(shadow) / 255f);
            Draw(context.GetBrush(shadowColor), null, P(context, penX + offsetX), baselineY + P(context, offsetY));
        }

        // Hollow text (w:outline) has an outline and no fill
        var (drawnOutline, hollow) = TextEffectGeometry.DrawnOutline(properties);
        if (!hollow)
        {
            Draw(brush, pen, P(context, penX), baselineY);
        }

        // w14:textOutline: a stroke centred on the glyph outlines, over the fill.
        if (drawnOutline is { } outline)
        {
            Draw(null, Pens.Solid(ImageSharpRenderContext.ParseColor(outline.ColorHex), P(context, outline.WidthPoints)), P(context, penX), baselineY);
        }

        if (transformed)
        {
            Restore(context, canvas, previous);
        }

        void Draw(Brush? fill, Pen? stroke, float startX, float y)
        {
            if (glyphs != null)
            {
                var ids = new ushort[glyphs.Count];
                var points = new Vector2[glyphs.Count];
                for (var index = 0; index < ids.Length; index++)
                {
                    ids[index] = glyphs[index].Cluster.Glyph;
                    points[index] = new(startX + P(context, glyphs[index].X), y);
                }

                canvas.DrawText(ids, points, new() {Font = font, Dpi = context.Dpi, TextBaseline = TextBaseline.Alphabetic}, fill, stroke);
                return;
            }

            if (positions != null)
            {
                var index = 0;
                while (index < text.Length)
                {
                    var end = PlacedRun.ClusterEnd(positions, text, index);
                    canvas.DrawText(Options(context, font, startX + P(context, positions[index]), y), text.AsSpan(index, end - index), fill, stroke);
                    index = end;
                }

                return;
            }

            if (properties.CharacterSpacingPoints == 0 || text.Length <= 1)
            {
                canvas.DrawText(Options(context, font, startX, y, properties), text.AsSpan(), fill, stroke);
                return;
            }

            var trackingPixels = P(context, properties.CharacterSpacingPoints);
            var x = startX;
            for (var i = 0; i < text.Length; i++)
            {
                var length = char.IsHighSurrogate(text[i]) &&
                             i + 1 < text.Length
                    ? 2
                    : 1;
                var piece = text.AsSpan(i, length);
                canvas.DrawText(Options(context, font, x, y, properties), piece, fill, stroke);
                x += P(context, context.MeasureText(font, piece)) + trackingPixels;
                i += length - 1;
            }
        }
    }

    /// <summary>
    /// The glyphs a run is drawn by where it has some of its own (<see cref="PlacedRun.Glyphs"/>), and each
    /// character's where SixLabors.Fonts would make ligatures the run does not ask for
    /// (<see cref="TextShaping.MakesLigatures"/>). Null for a run whose text it is given to shape.
    /// </summary>
    /// <remarks>
    /// A <paramref name="kerned"/> run is drawn by its characters' glyphs too: SixLabors.Fonts does all that the
    /// font's <c>kern</c> feature holds, and Calibri's lifts every full stop, colon and underscore by 168 of
    /// its 2048 units, where Word kerns the pairs and lifts nothing (<c>FullStopPaintTests</c>).
    /// </remarks>
    internal static IReadOnlyList<(GlyphCluster Cluster, float X)>? DrawnGlyphs(ImageSharpRenderContext context, PlacedRun run, Font font, bool kerned = false)
    {
        var properties = run.Properties;
        if (run.Glyphs == null &&
            run.GlyphX != null)
        {
            return null;
        }

        var metrics = context.LayoutMetrics(properties.FontFamily, properties.Bold, properties.Italic);
        if (metrics == null ||
            (run.Glyphs == null && !kerned && !TextShaping.MakesLigatures(metrics, run.Text)))
        {
            return null;
        }

        return run.DrawnGlyphs(metrics, context.FontWidthScale, _ => font.TryGetGlyphId(new(_), out var glyph) ? glyph : 0, always: true);
    }

    // A run kerns only when its resolved w:kern threshold says so, as the measurer measured it
    // (TextShaping.ResolveKerningMode); a leader glyph stands alone and has nothing to kern, and neither has
    // a cluster drawn at Word's pen (PlacedRun.GlyphX). Kerned all the same, a full stop would be lifted
    // (DrawnGlyphs).
    static RichTextOptions Options(ImageSharpRenderContext context, Font font, float x, float baseline, RunProperties? properties = null) =>
        new(font)
        {
            Dpi = context.Dpi,
            Origin = new PointF(x, baseline),
            TextBaseline = TextBaseline.Alphabetic,
            KerningMode = KerningFor(properties)
        };

    static KerningMode KerningFor(RunProperties? properties)
    {
        if (properties == null)
        {
            return KerningMode.None;
        }

        return TextShaping.ResolveKerningMode(properties);
    }

    static void DrawLeader(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedRun run, double baseline)
    {
        if (run.Width <= 0)
        {
            return;
        }

        var color = ImageSharpRenderContext.ParseColor(run.Properties.ColorHex);
        var fontSize = run.Properties.FontSizePoints;
        var leaderChar = LeaderTiling.Glyph(run.Leader).ToString();
        var font = context.GetFont(run.Properties);
        var pitch = LeaderTiling.PitchPoints(context, run, context.MeasureText(font, leaderChar));
        if (!LeaderTiling.TryGetRange(run.X, run.Width, pitch, context.PageSettings.WidthPoints, out var startX, out var count))
        {
            return;
        }

        if (LeaderTiling.IsRule(run.Leader))
        {
            var underscoreY = P(context, baseline + fontSize * 0.12);
            canvas.DrawLine(context.GetPen(color, P(context, Math.Max(0.5, fontSize / 16))), new PointF(P(context, startX), underscoreY), new PointF(P(context, startX + count * pitch), underscoreY));
            return;
        }

        var brush = context.GetBrush(color);
        var baselineY = P(context, baseline);
        for (var index = 0; index < count; index++)
        {
            canvas.DrawText(Options(context, font, P(context, startX + index * pitch), baselineY), leaderChar.AsSpan(), brush, null);
        }
    }

    // A warped WordArt figure. The warp geometry (text on an arc, envelope, wave) lives in this backend's
    // WordArt rasterizer, which lays the shape out on a page sized to its box and returns a
    // transparent-background PNG — reused verbatim rather than reimplementing the presets. The PNG is the box
    // surrounded by WordArtRasterPage.Padding on every side (several warps draw past the declared box), so the
    // draw origin steps back by that padding, leaving the box region at (X, Y) and letting the overflow spill
    // onto the page. Rasterizing at the render's own DPI keeps the bitmap pixel-aligned with the page. This
    // backend's own rasterizer is used directly — never the reflective factory, which prefers Morph.Skia and
    // would draw Skia's glyphs onto an ImageSharp page.
    static void PaintWordArt(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedWordArt wordArt)
    {
        var options = new WordArtRasterOptions
        {
            Dpi = context.Dpi,
            FontWidthScale = context.FontWidthScale,
            FontFallback = context.FontFallback,
            FontDirectory = context.FontDirectory,
            Deterministic = context.DeterministicRendering
        };

        if (new ImageSharpWordArtRasterizer().Render(wordArt.Visual, options) is not { } png)
        {
            return;
        }

        var pad = WordArtRasterPage.Padding(wordArt.Visual);
        var width = (int) Math.Round(P(context, wordArt.Width + 2 * pad));
        var height = (int) Math.Round(P(context, wordArt.Height + 2 * pad));
        if (context.GetProcessedImage(png, width, height, null, recolor: null, 0) is not { } processed)
        {
            return;
        }

        canvas.DrawImage(
            processed,
            new(
                (int) Math.Round(P(context, wordArt.X - pad)),
                (int) Math.Round(P(context, wordArt.Y - pad))));
    }

    // A pen for a stroke with a preset dash (a:prstDash), or null for a solid stroke. ImageSharp takes
    // the pattern as the format declares it, in multiples of the stroke's width. Typed as Pen because
    // every caller falls back to a SolidPen with ??.
    [SuppressMessage("Performance", "CA1859:Use concrete types when possible for improved performance")]
    static Pen? DashedPen(Color color, float strokeWidth, IReadOnlyList<double>? pattern)
    {
        if (pattern is not {Count: >= 2} || strokeWidth <= 0)
        {
            return null;
        }

        var lengths = new float[pattern.Count];
        for (var index = 0; index < pattern.Count; index++)
        {
            lengths[index] = (float) pattern[index];
        }

        return new PatternPen(new(color, strokeWidth, lengths));
    }

    static void PaintImage(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedImage image)
    {
        if (image.ShapeGroup is { } group)
        {
            PaintInlineGroup(context, canvas, image, group);
            return;
        }

        var width = (int) Math.Round(P(context, image.Width));
        var height = (int) Math.Round(P(context, image.Height));

        // The outline the picture is cut to (see SkiaPainter.PaintImage) is its box's, so one that is cut is
        // turned after it.
        var cut = image.ClipToEllipse || image.ClipSubpaths != null;
        var rotation = cut ? 0 : (float) image.RotationDegrees;
        Image<Rgba32>? processed = null;
        if (image.Vector is { } vector)
        {
            // A picture stored as SVG is rasterised from the drawing the reader made of it, at this
            // box's own size, and its raster fallback is never decoded (see SkiaPainter.PaintImage).
            processed = context.GetVectorImage(vector, width, height, image.Crop, image.Recolor, rotation, image.FlipHorizontal, image.FlipVertical, image.Opacity);
        }
        else if (image.Data is { } data)
        {
            // A tiled fill is composed into a picture of the box's size first (see SkiaPainter.DrawPicture);
            // one too finely tiled to compose falls back to the stretch.
            processed = image.Tile is { } tile &&
                        Math.Abs(rotation) <= 0.01
                ? context.GetTiledImage(data, width, height, tile, image.Width, image.Height, image.Recolor, image.Opacity)
                : null;
            processed ??= context.GetProcessedImage(data, width, height, image.Crop, image.Recolor, rotation, image.FlipHorizontal, image.FlipVertical, image.Opacity);
        }

        if (processed == null)
        {
            return;
        }

        if (cut)
        {
            processed = context.GetClippedImage(processed, image.ClipSubpaths, image.FlipHorizontal, image.FlipVertical, (float) image.RotationDegrees) ?? processed;
        }

        var left = (int) Math.Round(P(context, image.X));
        var top = (int) Math.Round(P(context, image.Y));
        if (Math.Abs(image.RotationDegrees) > 0.01)
        {
            // A turned picture's bitmap is its turned bounds — larger than the box, or at a quarter
            // turn the box with its sides swapped — so it is laid with its centre on the box's, the
            // point the picture turns about. Laid from the box's corner like an unturned one, it sat
            // down and right of its place by half of what the turn added: letters/13's third page
            // lost the whole strip down its left edge, a 612x52pt picture turned 90° whose unturned
            // corner is 280pt left of the page.
            left = (int) Math.Round(P(context, image.X + image.Width / 2) - processed.Width / 2f);
            top = (int) Math.Round(P(context, image.Y + image.Height / 2) - processed.Height / 2f);
        }

        canvas.DrawImage(processed, new(left, top));

        // The picture's a:ln (see SkiaPainter.PaintImageOutline): a band around the box, outside it, or for a
        // bevelled picture centred on its edge or inside it.
        if (image.Outline is { } outline)
        {
            var strokeWidth = P(context, (float) outline.WidthPoints);
            var offset = P(context, (float) outline.PathOffset);
            IPath band = new RectanglePolygon(P(context, image.X) - offset, P(context, image.Y) - offset, P(context, image.Width) + 2 * offset, P(context, image.Height) + 2 * offset);
            if (Math.Abs(image.RotationDegrees) > 0.01)
            {
                band = band.RotateDegree((float) image.RotationDegrees);
            }

            canvas.Draw(context.GetPen(ImageSharpShapeDrawing.ParseColor(outline.ColorHex, outline.Alpha), strokeWidth), band);
        }
    }

    // An inline shape group (a grouped drawing embedded in a run): its child shapes scaled from the group's
    // child coordinate space into the inline box, painted back to front with ImageSharpShapeDrawing's
    // colour/contour/picture helpers. The placed box is already in points with its top at Y (the fragmenter set Y = baseline − height), so no baseline subtraction is needed.
    static void PaintInlineGroup(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedImage placed, InlineShapeGroup group)
    {
        float pixelX = P(context, placed.X), pixelY = P(context, placed.Y), pixelWidth = P(context, placed.Width), pixelHeight = P(context, placed.Height);

        var sx = pixelWidth / (float) group.ChildExtentX;
        var sy = pixelHeight / (float) group.ChildExtentY;

        var unturned = context.Transform;
        var hasRotation = group.RotationDegrees != 0;
        if (hasRotation)
        {
            Push(context, canvas, Rotation(group.RotationDegrees, pixelX + pixelWidth * (float) group.PivotX, pixelY + pixelHeight * (float) group.PivotY));
        }

        foreach (var shape in group.Shapes)
        {
            var x1 = pixelX + (float) shape.X * sx;
            var y1 = pixelY + (float) shape.Y * sy;
            var width = (float) shape.Width * sx;
            var height = (float) shape.Height * sy;

            if (shape.Geometry == GroupShapeGeometry.Line)
            {
                var startX = x1;
                var startY = y1;
                var endX = x1 + width;
                var endY = y1 + height;
                if (shape.FlipVertical)
                {
                    (startY, endY) = (endY, startY);
                }

                if (shape.FlipHorizontal)
                {
                    (startX, endX) = (endX, startX);
                }

                var strokeWidth = (float) (shape.LineWidthEmu > 0 ? shape.LineWidthEmu / OoxmlUnits.EmusPerPointF : 0.75) * context.Scale;
                var lineColor = ImageSharpShapeDrawing.ParseColor(shape.ColorHex, shape.LineAlpha);
                var linePen = DashedPen(lineColor, strokeWidth, shape.LineDashPattern) ??
                              new SolidPen(new PenOptions(lineColor, strokeWidth)
                              {
                                  StrokeOptions = new()
                                  {
                                      // Flat unless the line declares a cap (GroupShape.SquareCap)
                                      LineCap = shape.RoundCap ? LineCap.Round : shape.SquareCap ? LineCap.Square : LineCap.Butt,
                                      LineJoin = LineJoin.Bevel
                                  }
                              });
                canvas.DrawLine(linePen, new PointF(startX, startY), new PointF(endX, endY));
                continue;
            }

            var isEllipse = shape.Geometry == GroupShapeGeometry.Ellipse;
            var path = ImageSharpShapeDrawing.BuildGroupShapePath(shape, x1, y1, width, height)
                       ?? (isEllipse
                           ? new EllipsePolygon(x1 + width / 2, y1 + height / 2, width, height)
                           : new RectanglePolygon(x1, y1, width, height));

            if (shape.Shadow is { } shadow)
            {
                var shadowX = x1 + (float) shadow.OffsetX * sx;
                var shadowY = y1 + (float) shadow.OffsetY * sy;
                var shadowPath = ImageSharpShapeDrawing.BuildGroupShapePath(shape, shadowX, shadowY, width, height)
                                 ?? (isEllipse
                                     ? new EllipsePolygon(shadowX + width / 2, shadowY + height / 2, width, height)
                                     : new RectanglePolygon(shadowX, shadowY, width, height));
                Fill(shadow.ColorHex, shadow.Alpha, shadowPath);
            }

            if (shape.ImageData != null)
            {
                ImageSharpShapeDrawing.RenderGroupPicture(context, canvas, shape, x1, y1, width, height, isEllipse ? path : null, IsTurned(context.Transform));
            }
            else if (shape.FillColorHex is { } fillHex)
            {
                Fill(fillHex, shape.FillAlpha, path);
            }

            // Contours fill even-odd, as in the other painters, which keeps a frame hollow
            void Fill(string colour, double alpha, IPath outline)
            {
                var previous = Push(context, canvas, Matrix3x2.Identity, IntersectionRule.EvenOdd);
                canvas.Fill(context.GetBrush(ImageSharpShapeDrawing.ParseColor(colour, alpha)), outline);
                Restore(context, canvas, previous);
            }

            if (shape.LineWidthEmu > 0)
            {
                var strokeWidth = (float) (shape.LineWidthEmu / OoxmlUnits.EmusPerPointF) * context.Scale;
                var strokeColor = ImageSharpShapeDrawing.ParseColor(shape.ColorHex, shape.LineAlpha);
                var strokePath = shape.OpenOutline
                    ? ImageSharpShapeDrawing.BuildGroupShapePath(shape, x1, y1, width, height, close: false) ?? path
                    : path;
                var pen = DashedPen(strokeColor, strokeWidth, shape.LineDashPattern) ??
                          (shape.RoundCap
                              ? new(new PenOptions(strokeColor, strokeWidth)
                              {
                                  StrokeOptions = new()
                                  {
                                      LineCap = LineCap.Round
                                  }
                              })
                              : context.GetPen(strokeColor, strokeWidth));
                canvas.Draw(pen, strokePath);
            }
        }

        if (hasRotation)
        {
            Restore(context, canvas, unturned);
        }
    }

    static Matrix3x2 Rotation(double degrees, float pivotX, float pivotY) =>
        Matrix3x2.CreateRotation((float) (degrees * Math.PI / 180.0), new(pivotX, pivotY));

    // Whether the transform does more than move and size what is drawn under it
    static bool IsTurned(Matrix3x2 transform) =>
        transform is not {M12: 0, M21: 0, M11: > 0, M22: > 0};

    // A behind-text floating shape: fill and outline of its freeform subpath contours (BuildPath geometry,
    // rotation already baked) or its preset rect/ellipse box (rotated
    // about its centre). Fill is a solid colour, a gradient or a pattern. Image-fill shapes never reach
    // here — the Fragmenter routes them to PlacedImage.
    static void PaintShape(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedShape placed)
    {
        var shape = placed.Shape;
        if (shape.ImageData is {Length: > 0})
        {
            return;
        }

        float x = P(context, placed.X), y = P(context, placed.Y), width = P(context, placed.Width), height = P(context, placed.Height);

        // Honour the shape's fill/line opacity (a:alpha) — e.g. cover-letters/10's header banner is a 10%
        // accent tint that reads as near-white, not a solid panel. ImageSharpShapeDrawing.ParseColor applies the alpha.
        Brush? fill;
        if (shape.Gradient is { } gradient)
        {
            fill = BuildGradientBrush(GradientPlacement.Of(gradient, shape, x, y, width, height));
        }
        else if (shape.Pattern is { } pattern)
        {
            fill = new TiledPatternBrush(pattern, context.Scale);
        }
        else if (shape.FillColorHex is { } fillHex)
        {
            fill = context.GetBrush(ImageSharpShapeDrawing.ParseColor(fillHex, shape.FillAlpha));
        }
        else
        {
            fill = null;
        }

        Pen? line = null;
        if (shape.LineColorHex is { } lineHex)
        {
            var lineColor = ImageSharpShapeDrawing.ParseColor(lineHex, shape.LineAlpha);
            var lineWidth = P(context, ShapeStroke.WidthPoints(shape.LineWidthPoints));
            line = DashedPen(lineColor, lineWidth, shape.LineDashPattern) ??
                   (shape.RoundCap
                       ? new(
                           new PenOptions(lineColor, lineWidth)
                           {
                               StrokeOptions = new()
                               {
                                   LineCap = LineCap.Round,
                                   LineJoin = LineJoin.Round
                               }
                           })
                       : context.GetPen(lineColor, lineWidth));
        }

        if (fill == null &&
            line == null)
        {
            return;
        }

        // A gradient and a pattern stand where the page has them, so a turned box's outline is turned under
        // them and not the canvas
        if (shape.RotationDegrees != 0 &&
            (shape.Gradient != null || shape.Pattern != null))
        {
            shape = shape.Contoured();
        }

        if (shape.Subpaths is {Count: > 0})
        {
            var path = ImageSharpShapeDrawing.BuildPath(shape, x, y, width, height);
            if (fill != null)
            {
                var previous = Push(context, canvas, Matrix3x2.Identity, shape.EvenOdd ? IntersectionRule.EvenOdd : IntersectionRule.NonZero);
                canvas.Fill(fill, path);
                Restore(context, canvas, previous);
            }

            if (line != null)
            {
                // An open outline is stroked without its closing segment; its fill above closes it. Never by the
                // even-odd rule, which leaves a gap where the line crosses itself.
                var previous = Push(context, canvas, Matrix3x2.Identity);
                canvas.Draw(line, shape.OpenOutline ? ImageSharpShapeDrawing.BuildPath(shape, x, y, width, height, close: false) : path);
                Restore(context, canvas, previous);
            }

            return;
        }

        var unturned = context.Transform;
        var rotated = shape.RotationDegrees != 0;
        if (rotated)
        {
            Push(context, canvas, Rotation(shape.RotationDegrees, x + width / 2, y + height / 2));
        }

        var presetPath = ImageSharpShapeDrawing.BuildPresetPath(shape, x, y, width, height);
        if (fill != null)
        {
            canvas.Fill(fill, presetPath);
        }

        if (line != null)
        {
            canvas.Draw(line, presetPath);
        }

        if (rotated)
        {
            Restore(context, canvas, unturned);
        }
    }

    static Brush BuildGradientBrush(PlacedGradient gradient)
    {
        if (gradient is PlacedFanGradient fan)
        {
            return new FanGradientBrush(fan);
        }

        var stops = ColorStops(gradient.Stops);
        if (gradient is PlacedRadialGradient radial)
        {
            return new RadialGradientBrush(
                Point(radial.Focus),
                0,
                Point(radial.Centre),
                (float) radial.Radius,
                GradientRepetitionMode.None,
                new(radial.Shape),
                stops);
        }

        var linear = (PlacedLinearGradient) gradient;
        return new LinearGradientBrush(Point(linear.Start), Point(linear.End), GradientRepetitionMode.None, stops);

        static PointF Point((double X, double Y) point) =>
            new((float) point.X, (float) point.Y);
    }

    // ImageSharp weighs each colour by its opacity as it runs from stop to stop, where PowerPoint and the other
    // backends run the colour and the opacity apart: half-clear red to blue is up to 30 levels off. In short
    // steps the two are one
    static ColorStop[] ColorStops(IReadOnlyList<GradientStop> stops)
    {
        const int steps = 16;
        var colors = new List<ColorStop>(stops.Count);
        for (var index = 0; index < stops.Count; index++)
        {
            var to = stops[index];
            var color = ImageSharpShapeDrawing.ParseColor(to.ColorHex, to.Alpha);
            if (index > 0 &&
                stops[index - 1] is var from &&
                Math.Abs(from.Alpha - to.Alpha) > 1e-6 &&
                from.ColorHex != to.ColorHex)
            {
                var start = ImageSharpShapeDrawing.ParseColor(from.ColorHex, from.Alpha).ToPixel<RgbaVector>().ToScaledVector4();
                var end = color.ToPixel<RgbaVector>().ToScaledVector4();
                for (var step = 1; step < steps; step++)
                {
                    var share = (float) step / steps;
                    colors.Add(new(
                        (float) (from.Position + (to.Position - from.Position) * share),
                        Color.FromScaledVector(Vector4.Lerp(start, end, share))));
                }
            }

            colors.Add(new((float) to.Position, color));
        }

        return [.. colors];
    }

    // A cell's shading, across the pixels Word gives it (BorderStroke.CellShadingSpan).
    static void ShadeCell(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedTableRow row, PlacedCell cell)
    {
        var (x, width) = BorderStroke.CellShadingSpan(row, cell, PageStretch.Stretches(context.Stretch));
        Fill(context, canvas, x, cell.Y, width, cell.Height, cell.BackgroundColorHex);
    }

    // See SkiaPainter.PaintTableRow, and PlacedTableRow.ShadesFirst for a row with spilling text.
    static void PaintTableRow(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedTableRow row)
    {
        foreach (var gap in row.Gaps)
        {
            PaintItem(context, canvas, gap);
        }

        foreach (var fill in row.Fills)
        {
            PaintItem(context, canvas, fill);
        }

        if (row.ShadesFirst)
        {
            foreach (var cell in row.Cells.Where(_ => !string.IsNullOrEmpty(_.BackgroundColorHex)))
            {
                ShadeCell(context, canvas, row, cell);
            }
        }

        foreach (var cell in row.Cells)
        {
            if (!row.ShadesFirst &&
                !string.IsNullOrEmpty(cell.BackgroundColorHex))
            {
                ShadeCell(context, canvas, row, cell);
            }

            foreach (var floating in cell.Floats)
            {
                PaintItem(context, canvas, floating);
            }

            // See SkiaPainter.PaintTableRow — the clip bounds the content only, never the shading or
            // the borders.
            var clipped = cell.ClipContent;
            if (clipped)
            {
                canvas.Save();
                var (clipX, clipWidth) = cell.ClipHorizontally
                    ? (P(context, cell.X - cell.ClipSpillLeft), P(context, cell.Width + cell.ClipSpillLeft + cell.ClipSpillRight))
                    : (-100000f, 200000f);
                var (clipY, clipHeight) = cell.ClipVertically
                    ? (P(context, cell.Y), P(context, cell.Height))
                    : (-100000f, 200000f);
                canvas.Clip(new RectanglePolygon(clipX, clipY, clipWidth, clipHeight));
            }

            foreach (var content in cell.Content)
            {
                PaintItem(context, canvas, content);
            }

            if (clipped)
            {
                canvas.Restore();
            }

            if (cell.Borders is { } borders)
            {
                PaintCellEdges(context, canvas, row, cell, borders);
            }

            if (cell.Diagonals is {HasAny: true} diagonals)
            {
                PaintCellDiagonals(context, canvas, cell, diagonals);
            }
        }
    }

    // See SkiaPainter.PaintCellDiagonals.
    static void PaintCellDiagonals(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedCell cell, CellDiagonals diagonals)
    {
        float left = P(context, cell.X), top = P(context, cell.Y), right = P(context, cell.X + cell.Width), bottom = P(context, cell.Y + cell.Height);
        Diagonal(diagonals.Down, left, top, right, bottom);
        Diagonal(diagonals.Up, right, top, left, bottom);

        void Diagonal(BorderEdge edge, float x0, float y0, float x1, float y1)
        {
            if (BorderStroke.DiagonalThickness(edge) is > 0 and var thickness)
            {
                canvas.DrawLine(EdgePen(context, edge, thickness, BorderStroke.DashPattern(edge.Style, thickness), 1), new PointF(x0, y0), new PointF(x1, y1));
            }
        }
    }

    // See SkiaPainter.PaintCellEdges — Word's cell geometry, a wave's zigzags along its band.
    static void PaintCellEdges(ImageSharpRenderContext context, DrawingCanvas canvas, PlacedTableRow row, PlacedCell cell, CellBorders borders)
    {
        foreach (var line in BorderStroke.CellEdgeLines(row, cell, borders, PageStretch.Stretches(context.Stretch)))
        {
            var at = P(context, line.At);
            var from = P(context, line.From);
            var to = P(context, line.To);
            if (BorderStroke.Waves(line.Edge.Style) is {Length: > 0} waves)
            {
                StrokeWaves(context, canvas, line.Edge, waves, line.Horizontal, from, to, at);
                continue;
            }

            var pen = EdgePen(context, line.Edge, line.Thickness, line.Pattern, line.Shade);
            if (line.Horizontal)
            {
                canvas.DrawLine(pen, new PointF(from, at), new PointF(to, at));
            }
            else
            {
                canvas.DrawLine(pen, new PointF(at, from), new PointF(at, to));
            }
        }
    }

    static void PaintEdges(ImageSharpRenderContext context, DrawingCanvas canvas, double x, double y, double width, double height, CellBorders borders, BorderStroke.Scope scope = BorderStroke.Scope.Paragraph)
    {
        float left = P(context, x), top = P(context, y), right = P(context, x + width), bottom = P(context, y + height);

        // See SkiaPainter.StrokeEdge — one band per line of a multi-line style, offset
        // perpendicular to the edge; single-line styles come back as one band at offset 0.
        // See SkiaPainter.PaintEdges — corner fill.
        var drawsLeft = BorderStroke.Draws(borders.Left);
        var drawsRight = BorderStroke.Draws(borders.Right);
        var drawsTop = BorderStroke.Draws(borders.Top);
        var drawsBottom = BorderStroke.Draws(borders.Bottom);

        StrokeEdge(context, canvas, borders.Top, horizontal: true, left, right, top, scope, outward: -1, drawsLeft, drawsRight);
        StrokeEdge(context, canvas, borders.Bottom, horizontal: true, left, right, bottom, scope, outward: 1, drawsLeft, drawsRight);
        StrokeEdge(context, canvas, borders.Left, horizontal: false, top, bottom, left, scope, outward: -1, drawsTop, drawsBottom);
        StrokeEdge(context, canvas, borders.Right, horizontal: false, top, bottom, right, scope, outward: 1, drawsTop, drawsBottom);
    }

    // See SkiaPainter.StrokeWaves — a wave edge is a fixed-geometry zigzag along its band.
    static void StrokeWaves(ImageSharpRenderContext context, DrawingCanvas canvas, BorderEdge edge, BorderStroke.WaveBand[] waves, bool horizontal, float from, float to, float at)
    {
        var color = ImageSharpRenderContext.ParseColor(edge.ColorHex);
        foreach (var wave in waves)
        {
            var centre = at + P(context, wave.Offset);
            var pen = context.GetPen(color, P(context, wave.Thickness));
            var points = new List<PointF>();
            foreach (var (along, across) in BorderStroke.WavePoints(from, to, P(context, wave.Period), P(context, wave.Amplitude)))
            {
                points.Add(horizontal
                    ? new((float) along, centre + (float) across)
                    : new PointF(centre + (float) across, (float) along));
            }

            if (points.Count > 1)
            {
                // DrawingCanvas has no polyline overload, so the zigzag goes through an open path.
                canvas.Draw(pen, new SixLabors.ImageSharp.Drawing.Path(new LinearLineSegment(points.ToArray())));
            }
        }
    }

    // See SkiaPainter.Shaded.
    static Color Shaded(Color color, double shade)
    {
        if (shade >= 1)
        {
            return color;
        }

        var p = color.ToPixel<Rgba32>();
        return Color.FromPixel(new Rgba32((byte) (p.R * shade), (byte) (p.G * shade), (byte) (p.B * shade), p.A));
    }

    // outward is -1 for the top/left edges and +1 for bottom/right: the direction that moves AWAY
    // from the box. The span grows by the same offset at both ends so this band meets the
    // perpendicular edges' matching band at the corner.
    static void StrokeEdge(ImageSharpRenderContext context, DrawingCanvas canvas, BorderEdge edge, bool horizontal, float from, float to, float at, BorderStroke.Scope scope, int outward, bool extendStart, bool extendEnd)
    {
        if (!BorderStroke.Draws(edge))
        {
            return;
        }

        var waves = BorderStroke.Waves(edge.Style);
        var bands = BorderStroke.Bands(edge.Style, edge.WidthPoints, scope, trailingEdge: outward > 0);
        var shift = BorderStroke.OutwardShift(bands, scope);
        foreach (var band in bands)
        {
            var offset = P(context, band.Offset + shift);
            var half = P(context, band.Thickness) / 2;
            var line = at + outward * offset;
            var start = from - offset - (extendStart ? half : 0);
            var end = to + offset + (extendEnd ? half : 0);

            // See SkiaPainter.StrokeEdge — a wave's verticals run only between its horizontals.
            if (waves.Length > 0)
            {
                StrokeWaves(context, canvas, edge, waves, horizontal, horizontal ? start : from, horizontal ? end : to, line);
                continue;
            }

            // See SkiaPainter.StrokeEdge — solid corners, the pattern from the inner corner.
            if (BorderStroke.DashPattern(edge.Style, band.Thickness) is { } dash)
            {
                foreach (var span in BorderStroke.DashSpans(edge.Style, start, end, P(context, band.Thickness), horizontal, extendStart, extendEnd))
                {
                    Line(EdgePen(context, edge, band.Thickness, span.Solid ? null : dash, band.Shade), (float) span.From, (float) span.To);
                }

                continue;
            }

            Line(EdgePen(context, edge, band.Thickness, null, band.Shade), start, end);

            void Line(Pen pen, float lineStart, float lineEnd)
            {
                if (horizontal)
                {
                    canvas.DrawLine(pen, new PointF(lineStart, line), new PointF(lineEnd, line));
                }
                else
                {
                    canvas.DrawLine(pen, new PointF(line, lineStart), new PointF(line, lineEnd));
                }
            }
        }
    }

    static Pen EdgePen(ImageSharpRenderContext context, BorderEdge edge, double thickness, float[]? dashPoints, double shade)
    {
        var color = Shaded(ImageSharpRenderContext.ParseColor(edge.ColorHex), shade);
        var strokeWidth = P(context, thickness);
        if (dashPoints == null)
        {
            return context.GetPen(color, strokeWidth);
        }

        // ImageSharp expresses a stroke pattern in multiples of the stroke WIDTH, not in pixels,
        // so the point-space pattern is normalised here. A hairline would divide by ~0, hence the
        // floor.
        var unit = Math.Max(strokeWidth, 0.01f);
        var pattern = new float[dashPoints.Length];
        for (var i = 0; i < dashPoints.Length; i++)
        {
            pattern[i] = P(context, dashPoints[i]) / unit;
        }

        return new PatternPen(color, strokeWidth, pattern);
    }
}
