/// <summary>
/// Paints a backend-independent <see cref="LaidOutDocument"/> to PNG bitmaps — the raster analogue of
/// <c>PdfPainter</c> (docs/layout-engine.md, step 6). A pure draw pass: every page size, line and
/// run position comes from the tree the <c>Fragmenter</c> already produced, so there is no measurement and
/// no pagination here. The tree is in points and Skia draws in pixels, so every coordinate scales by
/// <see cref="RenderContextBase.PointsToPixels"/>. One RGBA8888 bitmap per page is encoded to PNG and
/// streamed through the page callback.
///
/// <para>Covers the block/table/column subset: paragraph text with its run
/// decorations, tables (cell shading, content, borders), paragraph shading and borders, inline images, tab
/// leaders, and floating shapes (solid, gradient or outline fill, freeform or preset). Deferred to later
/// slices: cell-anchored image-fill shapes (a body one is routed to a PlacedImage and draws), image
/// rotation/flip/crop, and per-glyph advances.</para>
/// </summary>
static class SkiaPainter
{
    public static void Paint(LaidOutDocument document, SkiaRenderContext context, PageCrop crop, Action<Action<Stream>> pageCallback)
    {
        foreach (var laidOutPage in document.Pages)
        {
            PaintPage(laidOutPage, context, crop, pageCallback);
        }
    }

    // One page, drawn and encoded. Touches no state but the context's, so pages on different threads
    // need only different contexts (ParallelPages).
    public static void PaintPage(LaidOutPage laidOutPage, SkiaRenderContext context, PageCrop crop, Action<Action<Stream>> pageCallback)
    {
        var (pageWidth, pageHeight) = context.PagePixels(laidOutPage.Settings);
        using var bitmap = new SKBitmap(pageWidth, pageHeight, SKColorType.Rgba8888, SKAlphaType.Premul);
        using var canvas = new SKCanvas(bitmap);

        var background = laidOutPage.Settings.BackgroundColorHex;
        canvas.Clear(string.IsNullOrEmpty(background) ? SKColors.White : SkiaRenderContext.ParseColor(background));

        // Word prints a page one pixel of its 120-dpi grid larger each way than the paper (PageStretch).
        context.Stretch = PageStretch.Of(laidOutPage.Settings, context.Compatibility);
        canvas.Scale(context.Stretch.X, context.Stretch.Y);

        foreach (var item in laidOutPage.Items)
        {
            PaintItem(context, canvas, item);
        }

        // Decorative page borders (w:pgBorders) frame every page, over the content (Word's
        // default zOrder is front). Geometry is shared via PageBorders.EdgeRect.
        if (laidOutPage.Settings.PageBorders is {HasAnyBorder: true} pageBorders)
        {
            var (borderX, borderY, borderWidth, borderHeight) = pageBorders.EdgeRect(laidOutPage.Settings);
            PaintEdges(context, canvas, borderX, borderY, borderWidth, borderHeight, pageBorders.Edges, BorderStroke.Scope.Page);
        }

        Encode(bitmap, context.PageRect(laidOutPage.Settings, crop), pageCallback);
    }

    // The page is always painted whole and a rectangle of it emitted, rather than the canvas being
    // translated onto a smaller surface. That keeps the crop provably pure — the surviving pixels
    // are the ones a full-page render produced, untouched — and it is the only option on the
    // ImageSharp side, whose nested Save(DrawingOptions) calls replace a page-level transform
    // rather than composing with it. Both painters therefore work the same way.
    static void Encode(SKBitmap bitmap, (int X, int Y, int Width, int Height) rect, Action<Action<Stream>> pageCallback)
    {
        if (rect is {X: 0, Y: 0} &&
            rect.Width == bitmap.Width &&
            rect.Height == bitmap.Height)
        {
            Write(bitmap, pageCallback);
            return;
        }

        // ExtractSubset points the destination at a window onto the source's own pixels rather than
        // copying, so it stays valid only while the page bitmap does — hence encoding here, inside
        // the loop, rather than handing the subset back to the caller.
        using var cropped = new SKBitmap();
        bitmap.ExtractSubset(cropped, new(rect.X, rect.Y, rect.X + rect.Width, rect.Y + rect.Height));
        Write(cropped, pageCallback);
    }

    // A page is opaque (its background is painted first), so premultiplied pixels are its colours as
    // they stand, and PngWriter picks the smallest PNG form they allow.
    static void Write(SKBitmap bitmap, Action<Action<Stream>> pageCallback)
    {
        using var pixmap = bitmap.PeekPixels();
        pageCallback(_ => PngWriter.Write(_, pixmap.GetPixelSpan(), pixmap.Width, pixmap.Height, pixmap.RowBytes));
    }

    // Points (the tree's unit) to device pixels (Skia's unit).
    static float P(SkiaRenderContext context, double points) => context.PointsToPixels((float) points);

    public static void PaintItem(SkiaRenderContext context, SKCanvas canvas, PlacedItem item)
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
                var saved = Unstretch(context, canvas);
                PaintShape(context, canvas, shape);
                canvas.RestoreToCount(saved);
                break;
            }
            case PlacedWordArt wordArt:
            {
                var saved = Unstretch(context, canvas);
                PaintWordArt(context, canvas, wordArt);
                canvas.RestoreToCount(saved);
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

    // Items laid out on a page of their own, drawn shrunk onto this one (PlacedScaledGroup): a page
    // with its comment markup.
    static void PaintScaledGroup(SkiaRenderContext context, SKCanvas canvas, PlacedScaledGroup group)
    {
        canvas.Save();
        canvas.Translate(P(context, group.X), P(context, group.Y));
        canvas.Scale(group.Scale);
        foreach (var item in group.Items)
        {
            PaintItem(context, canvas, item);
        }

        canvas.Restore();
    }

    // Items drawn only inside the group's box (PlacedClipGroup): the part of a sheet's drawings that
    // falls on the rows one page holds. A metafile's clip may be other figures than the box.
    static void PaintClipGroup(SkiaRenderContext context, SKCanvas canvas, PlacedClipGroup clip)
    {
        canvas.Save();
        if (clip.Figures is { } figures)
        {
            using var outline = new SKPath();
            foreach (var figure in figures)
            {
                outline.AddPoly([.. figure.Select(_ => new SKPoint(P(context, clip.X + _.X), P(context, clip.Y + _.Y)))]);
            }

            canvas.ClipPath(outline, SKClipOperation.Intersect, true);
        }
        else
        {
            canvas.ClipRect(new(P(context, clip.X), P(context, clip.Y), P(context, clip.X + clip.Width), P(context, clip.Y + clip.Height)));
        }

        foreach (var item in clip.Items)
        {
            PaintItem(context, canvas, item);
        }

        canvas.Restore();
    }

    // Items laid out in the group's unrotated box, drawn rotated about that box's centre
    // (PlacedRotatedGroup): a w:textDirection cell, a rotated text box or a metafile's picture, which is mirrored
    // first.
    static void PaintRotatedGroup(SkiaRenderContext context, SKCanvas canvas, PlacedRotatedGroup group)
    {
        canvas.Save();
        var (middleX, middleY) = (P(context, group.X + group.Width / 2), P(context, group.Y + group.Height / 2));
        canvas.RotateDegrees((float) group.RotationDegrees, middleX, middleY);
        if (group.IsMirrored)
        {
            canvas.Scale(group.FlipHorizontal ? -1 : 1, group.FlipVertical ? -1 : 1, middleX, middleY);
        }

        foreach (var item in group.Items)
        {
            PaintItem(context, canvas, item);
        }

        canvas.Restore();
    }

    static void Fill(SkiaRenderContext context, SKCanvas canvas, double x, double y, double width, double height, string? colorHex) =>
        canvas.DrawRect(P(context, x), P(context, y), P(context, width), P(context, height),
            context.GetReusableFillPaint(SkiaRenderContext.ParseColor(colorHex), antialias: false));

    static void PaintLine(SkiaRenderContext context, SKCanvas canvas, PlacedLine line)
    {
        var ascent = line.Baseline - line.Y;

        // A revised line gets Word's change bar: a thin black rule at half the left margin (Word-measured
        // on tracked_changes/01 — x=36pt inside a 72pt margin at 150 DPI), as far as the layout says
        // (PlacedLine.ChangeBar).
        if (line.ChangeBar is var (barTop, barBottom))
        {
            var barX = P(context, context.PageSettings.MarginLeft / 2);
            canvas.DrawLine(barX, P(context, barTop), barX, P(context, barBottom), context.GetReusableRulePaint(SKColors.Black, P(context, 0.75)));
        }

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
            var color = SkiaRenderContext.ParseColor(properties.ColorHex);

            // Highlight / run shading fills behind the glyphs, over the line box.
            if (!string.IsNullOrEmpty(properties.BackgroundColorHex))
            {
                Fill(context, canvas, run.X, line.Y, run.Width, line.Height, properties.BackgroundColorHex);
            }

            // A superscript or subscript sits off the line baseline by its shift (VerticalRunPosition).
            var baseline = line.Baseline - run.BaselineShift;
            // w:w stretches the run about its own start, glyphs and advances alike, as Word's XPS draws it.
            if (properties.CharacterScalePercent != 100)
            {
                canvas.Save();
                canvas.Scale((float) (properties.CharacterScalePercent / 100), 1, P(context, run.X), 0);
                DrawTracked(context, canvas, run, baseline);
                canvas.Restore();
            }
            else
            {
                DrawTracked(context, canvas, run, baseline);
            }

            if (properties.Underline || properties.Strikethrough || properties.DoubleStrikethrough)
            {
                PaintDecorations(context, canvas, run, properties, color, baseline, ascent);
            }

            // w:bdr — a box around this run alone, over the glyphs like Word's, its rules the drawn
            // stack plus the floored w:space outside the font's line box (BorderStroke.RunBorderBox).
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

    // A picture, or the items painted for one: an inline chart arrives drawn, its shapes and labels placed
    // (PlacedImage.Composed), and what has soft edges or a blur is drawn by SoftPictures.
    static void PaintPicture(SkiaRenderContext context, SKCanvas canvas, PlacedImage image)
    {
        if ((image.Composed ?? context.SoftPictures.Drawn(image)) is { } items)
        {
            foreach (var item in items)
            {
                PaintItem(context, canvas, item);
            }

            return;
        }

        var saved = Unstretch(context, canvas);
        PaintImage(context, canvas, image);
        canvas.RestoreToCount(saved);
    }

    // The run's underline and strike rules (TextDecorations). w:u/@w:color paints the underline in its
    // own colour; absent means the text colour, which the strike always takes.
    static void PaintDecorations(SkiaRenderContext context, SKCanvas canvas, PlacedRun run, RunProperties properties, SKColor color, float baseline, float ascent)
    {
        var underlineColor = properties.UnderlineColorHex == null
            ? color
            : SkiaRenderContext.ParseColor(properties.UnderlineColorHex);
        var rules = new List<TextDecorations.Rule>();
        var waves = new List<TextDecorations.Wave>();
        TextDecorations.Collect(properties, run.Text, run.X, run.Width, baseline, ascent, _ => run.PrefixWidth(_, prefix => MeasurePrefix(context, properties, prefix)), rules, waves, run.Strike);
        foreach (var rule in rules)
        {
            var y = P(context, rule.Y);
            using var shader = Shader(rule.IsStrike, rule.Box);
            var paint = context.GetReusableRulePaint(rule.IsStrike ? color : underlineColor, P(context, rule.Thickness));
            paint.Shader = shader;
            canvas.DrawLine(P(context, rule.X0), y, P(context, rule.X1), y, paint);
            paint.Shader = null;
        }

        foreach (var wave in waves)
        {
            using var shader = Shader(false, wave.Box);
            var paint = context.GetReusableRulePaint(underlineColor, P(context, wave.Thickness));
            paint.Shader = shader;
            for (var index = 1; index < wave.Points.Count; index++)
            {
                var (x0, y0) = wave.Points[index - 1];
                var (x1, y1) = wave.Points[index];
                canvas.DrawLine(P(context, x0), P(context, y0), P(context, x1), P(context, y1), paint);
            }

            paint.Shader = null;
        }

        SKShader? Shader(bool strike, (float X, float Y, float Width, float Height) box) =>
            GradientPlacement.OfRule(TextDecorations.Gradient(properties, strike), P(context, box.X), P(context, box.Y), P(context, box.Width), P(context, box.Height)) is { } gradient
                ? SkiaShapeFill.Shader(gradient)
                : null;
    }

    // The drawn width in points of a prefix of a run's text, as DrawTracked advances it (kerning aside).
    static float MeasurePrefix(SkiaRenderContext context, RunProperties properties, string prefix)
    {
        if (ComposingMetrics(context, prefix, properties) is { } composing)
        {
            return (float) CanonicalTextMeasurer.MeasureWidthRawPoints(composing, prefix, VerticalRunPosition.RenderSizePoints(properties) * context.FontWidthScale);
        }

        var font = context.CreateFont(properties);
        return (float) (font.MeasureText(prefix) / context.Scale + properties.CharacterSpacingPoints * prefix.Length);
    }

    // Draws text, spreading each character by w:spacing tracking and pulling each by its kern. The run's
    // placed width already includes both (the measurer kerns and tracks the advances), so the following run
    // starts past it; Skia's own DrawText takes no pair adjustment, so a kerned run is drawn glyph by glyph
    // with the kern the layout measured added to each pen (CanonicalTextMeasurer.KernShiftsPoints).
    // Per-glyph so surrogate pairs stay intact — mirrors PdfPainter.DrawTracked. A run the layout drew at
    // Word's pen (PlacedRun.GlyphX) puts each glyph where that says, its kern and tracking already in it,
    // and draws it at the size Word does (PlacedRun.GlyphFont). One with glyphs of its own, a ligature or an
    // old-style figure, is drawn by those (PlacedRun.Glyphs).
    static void DrawTracked(SkiaRenderContext context, SKCanvas canvas, PlacedRun run, double baseline)
    {
        var (text, properties, penX) = (run.Text, run.Properties, (double) run.X);
        var positions = PlacedRun.Positions(run.GlyphX, text);
        var font = context.CreateFont(positions == null ? properties : PlacedRun.GlyphFont(properties));
        var paint = context.GetReusableTextPaint(properties);
        var y = P(context, baseline);
        var glyphs = run.Glyphs == null
            ? null
            : run.DrawnGlyphs(context.LayoutMetrics(properties.FontFamily, properties.Bold, properties.Italic), context.FontWidthScale, _ => font.GetGlyph(_));
        var kernShifts = positions == null && glyphs == null ? KernShifts(context, text, properties) : null;

        // w14:shadow: a copy of the run in the shadow's colour, offset along its direction and
        // softened by its blur, under the glyphs (TextEffectGeometry).
        if (TextEffectGeometry.DrawnShadow(properties) is { } shadow)
        {
            var (offsetX, offsetY) = TextEffectGeometry.ShadowOffset(shadow, properties.FontSizePoints);
            using var shadowPaint = new SKPaint
            {
                IsAntialias = true,
                Color = SkiaRenderContext.ParseColor(shadow.ColorHex).WithAlpha(TextEffectGeometry.ShadowAlpha(shadow)),
                MaskFilter = shadow.BlurPoints > 0 ? SKMaskFilter.CreateBlur(SKBlurStyle.Normal, P(context, shadow.BlurPoints) / 2) : null
            };
            Draw(penX + offsetX, y + P(context, offsetY), shadowPaint);
        }

        // Hollow text (w:outline) has an outline and no fill
        var (drawnOutline, hollow) = TextEffectGeometry.DrawnOutline(properties);

        // A bold run in a face that is not bold: the glyphs are filled and stroked, which thickens every
        // stem by the stroke's width (BoldSimulation). The paint is shared, so it is put back after.
        if (properties.SyntheticBold != SyntheticBold.None &&
            !hollow)
        {
            paint.Style = SKPaintStyle.StrokeAndFill;
            paint.StrokeWidth = P(context, BoldSimulation.StrokeWidthPoints(properties.SyntheticBold, VerticalRunPosition.RenderSizePoints(properties), 72.0 / context.Dpi));
            paint.StrokeJoin = SKStrokeJoin.Miter;
            Fill();
            paint.Style = SKPaintStyle.Fill;
            paint.StrokeWidth = 0;
        }
        else if (!hollow)
        {
            Fill();
        }

        // w14:textOutline: a stroke centred on the glyph outlines, over the fill.
        if (drawnOutline is { } outline)
        {
            using var outlinePaint = new SKPaint
            {
                IsAntialias = true,
                Style = SKPaintStyle.Stroke,
                StrokeWidth = P(context, outline.WidthPoints),
                Color = SkiaRenderContext.ParseColor(outline.ColorHex)
            };
            SkiaShapeDrawing.Join(outlinePaint, outline.Join);
            Draw(penX, y, outlinePaint);
        }

        void Draw(double startX, float startY, SKPaint with)
        {
            if (glyphs == null)
            {
                DrawSpaced(context, canvas, text, properties, startX, startY, font, with, kernShifts, positions);
                return;
            }

            foreach (var (cluster, x) in glyphs)
            {
                DrawGlyph(canvas, cluster.Glyph, P(context, startX + x), startY, font, with);
            }
        }

        // The glyphs in the run's colour, or in its gradient where the layout puts that.
        void Fill()
        {
            var gradient = run.StretchedGradient(baseline, context.Scale);
            if (gradient is PlacedFanGradient fan)
            {
                // The pieces, and then only as much of them as the glyphs cover, in a layer no larger than the
                // text could need
                var size = (float) VerticalRunPosition.RenderSizePoints(properties);
                canvas.Save();
                canvas.ClipRect(new(P(context, run.X - 2 * size), P(context, baseline - 3 * size), P(context, run.X + run.Width * 100 / properties.CharacterScalePercent + 2 * size), P(context, baseline + 2 * size)));
                canvas.SaveLayer();
                SkiaShapeFill.DrawPieces(canvas, fan);
                using var within = new SKPaint();
                within.BlendMode = SKBlendMode.DstIn;
                canvas.SaveLayer(within);
                Draw(penX, y, paint);
                canvas.Restore();
                canvas.Restore();
                canvas.Restore();
                return;
            }

            using var shader = gradient == null ? null : SkiaShapeFill.Shader(gradient);
            paint.Shader = shader;
            Draw(penX, y, paint);
            paint.Shader = null;
        }
    }

    static void DrawGlyph(SKCanvas canvas, ushort glyph, float x, float y, SKFont font, SKPaint paint)
    {
        using var blob = SKTextBlob.Create(MemoryMarshal.AsBytes([glyph]), SKTextEncoding.GlyphId, font);
        if (blob != null)
        {
            canvas.DrawText(blob, x, y, paint);
        }
    }

    // The metrics of an emoji font, for text it may hold a glyph of several characters for (a flag, a skin
    // tone, a joined profession: FontMetrics.Compositions); null for all other text.
    static FontMetrics? ComposingMetrics(SkiaRenderContext context, string text, RunProperties properties)
    {
        const char keycap = '\u20E3';
        if (!text.Any(_ => char.IsSurrogate(_) || _ == keycap) ||
            context.LayoutMetrics(properties.FontFamily, properties.Bold, properties.Italic) is not {Compositions: not null} metrics)
        {
            return null;
        }

        return metrics;
    }

    // Draws text in an emoji font glyph by glyph, each where the layout put it or at the font's own
    // advances: Skia's DrawText draws every character of a joined emoji on its own.
    static void DrawComposed(SkiaRenderContext context, SKCanvas canvas, string text, RunProperties properties, double penX, float y, SKFont font, SKPaint paint, IReadOnlyList<float>? positions, FontMetrics metrics)
    {
        var pointsPerUnit = VerticalRunPosition.RenderSizePoints(properties) * context.FontWidthScale / metrics.UnitsPerEm;
        var advanced = 0d;
        var index = 0;
        var clusterEnd = 0;
        while (index < text.Length)
        {
            // The layout places what the reader sees as one character, which can be several glyphs (the two
            // letters of a flag): each after the first stands at the advance of those before it.
            if (positions != null &&
                index >= clusterEnd)
            {
                clusterEnd = PlacedRun.ClusterEnd(positions, text, index);
                advanced = positions[index];
            }

            var (glyph, units, length) = metrics.GlyphAt(text, index);
            DrawGlyph(canvas, glyph, P(context, penX + advanced), y, font, paint);
            advanced += units * pointsPerUnit + properties.CharacterSpacingPoints;
            index += length;
        }
    }

    static void DrawSpaced(SkiaRenderContext context, SKCanvas canvas, string text, RunProperties properties, double penX, float y, SKFont font, SKPaint paint, double[]? kernShifts, IReadOnlyList<float>? positions)
    {
        if (ComposingMetrics(context, text, properties) is { } composing)
        {
            DrawComposed(context, canvas, text, properties, penX, y, font, paint, positions, composing);
            return;
        }

        // At Word's pen: each cluster where the layout put it.
        if (positions != null)
        {
            var index = 0;
            while (index < text.Length)
            {
                var end = PlacedRun.ClusterEnd(positions, text, index);
                canvas.DrawText(text.Substring(index, end - index), P(context, penX + positions[index]), y, font, paint);
                index = end;
            }

            return;
        }

        if ((properties.CharacterSpacingPoints == 0 &&
             kernShifts == null) ||
            text.Length <= 1)
        {
            canvas.DrawText(text, P(context, penX), y, font, paint);
            return;
        }

        // Tracked text goes glyph by glyph; kerned text splits only where a pair adjusts.
        var trackingPixels = P(context, properties.CharacterSpacingPoints);
        var start = P(context, penX);
        var advanced = 0f;
        var i = 0;
        while (i < text.Length)
        {
            var end = SegmentEnd(text, i, trackingPixels != 0, kernShifts);
            var piece = text.Substring(i, end - i);
            var x = start + advanced;
            if (kernShifts != null)
            {
                x += P(context, kernShifts[i]);
            }

            canvas.DrawText(piece, x, y, font, paint);
            advanced += font.MeasureText(piece) + trackingPixels;
            i = end;
        }
    }

    // One glyph (a surrogate pair intact) for tracked text, else the stretch sharing one kern.
    static int SegmentEnd(string text, int start, bool tracked, double[]? kernShifts)
    {
        if (tracked || kernShifts == null)
        {
            if (char.IsHighSurrogate(text[start]) &&
                start + 1 < text.Length)
            {
                return start + 2;
            }

            return start + 1;
        }

        return CanonicalTextMeasurer.KernSegmentEnd(text, kernShifts, start);
    }

    // The kern the layout gave each glyph of a run, at the face and size it was measured with (a
    // superscript's reduced size included), or null for a run that does not kern.
    static double[]? KernShifts(SkiaRenderContext context, string text, RunProperties properties)
    {
        if (!CanonicalParagraphMeasurer.KerningEnabled(properties))
        {
            return null;
        }

        var metrics = context.LayoutMetrics(properties.FontFamily, properties.Bold, properties.Italic);
        if (metrics == null ||
            CanonicalParagraphMeasurer.Kerning(metrics, properties) is not { } kerning)
        {
            return null;
        }

        return CanonicalTextMeasurer.KernShiftsPoints(metrics, kerning, text, VerticalRunPosition.RenderSizePoints(properties), context.FontWidthScale);
    }

    // Fills a tab-leader gap: the leader glyph on Word's grid of the page (LeaderTiling), or for an
    // underscore or heavy leader a baseline rule across the underscores Word draws there. Mirrors
    // PdfPainter.DrawLeader.
    static void DrawLeader(SkiaRenderContext context, SKCanvas canvas, PlacedRun run, double baseline)
    {
        if (run.Width <= 0)
        {
            return;
        }

        var color = SkiaRenderContext.ParseColor(run.Properties.ColorHex);
        var fontSize = run.Properties.FontSizePoints;
        var leaderChar = LeaderTiling.Glyph(run.Leader).ToString();
        var font = context.CreateFont(run.Properties);
        var pitch = LeaderTiling.PitchPoints(context, run, font.MeasureText(leaderChar) / context.Scale);
        if (!LeaderTiling.TryGetRange(run.X, run.Width, pitch, context.PageSettings.WidthPoints, out var startX, out var count))
        {
            return;
        }

        if (LeaderTiling.IsRule(run.Leader))
        {
            var underscoreY = P(context, baseline + fontSize * 0.12);
            canvas.DrawLine(P(context, startX), underscoreY, P(context, startX + count * pitch), underscoreY, context.GetReusableRulePaint(color, P(context, Math.Max(0.5, fontSize / 16))));
            return;
        }

        var paint = context.GetReusableTextPaint(run.Properties);
        var y = P(context, baseline);
        for (var index = 0; index < count; index++)
        {
            canvas.DrawText(leaderChar, P(context, startX + index * pitch), y, font, paint);
        }
    }

    // A warped WordArt figure. The warp geometry (text on an arc, envelope, wave) lives in the backend's
    // WordArt rasterizer, which lays the shape out on a page sized to its box and returns a
    // transparent-background PNG — so the painter reuses it verbatim rather than reimplementing the presets.
    // The PNG is the box surrounded by WordArtRasterPage.Padding on every side (several warps draw past the
    // declared box), so the draw origin steps back by that padding and the rectangle grows to match, leaving
    // the box region at (X, Y) and letting the overflow spill onto the page — mirroring PdfPainter and the
    // production renderers. Rasterizing at the render's own DPI keeps the bitmap pixel-aligned with the page.
    static void PaintWordArt(SkiaRenderContext context, SKCanvas canvas, PlacedWordArt wordArt)
    {
        var options = new WordArtRasterOptions
        {
            Dpi = context.Dpi,
            FontWidthScale = context.FontWidthScale,
            FontFallback = context.FontFallback,
            FontDirectory = context.FontDirectory,
            Deterministic = context.DeterministicRendering
        };

        if (new SkiaWordArtRasterizer().Render(wordArt.Visual, options) is not { } png ||
            context.GetBitmap(png) is not { } bitmap)
        {
            return;
        }

        var pad = (float) WordArtRasterPage.Padding(wordArt.Visual);
        canvas.DrawBitmap(bitmap, SKRect.Create(
            P(context, wordArt.X - pad),
            P(context, wordArt.Y - pad),
            P(context, wordArt.Width + 2 * pad),
            P(context, wordArt.Height + 2 * pad)));
    }

    // Word leaves pictures, shapes and WordArt out of the page's stretch (PageStretch): each stands where
    // the layout puts it, at its own size. Returns the save count to restore to.
    static int Unstretch(SkiaRenderContext context, SKCanvas canvas)
    {
        var saved = canvas.Save();
        var (x, y) = PageStretch.Unstretched(context.Stretch);
        canvas.Scale(x, y);
        return saved;
    }

    static void PaintImage(SkiaRenderContext context, SKCanvas canvas, PlacedImage image)
    {
        if (image.ShapeGroup != null)
        {
            PaintInlineGroup(context, canvas, image);
            return;
        }

        // A picture stored as SVG is drawn from the drawing the reader made of it (PlacedImage.Vector),
        // and its raster fallback is then never decoded: icons_multiple's red and green stars have
        // one blue PNG as their fallback.
        SKBitmap? bitmap = null;
        if (image.Vector == null &&
            (image.Data is not { } data || (bitmap = context.GetBitmap(data, image.Recolor)) == null))
        {
            return;
        }

        // An a:srcRect crop draws through the shared helper, so an engine-painted picture matches the
        // group-picture path. business-plans/13's cover photo is one: 15% off each side and 1.2% off the
        // top.
        //
        // a:xfrm rotation and flips transform about the box centre, exactly as PdfPainter.PaintImage
        // does (image_rotation/01).
        //
        // The blip's effects — Word's Recolor gallery (a:duotone / a:grayscl / a:lum) and the
        // a:alphaModFix transparency — ride on the draw paint, so the pixels are filtered on their
        // way to the canvas rather than decoded and rewritten. Both draws below take it, since a
        // rotated picture carries its effects too. (a:clrChange and a:biLevel are no filter: the bitmap
        // above has them.)
        using var paint = SkiaImageEffects.Paint(image.Recolor, image.Opacity);

        var box = SKRect.Create(P(context, image.X), P(context, image.Y), P(context, image.Width), P(context, image.Height));

        // The outline the picture is cut to - an ellipse, or the freeform contours of the shape it
        // fills (PlacedImage.ClipToEllipse / ClipSubpaths). It is set in the box's own frame, so it
        // turns and mirrors with the picture.
        using var clip = ImageClip(image, box);
        var transformed = Math.Abs(image.RotationDegrees) > 0.01 || image.FlipHorizontal || image.FlipVertical;
        if (!transformed &&
            clip == null)
        {
            DrawPicture(context, canvas, bitmap, box, image, paint);
            PaintImageOutline(context, canvas, image, box);
            return;
        }

        canvas.Save();
        if (Math.Abs(image.RotationDegrees) > 0.01)
        {
            canvas.RotateDegrees((float) image.RotationDegrees, box.MidX, box.MidY);
        }

        if (image.FlipHorizontal || image.FlipVertical)
        {
            canvas.Translate(box.MidX, box.MidY);
            canvas.Scale(image.FlipHorizontal ? -1 : 1, image.FlipVertical ? -1 : 1);
            canvas.Translate(-box.MidX, -box.MidY);
        }

        if (clip == null)
        {
            DrawPicture(context, canvas, bitmap, box, image, paint);
            PaintImageOutline(context, canvas, image, box);
        }
        else
        {
            canvas.ClipPath(clip, antialias: true);
            DrawPicture(context, canvas, bitmap, box, image, paint);
        }

        canvas.Restore();
    }

    // The picture into its box: stretched over it through its crop, or - a tiled fill - repeated at
    // the tile's size from the tile's origin. The tiles are one shader fill of the box, so
    // neighbours meet without a seam and the clip already set cuts them like any other picture.
    static void DrawPicture(SkiaRenderContext context, SKCanvas canvas, SKBitmap? bitmap, SKRect box, PlacedImage image, SKPaint? paint)
    {
        // The vector form of an SVG picture, or with none the bitmap PaintImage decoded.
        if (image.Vector is { } vector)
        {
            SkiaVectorDrawing.Draw(canvas, vector, box, image.Crop, image.Recolor, image.Opacity);
            return;
        }

        if (bitmap == null)
        {
            return;
        }

        if (image.Tile is not { } tile)
        {
            SkiaShapeDrawing.DrawCropped(canvas, bitmap, box, image.Crop, paint);
            return;
        }

        var (originX, originY) = tile.Origin(image.Width, image.Height);
        var placement = SKMatrix.CreateScale(P(context, tile.WidthPoints) / bitmap.Width, P(context, tile.HeightPoints) / bitmap.Height)
            .PostConcat(SKMatrix.CreateTranslation(box.Left + P(context, originX), box.Top + P(context, originY)));
        using var shader = SKShader.CreateBitmap(bitmap, SKShaderTileMode.Repeat, SKShaderTileMode.Repeat, placement);
        using var fill = paint?.Clone() ?? new SKPaint();
        fill.Shader = shader;
        canvas.DrawRect(box, fill);
    }

    static SKPath? ImageClip(PlacedImage image, SKRect box)
    {
        if (image.ClipSubpaths is { } contours)
        {
            var path = new SKPath();
            foreach (var contour in contours)
            {
                if (contour.Count < 3)
                {
                    continue;
                }

                for (var index = 0; index < contour.Count; index++)
                {
                    var point = new SKPoint(box.Left + (float) contour[index].X * box.Width, box.Top + (float) contour[index].Y * box.Height);
                    if (index == 0)
                    {
                        path.MoveTo(point);
                    }
                    else
                    {
                        path.LineTo(point);
                    }
                }

                path.Close();
            }

            return path;
        }

        if (image.ClipToEllipse)
        {
            var path = new SKPath();
            path.AddOval(box);
            return path;
        }

        return null;
    }

    // The picture's a:ln, stroked after the bitmap (PlacedImage.Outline) around the picture's box: a
    // band from its edge to the line width beyond it, or for a bevelled picture centred on the edge or
    // inside it, over the picture (ImageOutline). A picture that is cut has none here (Fragmenter.PlacePicture).
    static void PaintImageOutline(SkiaRenderContext context, SKCanvas canvas, PlacedImage image, SKRect box)
    {
        if (image.Outline is not { } outline)
        {
            return;
        }

        var strokeWidth = P(context, (float) outline.WidthPoints);
        var offset = P(context, (float) outline.PathOffset);
        using var strokePaint = new SKPaint
        {
            Color = SkiaShapeDrawing.ParseColor(outline.ColorHex, outline.Alpha),
            Style = SKPaintStyle.Stroke,
            StrokeWidth = strokeWidth,
            IsAntialias = true
        };
        SkiaShapeDrawing.Join(strokePaint, outline.Join);
        canvas.DrawRect(SKRect.Inflate(box, offset, offset), strokePaint);
    }

    // An inline shape group (a grouped drawing embedded in a run): its child shapes scaled from the group's
    // child coordinate space into the inline box, painted back to front with SkiaShapeDrawing's
    // colour/contour/primitive/picture helpers. The placed box is already in points with its top at Y
    // (the fragmenter set Y = baseline − height), so no baseline subtraction is needed.
    static void PaintInlineGroup(SkiaRenderContext context, SKCanvas canvas, PlacedImage placed)
    {
        var group = placed.ShapeGroup!;
        float pixelX = P(context, placed.X), pixelY = P(context, placed.Y), pixelWidth = P(context, placed.Width), pixelHeight = P(context, placed.Height);

        var sx = pixelWidth / (float) group.ChildExtentX;
        var sy = pixelHeight / (float) group.ChildExtentY;

        canvas.Save();
        if (group.RotationDegrees != 0)
        {
            canvas.RotateDegrees((float) group.RotationDegrees, pixelX + pixelWidth * (float) group.PivotX, pixelY + pixelHeight * (float) group.PivotY);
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

                using var linePaint = new SKPaint
                {
                    Color = SkiaShapeDrawing.ParseColor(shape.ColorHex, shape.LineAlpha),
                    Style = SKPaintStyle.Stroke,
                    StrokeWidth = (float) (shape.LineWidthEmu > 0 ? shape.LineWidthEmu / OoxmlUnits.EmusPerPointF : 0.75) * context.Scale,
                    // Flat unless the line declares a cap (GroupShape.SquareCap)
                    StrokeCap = shape.RoundCap ? SKStrokeCap.Round : shape.SquareCap ? SKStrokeCap.Square : SKStrokeCap.Butt,
                    IsAntialias = true
                };
                using var lineDash = Dash(linePaint, shape.LineDashPattern);
                canvas.DrawLine(startX, startY, endX, endY, linePaint);
                continue;
            }

            var isEllipse = shape.Geometry == GroupShapeGeometry.Ellipse;
            var rect = new SKRect(x1, y1, x1 + width, y1 + height);
            using var geometryPath = SkiaShapeDrawing.BuildGroupShapePath(shape, rect);

            if (shape.Shadow is { } shadow)
            {
                using var shadowPaint = new SKPaint
                {
                    Color = SkiaShapeDrawing.ParseColor(shadow.ColorHex, shadow.Alpha),
                    Style = SKPaintStyle.Fill,
                    IsAntialias = true
                };
                var offset = rect;
                offset.Offset((float) shadow.OffsetX * sx, (float) shadow.OffsetY * sy);
                using var shadowPath = SkiaShapeDrawing.BuildGroupShapePath(shape, offset);
                if (shadowPath != null)
                {
                    canvas.DrawPath(shadowPath, shadowPaint);
                }
                else
                {
                    SkiaShapeDrawing.DrawGeometry(canvas, offset, isEllipse, shadowPaint);
                }
            }

            if (shape.ImageData != null)
            {
                SkiaShapeDrawing.RenderGroupPicture(context, canvas, shape, rect, isEllipse);
            }
            else if (shape.FillColorHex is { } fillHex)
            {
                using var fillPaint = new SKPaint
                {
                    Color = SkiaShapeDrawing.ParseColor(fillHex, shape.FillAlpha),
                    Style = SKPaintStyle.Fill,
                    IsAntialias = true
                };
                if (geometryPath != null)
                {
                    canvas.DrawPath(geometryPath, fillPaint);
                }
                else
                {
                    SkiaShapeDrawing.DrawGeometry(canvas, rect, isEllipse, fillPaint);
                }
            }

            if (shape.LineWidthEmu > 0)
            {
                using var strokePaint = new SKPaint
                {
                    Color = SkiaShapeDrawing.ParseColor(shape.ColorHex, shape.LineAlpha),
                    Style = SKPaintStyle.Stroke,
                    StrokeWidth = (float) (shape.LineWidthEmu / OoxmlUnits.EmusPerPointF) * context.Scale,
                    StrokeCap = shape.RoundCap ? SKStrokeCap.Round : SKStrokeCap.Butt,
                    IsAntialias = true
                };
                SkiaShapeDrawing.Join(strokePaint, shape.LineJoin);
                using var strokeDash = Dash(strokePaint, shape.LineDashPattern);
                if (shape.OpenOutline &&
                    SkiaShapeDrawing.BuildGroupShapePath(shape, rect, close: false) is { } openPath)
                {
                    canvas.DrawPath(openPath, strokePaint);
                    openPath.Dispose();
                }
                else if (geometryPath != null)
                {
                    canvas.DrawPath(geometryPath, strokePaint);
                }
                else
                {
                    SkiaShapeDrawing.DrawGeometry(canvas, rect, isEllipse, strokePaint);
                }
            }
        }

        canvas.Restore();
    }

    // Gives a stroke its preset dash (a:prstDash): the pattern is in multiples of the stroke's own
    // width, and a dashed stroke ends each dash flat, as Word draws it. Returns the effect for the
    // caller to dispose, or null for a solid stroke.
    static SKPathEffect? Dash(SKPaint paint, IReadOnlyList<double>? pattern)
    {
        if (ShapeStroke.DashLengths(pattern, paint.StrokeWidth) is not { } lengths)
        {
            return null;
        }

        var effect = SKPathEffect.CreateDash(lengths, 0);
        paint.PathEffect = effect;
        paint.StrokeCap = SKStrokeCap.Butt;
        return effect;
    }

    // A behind-text floating shape: fill and outline of its freeform contours or its preset
    // rect/ellipse box. Fill is a solid colour, a gradient or a pattern. Image-fill shapes never reach
    // here — the Fragmenter routes them to PlacedImage — so ImageData is a defensive skip.
    static void PaintShape(SkiaRenderContext context, SKCanvas canvas, PlacedShape placed)
    {
        var shape = placed.Shape.Stroked();
        if (shape.ImageData is {Length: > 0})
        {
            return;
        }

        float x = P(context, placed.X), y = P(context, placed.Y), width = P(context, placed.Width), height = P(context, placed.Height);

        // A gradient's or a pattern's paint owns its shader and is disposed here; a solid fill and the outline
        // are reused paints owned by the context and must not be disposed.
        var gradient = shape.Gradient == null ? null : GradientPlacement.Of(shape.Gradient, shape, x, y, width, height);
        var shader = shape.Pattern != null
            ? SkiaShapeFill.Shader(shape.Pattern, context.Scale)
            : gradient is null or PlacedFanGradient
                ? null
                : SkiaShapeFill.Shader(gradient);
        var shaded = shader == null
            ? null
            : new SKPaint
            {
                Shader = shader,
                Style = SKPaintStyle.Fill,
                IsAntialias = true
            };

        // Both stand where the page has them, so a turned box's outline is turned under them and not the canvas
        if (shape.RotationDegrees != 0 &&
            shaded != null ||
            gradient is PlacedFanGradient)
        {
            shape = shape.Contoured();
        }

        if (gradient is PlacedFanGradient fan)
        {
            using var outline = SkiaShapeDrawing.BuildPolygonPath(shape, x, y, width, height);
            SkiaShapeFill.DrawFan(canvas, outline, fan);
        }

        // Honour the shape's fill/line opacity (a:alpha) — e.g. cover-letters/10's header banner is a 10%
        // accent tint that reads as near-white, not a solid panel. SkiaShapeDrawing.ParseColor applies the alpha.
        var fill = shaded ?? (gradient == null && shape.FillColorHex is { } fillHex ? context.GetReusableFillPaint(SkiaShapeDrawing.ParseColor(fillHex, shape.FillAlpha), antialias: true) : null);
        var line = shape.LineColorHex is { } lineHex ? context.GetReusableRulePaint(SkiaShapeDrawing.ParseColor(lineHex, shape.LineAlpha), P(context, ShapeStroke.WidthPoints(shape.LineWidthPoints))) : null;

        if (line != null)
        {
            SkiaShapeDrawing.Join(line, shape.LineJoin);
        }

        // The outline's preset dash. The paint is the context's shared one, so the effect comes off it
        // again below, before it is disposed.
        var lineDash = line == null ? null : Dash(line, shape.LineDashPattern);

        if (fill != null || line != null)
        {
            if (shape.Subpaths is {Count: > 0})
            {
                using var path = SkiaShapeDrawing.BuildPolygonPath(shape, x, y, width, height);
                if (fill != null)
                {
                    canvas.DrawPath(path, fill);
                }

                if (line != null)
                {
                    // The shared rule paint is butt-capped; a round-capped outline takes it round
                    // for this path only.
                    line.StrokeCap = shape.RoundCap ? SKStrokeCap.Round : SKStrokeCap.Butt;
                    canvas.DrawPath(path, line);
                    line.StrokeCap = SKStrokeCap.Butt;
                }
            }
            else
            {
                var rotated = shape.RotationDegrees != 0;
                if (rotated)
                {
                    canvas.Save();
                    canvas.RotateDegrees((float) shape.RotationDegrees, x + width / 2, y + height / 2);
                }

                if (shape.Preset == PresetShape.Ellipse)
                {
                    if (fill != null)
                    {
                        canvas.DrawOval(x + width / 2, y + height / 2, width / 2, height / 2, fill);
                    }

                    if (line != null)
                    {
                        canvas.DrawOval(x + width / 2, y + height / 2, width / 2, height / 2, line);
                    }
                }
                else
                {
                    if (fill != null)
                    {
                        canvas.DrawRect(x, y, width, height, fill);
                    }

                    if (line != null)
                    {
                        canvas.DrawRect(x, y, width, height, line);
                    }
                }

                if (rotated)
                {
                    canvas.Restore();
                }
            }
        }

        if (lineDash != null)
        {
            line!.PathEffect = null;
            lineDash.Dispose();
        }

        shaded?.Dispose();
        shader?.Dispose();
    }

    // A cell's shading, across the pixels Word gives it (BorderStroke.CellShadingSpan).
    static void ShadeCell(SkiaRenderContext context, SKCanvas canvas, PlacedTableRow row, PlacedCell cell)
    {
        var (x, width) = BorderStroke.CellShadingSpan(row, cell, PageStretch.Stretches(context.Stretch));
        Fill(context, canvas, x, cell.Y, width, cell.Height, cell.BackgroundColorHex);
    }

    // Each cell: shading first, then its content, then its borders on top — Word's cell paint order — with what
    // shows between the cells (PlacedTableRow.Gaps) under them all.
    // A row with text spilling over its neighbours shades every cell first (PlacedTableRow.ShadesFirst).
    static void PaintTableRow(SkiaRenderContext context, SKCanvas canvas, PlacedTableRow row)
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

            // Cell-anchored art overhangs the box freely (PlacedCell.Floats).
            foreach (var floating in cell.Floats)
            {
                PaintItem(context, canvas, floating);
            }

            // A clipping cell bounds only its CONTENT — the shading above and the borders below draw
            // in full, exactly as Excel draws a gridline over text it has cut off.
            var clipped = cell.ClipContent;
            if (clipped)
            {
                canvas.Save();
                canvas.ClipRect(new(
                    cell.ClipHorizontally ? P(context, cell.X - cell.ClipSpillLeft) : float.MinValue / 2,
                    cell.ClipVertically ? P(context, cell.Y) : float.MinValue / 2,
                    cell.ClipHorizontally ? P(context, cell.X + cell.Width + cell.ClipSpillRight) : float.MaxValue / 2,
                    cell.ClipVertically ? P(context, cell.Y + cell.Height) : float.MaxValue / 2));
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

    // w:tl2br runs from the top-left corner to the bottom-right, w:tr2bl from the top-right to the
    // bottom-left, each at its grid-floored width (BorderStroke.DiagonalThickness).
    static void PaintCellDiagonals(SkiaRenderContext context, SKCanvas canvas, PlacedCell cell, CellDiagonals diagonals)
    {
        float left = P(context, cell.X), top = P(context, cell.Y), right = P(context, cell.X + cell.Width), bottom = P(context, cell.Y + cell.Height);
        Diagonal(diagonals.Down, left, top, right, bottom);
        Diagonal(diagonals.Up, right, top, left, bottom);

        void Diagonal(BorderEdge edge, float x0, float y0, float x1, float y1)
        {
            if (BorderStroke.DiagonalThickness(edge) is > 0 and var thickness)
            {
                canvas.DrawLine(x0, y0, x1, y1, EdgePen(context, edge, thickness, BorderStroke.DashPattern(edge.Style, thickness), 1));
            }
        }
    }

    // A cell's edges in Word's cell geometry (BorderStroke.CellEdgeLines): the horizontals hang down from
    // their grid line, the verticals are centred on theirs, and every band is on the 120-dpi grid. A wave
    // draws its zigzags along its band.
    static void PaintCellEdges(SkiaRenderContext context, SKCanvas canvas, PlacedTableRow row, PlacedCell cell, CellBorders borders)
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
                canvas.DrawLine(from, at, to, at, pen);
            }
            else
            {
                canvas.DrawLine(at, from, at, to, pen);
            }
        }
    }

    // Strokes each visible edge of a box (a table cell or a paragraph border), same geometry either way.
    static void PaintEdges(SkiaRenderContext context, SKCanvas canvas, double x, double y, double width, double height, CellBorders borders, BorderStroke.Scope scope = BorderStroke.Scope.Paragraph)
    {
        float left = P(context, x), top = P(context, y), right = P(context, x + width), bottom = P(context, y + height);

        // A multi-line style (double, triple, the thin/thick pairs) strokes each of its lines in
        // turn, offset perpendicular to the edge; a single-line style yields one band at offset 0
        // and draws exactly where it always did.
        // Each edge is extended at an end where the PERPENDICULAR edge also draws, by half its own
        // thickness, so the two overlap and fill the corner square. Without it a butt-capped stroke
        // leaves a notch of half the width at every corner — invisible at 0.5pt, a 3px bite at 3pt.
        // Not extended where the neighbour is absent, so a top-only rule still spans exactly its box.
        var drawsLeft = BorderStroke.Draws(borders.Left);
        var drawsRight = BorderStroke.Draws(borders.Right);
        var drawsTop = BorderStroke.Draws(borders.Top);
        var drawsBottom = BorderStroke.Draws(borders.Bottom);

        StrokeEdge(context, canvas, borders.Top, horizontal: true, left, right, top, scope, outward: -1, drawsLeft, drawsRight);
        StrokeEdge(context, canvas, borders.Bottom, horizontal: true, left, right, bottom, scope, outward: 1, drawsLeft, drawsRight);
        StrokeEdge(context, canvas, borders.Left, horizontal: false, top, bottom, left, scope, outward: -1, drawsTop, drawsBottom);
        StrokeEdge(context, canvas, borders.Right, horizontal: false, top, bottom, right, scope, outward: 1, drawsTop, drawsBottom);
    }

    // Darkens a bevel band's colour. Shade is 1 for every ordinary border, so this is identity
    // except on threeDEngrave/threeDEmboss.
    static SKColor Shaded(SKColor color, double shade)
    {
        if (shade >= 1)
        {
            return color;
        }

        return new((byte) (color.Red * shade), (byte) (color.Green * shade), (byte) (color.Blue * shade), color.Alpha);
    }

    // A wave edge is a triangular zigzag of fixed geometry along its band rather than a solid one —
    // see BorderStroke.Waves. Each zigzag is one polyline about the band's centre line (at); the
    // shared vertex list keeps the backends drawing the same squiggle.
    static void StrokeWaves(SkiaRenderContext context, SKCanvas canvas, BorderEdge edge, BorderStroke.WaveBand[] waves, bool horizontal, float from, float to, float at)
    {
        var color = SkiaRenderContext.ParseColor(edge.ColorHex);
        foreach (var wave in waves)
        {
            var centre = at + P(context, wave.Offset);
            var pen = context.GetReusableRulePaint(color, P(context, wave.Thickness));
            using var path = new SKPath();
            var first = true;
            foreach (var (along, across) in BorderStroke.WavePoints(from, to, P(context, wave.Period), P(context, wave.Amplitude)))
            {
                var x = horizontal ? (float) along : centre + (float) across;
                var y = horizontal ? centre + (float) across : (float) along;
                if (first)
                {
                    path.MoveTo(x, y);
                    first = false;
                }
                else
                {
                    path.LineTo(x, y);
                }
            }

            if (!first)
            {
                canvas.DrawPath(path, pen);
            }
        }
    }

    // outward is -1 for the top/left edges and +1 for bottom/right: the direction that moves AWAY
    // from the box. The span grows by the same offset at both ends so this band meets the
    // perpendicular edges' matching band at the corner.
    static void StrokeEdge(SkiaRenderContext context, SKCanvas canvas, BorderEdge edge, bool horizontal, float from, float to, float at, BorderStroke.Scope scope, int outward, bool extendStart, bool extendEnd)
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

            // A wave's horizontals run across the corners and its verticals only between them, as
            // Word's tiles do (_probe_bdrwave), so two zigzags never cross in a corner.
            if (waves.Length > 0)
            {
                StrokeWaves(context, canvas, edge, waves, horizontal, horizontal ? start : from, horizontal ? end : to, line);
                continue;
            }

            // A dashed band's corners are solid and its pattern starts at the inner corner
            // (BorderStroke.DashSpans, _probe_dashes).
            if (BorderStroke.DashPattern(edge.Style, band.Thickness) is { } dash)
            {
                foreach (var span in BorderStroke.DashSpans(edge.Style, start, end, P(context, band.Thickness), horizontal, extendStart, extendEnd))
                {
                    Line(EdgePen(context, edge, band.Thickness, span.Solid ? null : dash, band.Shade), (float) span.From, (float) span.To);
                }

                continue;
            }

            Line(EdgePen(context, edge, band.Thickness, null, band.Shade), start, end);

            void Line(SKPaint pen, float lineStart, float lineEnd)
            {
                if (horizontal)
                {
                    canvas.DrawLine(lineStart, line, lineEnd, line, pen);
                }
                else
                {
                    canvas.DrawLine(line, lineStart, line, lineEnd, pen);
                }
            }
        }
    }

    static SKPaint EdgePen(SkiaRenderContext context, BorderEdge edge, double thickness, float[]? dashPoints, double shade)
    {
        // GetReusableRulePaint clears any previous PathEffect, so a solid edge needs no reset here.
        var pen = context.GetReusableRulePaint(Shaded(SkiaRenderContext.ParseColor(edge.ColorHex), shade), P(context, thickness));
        if (dashPoints != null)
        {
            var intervals = new float[dashPoints.Length];
            for (var i = 0; i < dashPoints.Length; i++)
            {
                intervals[i] = P(context, dashPoints[i]);
            }

            pen.PathEffect = context.GetDashEffect(intervals);
        }

        return pen;
    }
}
