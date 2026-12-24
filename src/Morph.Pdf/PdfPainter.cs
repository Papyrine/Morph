/// <summary>
/// Paints a backend-independent <see cref="LaidOutDocument"/> onto a PDF through Krilla — the layout
/// engine's first painter (<c>docs/layout-engine.md</c>, step 5). It performs **no** measurement and
/// **no** pagination: every page size, line and run position comes from the tree the <c>Fragmenter</c>
/// already produced, so a paint is a pure draw pass.
///
/// <para>Draws paragraph text (one <see cref="PlacedRun"/> per source run at the line's baseline, in its
/// resolved face and colour, each glyph at the advance the layout measured it at), tables (each
/// <see cref="PlacedCell"/>'s shading, content and borders), run decorations, list markers, tabs and
/// leaders, images, shapes and nested tables. <c>PdfRenderer</c> routes every document here.</para>
/// </summary>
static class PdfPainter
{
    // Resolution the WordArt raster is produced at. PDF is vector, so the shape has no natural pixel size;
    // 300 dpi keeps the embedded bitmap sharp in print without bloating the file.
    const int wordArtRasterDpi = 300;

    /// <summary>
    /// Paints at the default font settings. Prefer the overload taking a context when the conversion's
    /// font settings matter.
    /// </summary>
    public static byte[] Paint(LaidOutDocument document, string? fontDirectory)
    {
        using var context = NewContext(document, compatibility: null, fontWidthScale: 1, fontFallback: null, fontDirectory);
        Paint(document, context);
        return context.Document.Finish();
    }

    /// <summary>
    /// A context for <paramref name="document"/>, made for its first page (<see cref="NewContext(PageSettings, CompatibilitySettings?, double, Func{string, string?}?, string?)"/>).
    /// </summary>
    public static PdfRenderContext NewContext(
        LaidOutDocument document,
        CompatibilitySettings? compatibility,
        double fontWidthScale,
        Func<string, string?>? fontFallback,
        string? fontDirectory)
    {
        var pages = document.Pages;

        return NewContext(
            pages.Count > 0 ? pages[0].Settings : new(),
            compatibility,
            fontWidthScale,
            fontFallback,
            fontDirectory);
    }

    /// <summary>
    /// The context is created once for the fonts, caches and Krilla document. Each page's size comes
    /// from the tree, and positions are absolute, but the context's PageSettings, those of the
    /// document's first page, still place a change bar (half its left margin in) and bound a leader
    /// (its width), on every page drawn: a page range drawn from page 3 draws them as page 1 would.
    /// </summary>
    public static PdfRenderContext NewContext(
        PageSettings firstPage,
        CompatibilitySettings? compatibility,
        double fontWidthScale,
        Func<string, string?>? fontFallback,
        string? fontDirectory) =>
        new(firstPage,
            compatibility,
            fontWidthScale,
            fontFallback,
            fontDirectory);

    /// <summary>
    /// Draws the tree onto <paramref name="context"/>'s document, every page of it. The caller owns the
    /// context so it can resolve fonts with the conversion's own width scale, fallback and compatibility
    /// settings — the measurer already does, and a painter resolving a different face would draw text
    /// off its measured line.
    /// </summary>
    public static void Paint(
        LaidOutDocument document,
        PdfRenderContext context,
        bool rasterizeWordArt = true,
        Action<ExportWarning>? onWarning = null)
    {
        foreach (var page in document.Pages)
        {
            PaintPage(context, page, rasterizeWordArt, onWarning);
        }
    }

    /// <summary>
    /// Draws one page onto the end of <paramref name="context"/>'s document. Krilla compresses the
    /// page's content as the page ends, and keeps that until the document finishes, so
    /// <paramref name="laidOutPage"/> can go once this returns.
    /// </summary>
    public static void PaintPage(
        PdfRenderContext context,
        LaidOutPage laidOutPage,
        bool rasterizeWordArt = true,
        Action<ExportWarning>? onWarning = null)
    {
        var settings = laidOutPage.Settings;
        var width = settings.WidthPoints;
        var height = settings.HeightPoints;
        using var page = context.Document.StartPage((float) width, (float) height);
        var surface = page.Surface;
        context.Surface = surface;

        // Page background fill (w:background) behind everything — without it a dark-themed page's
        // white text lands invisibly on white.
        var background = settings.BackgroundColorHex;
        if (!string.IsNullOrEmpty(background))
        {
            PdfShapeDrawing.FillRectangle(context, surface, PdfRenderContext.ParseColor(background), 0, 0, width, height);
        }

        // Word prints a page one pixel of its 120-dpi grid larger each way than the paper
        // (PageStretch, SkiaPainter.PaintPage).
        context.Stretch = PageStretch.Of(settings, context.Compatibility);
        using var stretched = surface.PushTransform(Matrix3x2.CreateScale(context.Stretch.X, context.Stretch.Y));

        foreach (var item in laidOutPage.Items)
        {
            PaintItem(context, surface, item, rasterizeWordArt, onWarning);
        }

        // Decorative page borders (w:pgBorders) frame every page, over the content (Word's
        // default zOrder is front). Geometry is shared via PageBorders.EdgeRect.
        if (settings.PageBorders is {HasAnyBorder: true} pageBorders)
        {
            var (borderX, borderY, borderWidth, borderHeight) = pageBorders.EdgeRect(settings);
            PaintBorder(context, surface, new((float) borderX, (float) borderY, (float) borderWidth, (float) borderHeight, pageBorders.Edges), BorderStroke.Scope.Page);
        }

        context.Surface = null;
    }

    static void PaintItem(PdfRenderContext context, Surface surface, PlacedItem item, bool rasterizeWordArt = true, Action<ExportWarning>? onWarning = null)
    {
        switch (item)
        {
            case PlacedLine line:
                PaintLine(context, surface, line);
                break;
            case PlacedTableRow row:
                PaintTableRow(context, surface, row);
                break;
            case PlacedImage image:
            {
                using var unstretched = Unstretch(context, surface);
                PaintImage(context, surface, image);
                break;
            }
            case PlacedShape shape:
            {
                using var unstretched = Unstretch(context, surface);
                PaintShape(context, surface, shape);
                break;
            }
            case PlacedWordArt wordArt:
            {
                using var unstretched = Unstretch(context, surface);
                PaintWordArt(context, surface, wordArt, rasterizeWordArt, onWarning);
                break;
            }
            case PlacedShading shading:
                PdfShapeDrawing.FillRectangle(context, surface, PdfRenderContext.ParseColor(shading.ColorHex), shading.X, shading.Y, shading.Width, shading.Height);
                break;
            case PlacedBorder border:
                PaintBorder(context, surface, border);
                break;
            case PlacedRotatedGroup group:
                PaintRotatedGroup(context, surface, group, rasterizeWordArt, onWarning);
                break;
            case PlacedClipGroup clip:
                PaintClipGroup(context, surface, clip, rasterizeWordArt, onWarning);
                break;
            case PlacedScaledGroup scaled:
                PaintScaledGroup(context, surface, scaled, rasterizeWordArt, onWarning);
                break;
        }
    }

    // See SkiaPainter.PaintScaledGroup.
    static void PaintScaledGroup(PdfRenderContext context, Surface surface, PlacedScaledGroup group, bool rasterizeWordArt, Action<ExportWarning>? onWarning)
    {
        using var layer = surface.PushTransform(Matrix3x2.CreateScale(group.Scale) * Matrix3x2.CreateTranslation(group.X, group.Y));
        foreach (var item in group.Items)
        {
            PaintItem(context, surface, item, rasterizeWordArt, onWarning);
        }
    }

    // See SkiaPainter.PaintClipGroup.
    static void PaintClipGroup(PdfRenderContext context, Surface surface, PlacedClipGroup clip, bool rasterizeWordArt, Action<ExportWarning>? onWarning)
    {
        using var layer = PdfShapeDrawing.ClipRectangle(surface, clip.X, clip.Y, clip.Width, clip.Height);
        foreach (var item in clip.Items)
        {
            PaintItem(context, surface, item, rasterizeWordArt, onWarning);
        }
    }

    // See SkiaPainter.PaintRotatedGroup.
    static void PaintRotatedGroup(PdfRenderContext context, Surface surface, PlacedRotatedGroup group, bool rasterizeWordArt, Action<ExportWarning>? onWarning)
    {
        using var layer = PdfShapeDrawing.RotateAt(surface, group.RotationDegrees, group.X + group.Width / 2, group.Y + group.Height / 2);
        foreach (var item in group.Items)
        {
            PaintItem(context, surface, item, rasterizeWordArt, onWarning);
        }
    }

    // A warped WordArt figure. Krilla cannot draw the warp geometry, so a raster backend rasterizes the
    // shape to a transparent PNG (discovered reflectively, so Morph.Pdf keeps no compile-time dependency on
    // either engine) and the PNG is embedded. The PNG is the box surrounded by WordArtRasterPage.Padding on
    // every side, since several warps draw past the declared box, so the draw origin steps back by that
    // padding and the rectangle grows to match — leaving the box region at (X, Y) with the overflow
    // spilling onto the page. When no raster backend is present the text's outline is drawn as vector
    // paths instead (PdfWordArtDrawing), without its shadow, glow or reflection; the caller reserved its
    // height either way, so pagination is unaffected.
    static void PaintWordArt(PdfRenderContext context, Surface surface, PlacedWordArt wordArt, bool rasterizeWordArt, Action<ExportWarning>? onWarning)
    {
        if (!rasterizeWordArt)
        {
            // The conversion asked for no rasterized WordArt (a text-only or size-sensitive PDF), so the
            // warp is dropped rather than approximated. Its height was reserved either way, so the flow
            // below it is unaffected.
            return;
        }

        if (WordArtRasterizerFactory.TryGet() is not { } rasterizer)
        {
            // No raster backend: the text's outline is drawn as vector paths,
            // its effects left out.
            if (!PdfWordArtDrawing.Draw(context, surface, wordArt, onWarning))
            {
                onWarning?.Invoke(new(WarningKind.UnsupportedElement,
                    "WordArt could not be drawn in the PDF: no raster backend (Morph.Skia or Morph.ImageSharp) is loaded, and it could not be drawn as vector paths (its face has no glyph outlines, or its box or text is empty)."));
            }

            return;
        }

        var options = new WordArtRasterOptions
        {
            Dpi = wordArtRasterDpi,
            FontWidthScale = context.FontWidthScale,
            FontFallback = context.FontFallback,
            FontDirectory = context.FontDirectory,
            Deterministic = true
        };

        byte[]? png;
        try
        {
            png = rasterizer.Render(wordArt.Visual, options);
        }
        catch (Exception exception)
        {
            onWarning?.Invoke(
                new(
                    WarningKind.UnsupportedElement,
                    $"WordArt could not be rasterized for the PDF and was dropped: {exception.Message}"));
            return;
        }

        if (png == null)
        {
            return;
        }

        var pad = WordArtRasterPage.Padding(wordArt.Visual);
        PdfPicture.Of(context.GetImage(png))?.Draw(surface, wordArt.X - pad, wordArt.Y - pad, wordArt.Width + 2 * pad, wordArt.Height + 2 * pad);
    }

    static void PaintLine(PdfRenderContext context, Surface surface, PlacedLine line)
    {
        var ascent = line.Baseline - line.Y;

        // A revised line gets Word's change bar — see SkiaPainter.PaintLine.
        if (line.ChangeBar is var (barTop, barBottom))
        {
            var barX = context.PageSettings.MarginLeft / 2;
            PdfShapeDrawing.StrokeLine(surface, context.GetStroke(PdfColor.Black, 0.75), barX, barTop, barX, barBottom);
        }

        for (var runIndex = 0; runIndex < line.Runs.Count; runIndex++)
        {
            var run = line.Runs[runIndex];

            // A tab-leader filler fills its span with the leader (tiled glyph, or a baseline rule for
            // underscore) instead of text — its Text is empty.
            if (run.Leader != TabLeader.None)
            {
                DrawLeader(context, surface, run, line.Baseline);
                continue;
            }

            if (string.IsNullOrEmpty(run.Text))
            {
                continue;
            }

            var properties = run.Properties;
            var color = PdfRenderContext.ParseColor(properties.ColorHex);

            // Highlight (w:highlight / run shading) fills behind the glyphs, over the line box.
            if (!string.IsNullOrEmpty(properties.BackgroundColorHex))
            {
                PdfShapeDrawing.FillRectangle(context, surface, PdfRenderContext.ParseColor(properties.BackgroundColorHex), run.X, line.Y, run.Width, line.Height);
            }

            // A superscript or subscript sits off the line baseline by its shift (VerticalRunPosition).
            var baseline = line.Baseline - run.BaselineShift;
            // w:w stretches the run about its own start, glyphs and advances alike (SkiaPainter.PaintLine).
            Layer? scaled = null;
            if (properties.CharacterScalePercent != 100)
            {
                scaled = surface.PushTransform(Matrix3x2.CreateScale((float) (properties.CharacterScalePercent / 100), 1, new(run.X, baseline)));
            }

            DrawTracked(context, surface, run, color, baseline);
            scaled?.Dispose();

            // Underline below the baseline, strike through the x-height (TextDecorations).
            if (properties.Underline || properties.Strikethrough || properties.DoubleStrikethrough)
            {
                PaintDecorations(context, surface, run, properties, color, baseline, ascent);
            }

            // w:bdr — see SkiaPainter.PaintLine.
            if (properties.Border is { } runBorder &&
                BorderStroke.Draws(runBorder) &&
                BorderStroke.RunBorderSpan(line.Runs, runIndex) is var (spanX, spanWidth))
            {
                var (boxX, boxY, boxWidth, boxHeight) = BorderStroke.RunBorderBox(runBorder, spanX, spanWidth, line.Y, line.Height, BorderStroke.LinePad(line.Runs), !run.BorderInside);
                PaintRunBorder(context, surface, boxX, boxY, boxWidth, boxHeight, runBorder);
            }
        }

        foreach (var image in line.Images)
        {
            // An inline chart arrives drawn: its shapes and labels, placed (PlacedImage.Composed).
            if (image.Composed is { } composed)
            {
                foreach (var item in composed)
                {
                    PaintItem(context, surface, item);
                }

                continue;
            }

            using var unstretched = Unstretch(context, surface);
            PaintImage(context, surface, image);
        }
    }

    // Word leaves pictures, shapes and WordArt out of the page's stretch (PageStretch,
    // SkiaPainter.Unstretch): the inverse scale about the page's corner, until the layer is disposed.
    static Layer Unstretch(PdfRenderContext context, Surface surface)
    {
        var (x, y) = PageStretch.Unstretched(context.Stretch);
        return surface.PushTransform(Matrix3x2.CreateScale(x, y));
    }

    // The run's underline and strike rules — see SkiaPainter.PaintDecorations. PDF space is points. A
    // word's width is the face's own advances plus tracking, the steps DrawTracked draws by.
    static void PaintDecorations(PdfRenderContext context, Surface surface, PlacedRun run, RunProperties properties, PdfColor color, float baseline, float ascent)
    {
        var underlineColor = properties.UnderlineColorHex == null
            ? color
            : PdfRenderContext.ParseColor(properties.UnderlineColorHex);
        var face = context.GetFace(properties);
        var sizePoints = VerticalRunPosition.RenderSizePoints(properties);
        var rules = new List<TextDecorations.Rule>();
        var waves = new List<TextDecorations.Wave>();
        TextDecorations.Collect(
            properties,
            run.Text,
            run.X,
            run.Width,
            baseline,
            ascent,
            _ => run.PrefixWidth(_, prefix => (float) (Advance(face, prefix, sizePoints) + properties.CharacterSpacingPoints * prefix.Length)),
            rules,
            waves,
            run.Strike);
        foreach (var rule in rules)
        {
            using var shaded = Shaded(rule.IsStrike, rule.Box);
            PdfShapeDrawing.StrokeLine(surface, shaded == null ? context.GetStroke(rule.IsStrike ? color : underlineColor, rule.Thickness) : new(shaded, rule.Thickness), rule.X0, rule.Y, rule.X1, rule.Y);
        }

        foreach (var wave in waves)
        {
            if (PdfShapeDrawing.Polyline(wave.Points.Select(_ => ((double) _.X, (double) _.Y)).ToArray()) is { } path)
            {
                using var shaded = Shaded(false, wave.Box);
                PdfShapeDrawing.Stroke(surface, path, shaded == null ? context.GetStroke(underlineColor, wave.Thickness) : new(shaded, wave.Thickness));
            }
        }

        Paint? Shaded(bool strike, (float X, float Y, float Width, float Height) box) =>
            GradientPlacement.OfRule(TextDecorations.Gradient(properties, strike), box.X, box.Y, box.Width, box.Height) is { } gradient
                ? PdfShapeFill.Build(gradient)
                : null;
    }

    static double Advance(PdfFace face, string text, double sizePoints)
    {
        var metrics = face.Metrics;
        var total = 0d;
        var i = 0;
        while (i < text.Length)
        {
            var (_, units, length) = metrics.GlyphAt(text, i);
            total += units;
            i += length;
        }

        return total / metrics.UnitsPerEm * sizePoints;
    }

    // Draws a run's text as one glyph run, each glyph at the face's own advance for its character,
    // spread by w:spacing tracking (letter-spacing) and pulled by its kern. The run's placed width already
    // includes both (the canonical measurer kerned and tracked the advances), so a following run starts
    // past it. Glyphs map one to one onto characters through the face's cmap, as the measurer reads them,
    // so no shaping can move a glyph off the position the layout gave it. An emoji of several characters is
    // the one glyph the measurer took it for (FontMetrics.GlyphAt), and so is a ligature (PlacedRun.Glyphs).
    static void DrawTracked(PdfRenderContext context, Surface surface, PlacedRun run, PdfColor color, double baseline)
    {
        var (text, properties, penX) = (run.Text, run.Properties, (double) run.X);
        var face = context.GetFace(properties);
        var sizePoints = VerticalRunPosition.RenderSizePoints(properties);
        var positions = PlacedRun.Positions(run.GlyphX, text);
        var own = run.DrawnGlyphs(face.Metrics, context.FontWidthScale, _ => face.Metrics.GlyphId(_));
        var kernShifts = positions == null && own == null ? KernShifts(face, text, properties, context.FontWidthScale) : null;
        // A run drawn at Word's pen is drawn at the size Word draws its glyphs at (PlacedRun.GlyphFont).
        var glyphSize = positions == null || sizePoints <= 0 ? sizePoints : CanonicalTextMeasurer.DrawnEmPoints(sizePoints);
        var glyphs = own != null
            ? Own(face, own, glyphSize)
            : positions == null
                ? Glyphs(face, text, properties.CharacterSpacingPoints, sizePoints, kernShifts)
                : Placed(face, text, glyphSize, positions);
        if (glyphs.Count == 0)
        {
            return;
        }

        // The first glyph can stand off the run's start, as an emphasis mark does (EmphasisMarks).
        var startX = penX + (own?[0].X ?? positions?[0] ?? 0);

        // w14:shadow under the glyphs, offset along its direction (TextEffectGeometry), drawn crisp.
        if (TextEffectGeometry.DrawnShadow(properties) is { } shadow)
        {
            var (offsetX, offsetY) = TextEffectGeometry.ShadowOffset(shadow);
            surface.SetFill(context.GetFill(PdfRenderContext.ParseColor(shadow.ColorHex).WithAlpha(TextEffectGeometry.ShadowAlpha(shadow) / 255.0)));
            surface.SetStroke(null);
            surface.DrawGlyphs(new((float) (startX + offsetX), (float) (baseline + offsetY)), face.Font, (float) glyphSize, text, glyphs);
        }

        // The run's gradient where the layout puts it, or its colour
        using var shaded = run.StretchedGradient(baseline) switch
        {
            null => null,
            PlacedFanGradient fan => PdfShapeFill.Build(surface, fan, context.PageSettings.WidthPoints, context.PageSettings.HeightPoints),
            { } gradient => PdfShapeFill.Build(gradient)
        };
        surface.SetFill(shaded == null ? context.GetFill(color) : new Fill(shaded));

        // A bold run in a face that is not bold: the glyphs are filled and stroked, which thickens every
        // stem by the stroke's width (BoldSimulation) — the construction the raster painters use.
        if (properties.SyntheticBold != SyntheticBold.None)
        {
            var width = BoldSimulation.StrokeWidthPoints(properties.SyntheticBold, sizePoints, 0);
            surface.SetStroke((shaded == null ? context.GetStroke(color, width) : new(shaded, (float) width)) with
            {
                LineJoin = LineJoin.Miter
            });
        }
        else
        {
            surface.SetStroke(null);
        }

        // An italic run whose family bundles no italic face: shear the glyphs right about the
        // baseline by the Word-measured oblique.
        Layer? sheared = null;
        if (context.NeedsSyntheticItalic(properties))
        {
            var skew = (float) FontHelpers.SyntheticItalicSkew;
            sheared = surface.PushTransform(new(1, 0, -skew, 1, skew * (float) baseline, 0));
        }

        surface.DrawGlyphs(new((float) startX, (float) baseline), face.Font, (float) glyphSize, text, glyphs);

        // w14:textOutline: a stroke centred on the glyph outlines, over the fill.
        if (properties.Outline is { } outline)
        {
            surface.SetFill(null);
            surface.SetStroke(context.GetStroke(PdfRenderContext.ParseColor(outline.ColorHex), outline.WidthPoints) with
            {
                LineJoin = LineJoin.Round
            });
            surface.DrawGlyphs(new((float) startX, (float) baseline), face.Font, (float) glyphSize, text, glyphs);
        }

        sheared?.Dispose();
        surface.SetStroke(null);
    }

    // One glyph per character (FontMetrics.GlyphAt), advancing by the face's own advance plus the
    // tracking; a kern is the glyph's offset from where the advances alone put it.
    static List<Glyph> Glyphs(PdfFace face, string text, double trackingPoints, double sizePoints, double[]? kernShifts)
    {
        var metrics = face.Metrics;
        var unitsPerEm = face.Font.UnitsPerEm;
        var pointsToUnits = sizePoints > 0 ? unitsPerEm / sizePoints : 0;
        var glyphs = new List<Glyph>(text.Length);
        var i = 0;
        while (i < text.Length)
        {
            var (glyph, units, length) = metrics.GlyphAt(text, i);
            var advance = units * unitsPerEm / metrics.UnitsPerEm + trackingPoints * pointsToUnits;
            var offset = kernShifts == null ? 0 : kernShifts[i] * pointsToUnits;
            glyphs.Add(new(glyph, (float) advance, i, length, (float) offset));
            i += length;
        }

        return glyphs;
    }

    // One glyph per character of a run drawn at Word's pen (PlacedRun.GlyphX): the last glyph of each
    // cluster advances to where the next cluster starts, so every cluster starts where the layout put it,
    // its kern and tracking already in that; a glyph within a cluster (a combining mark's base) keeps the
    // face's own advance.
    static List<Glyph> Placed(PdfFace face, string text, double sizePoints, IReadOnlyList<float> positions)
    {
        var metrics = face.Metrics;
        var unitsPerEm = face.Font.UnitsPerEm;
        var pointsToUnits = sizePoints > 0 ? unitsPerEm / sizePoints : 0;
        var glyphs = new List<Glyph>(text.Length);
        var pen = (double) positions[0];
        var index = 0;
        while (index < text.Length)
        {
            var end = PlacedRun.ClusterEnd(positions, text, index);
            var character = index;
            while (character < end)
            {
                var (glyph, units, length) = metrics.GlyphAt(text, character);
                var own = units * sizePoints / metrics.UnitsPerEm;
                var last = character + length >= end;
                var advance = last && end < text.Length ? positions[end] - pen : own;
                glyphs.Add(new(glyph, (float) (advance * pointsToUnits), character, length));
                pen += advance;
                character += length;
            }

            index = end;
        }

        return glyphs;
    }

    // The glyphs of a run that has some of its own (PlacedRun.Glyphs), each advancing to where the next
    // stands. A glyph after the first of a character's counts as that character's too.
    static List<Glyph> Own(PdfFace face, IReadOnlyList<(GlyphCluster Cluster, float X)> own, double sizePoints)
    {
        var unitsPerEm = face.Font.UnitsPerEm;
        var pointsToUnits = sizePoints > 0 ? unitsPerEm / sizePoints : 0;
        var glyphs = new List<Glyph>(own.Count);
        var characters = own[0].Cluster;
        for (var index = 0; index < own.Count; index++)
        {
            var (cluster, x) = own[index];
            if (cluster.Length > 0)
            {
                characters = cluster;
            }

            var advance = index + 1 < own.Count
                ? (own[index + 1].X - x) * pointsToUnits
                : (double) face.Metrics.GlyphAdvanceUnits(cluster.Glyph) * unitsPerEm / face.Metrics.UnitsPerEm;
            glyphs.Add(new(cluster.Glyph, (float) advance, characters.Start, characters.Length));
        }

        return glyphs;
    }

    // The kern the layout gave each glyph of a run, at the face and size it was measured with (a
    // superscript's reduced size included), or null for a run that does not kern.
    static double[]? KernShifts(PdfFace face, string text, RunProperties properties, double fontWidthScale)
    {
        if (CanonicalParagraphMeasurer.Kerning(face.Metrics, properties) is not { } kerning)
        {
            return null;
        }

        return CanonicalTextMeasurer.KernShiftsPoints(face.Metrics, kerning, text, VerticalRunPosition.RenderSizePoints(properties), fontWidthScale);
    }

    // Fills a tab-leader gap: the leader glyph on Word's grid of the page (LeaderTiling), or for an
    // underscore or heavy leader a baseline rule across the underscores Word draws there.
    static void DrawLeader(PdfRenderContext context, Surface surface, PlacedRun run, double baseline)
    {
        if (run.Width <= 0)
        {
            return;
        }

        var color = PdfRenderContext.ParseColor(run.Properties.ColorHex);
        var fontSize = run.Properties.FontSizePoints;
        var leaderChar = LeaderTiling.Glyph(run.Leader);
        var face = context.GetFace(run.Properties);
        var sizePoints = VerticalRunPosition.RenderSizePoints(run.Properties);
        var glyphWidth = (double) face.Metrics.AdvanceUnits(leaderChar) / face.Metrics.UnitsPerEm * sizePoints;
        var pitch = LeaderTiling.PitchPoints(face.Metrics, leaderChar, sizePoints, glyphWidth);
        if (!LeaderTiling.TryGetRange(run.X, run.Width, pitch, context.PageSettings.WidthPoints, out var startX, out var count))
        {
            return;
        }

        if (LeaderTiling.IsRule(run.Leader))
        {
            var underscoreY = baseline + fontSize * 0.12;
            PdfShapeDrawing.StrokeLine(surface, context.GetStroke(color, Math.Max(0.5, fontSize / 16)), startX, underscoreY, startX + count * pitch, underscoreY);
            return;
        }

        // Each glyph tracked out from its own advance to the pitch.
        var text = new string(leaderChar, count);
        var glyphs = Glyphs(face, text, pitch - glyphWidth, sizePoints, null);
        surface.SetStroke(null)
            .SetFill(context.GetFill(color))
            .DrawGlyphs(new((float) startX, (float) baseline), face.Font, (float) sizePoints, text, glyphs);
    }

    static void PaintImage(PdfRenderContext context, Surface surface, PlacedImage image)
    {
        if (image.ShapeGroup is { } group)
        {
            PaintInlineGroup(context, surface, image, group);
            return;
        }

        // A picture stored as SVG is placed as a graphic of the paths the reader made of it
        // (PlacedImage.Vector), so it stays vector in the PDF and its raster fallback is not embedded
        // (see SkiaPainter.PaintImage). A translucent one keeps to its fallback when it has one: a
        // bitmap fades as a whole but a graphic only path by path.
        var vector = image.Opacity >= 1 || image.Data is not {Length: > 0} ? image.Vector : null;
        if (vector == null &&
            image.Data is not {Length: > 0})
        {
            return;
        }

        var picture = vector != null
            ? PdfPicture.Of(context, vector, image.Recolor, image.Opacity)
            : PdfPicture.Of(context.GetImage(image.Data!, image.Recolor, image.Opacity));
        if (picture == null)
        {
            // Undecodable image bytes: skip this image rather than fail the whole paint.
            return;
        }

        // a:xfrm transforms happen about the box centre, then draw; an ellipse/freeform clip is an
        // alternative (Word does not combine the two).
        if (Math.Abs(image.RotationDegrees) > 0.01 || image.FlipHorizontal || image.FlipVertical)
        {
            var centerX = image.X + image.Width / 2;
            var centerY = image.Y + image.Height / 2;
            Layer? rotated = null;
            if (Math.Abs(image.RotationDegrees) > 0.01)
            {
                rotated = PdfShapeDrawing.RotateAt(surface, image.RotationDegrees, centerX, centerY);
            }

            Layer? flipped = null;
            if (image.FlipHorizontal || image.FlipVertical)
            {
                flipped = surface.PushTransform(Matrix3x2.CreateScale(image.FlipHorizontal ? -1 : 1, image.FlipVertical ? -1 : 1, new(centerX, centerY)));
            }

            DrawIntoBox(surface, picture, image);
            PaintImageOutline(context, surface, image);
            flipped?.Dispose();
            rotated?.Dispose();
        }
        else if (image.ClipToEllipse ||
                 image.ClipSubpaths != null)
        {
            using (var builder = new PathBuilder())
            {
                if (image.ClipToEllipse)
                {
                    PdfShapeDrawing.AddEllipse(builder, image.X, image.Y, image.Width, image.Height);
                }
                else
                {
                    foreach (var contour in image.ClipSubpaths!)
                    {
                        if (contour.Count == 0)
                        {
                            continue;
                        }

                        for (var pointIndex = 0; pointIndex < contour.Count; pointIndex++)
                        {
                            var (unitX, unitY) = contour[pointIndex];
                            var x = (float) (image.X + unitX * image.Width);
                            var y = (float) (image.Y + unitY * image.Height);
                            if (pointIndex == 0)
                            {
                                builder.MoveTo(x, y);
                            }
                            else
                            {
                                builder.LineTo(x, y);
                            }
                        }

                        builder.Close();
                    }
                }

                using var clipPath = builder.Build();
                using (surface.PushClip(clipPath))
                {
                    DrawIntoBox(surface, picture, image);
                }
            }

            PaintImageOutline(context, surface, image);
        }
        else
        {
            DrawIntoBox(surface, picture, image);
            PaintImageOutline(context, surface, image);
        }
    }

    // The picture's a:ln (see SkiaPainter.PaintImageOutline).
    static void PaintImageOutline(PdfRenderContext context, Surface surface, PlacedImage image)
    {
        if (image.Outline is not { } outline)
        {
            return;
        }

        var offset = outline.PathOffset;
        var color = PdfRenderContext.ParseColor(outline.ColorHex).WithAlpha(outline.Alpha);
        PdfShapeDrawing.Stroke(
            surface,
            PdfShapeDrawing.Rectangle(image.X - offset, image.Y - offset, image.Width + 2 * offset, image.Height + 2 * offset),
            context.GetStroke(color, outline.WidthPoints));
    }

    // Draws the picture into its box, honouring a source-rectangle crop by enlarging the picture so its
    // visible sub-rectangle fills the box and clipping back.
    static void DrawIntoBox(Surface surface, PdfPicture picture, PlacedImage image)
    {
        // A tiled fill (see SkiaPainter.DrawPicture): the picture at the tile's size, corner after
        // corner, cut to the box. Each tile is drawn a hair past its own edges so a viewer's
        // antialiasing leaves no line where two meet. One too finely tiled falls through to the stretch.
        if (image.Tile is { } tile)
        {
            const int maxTiles = 4096;
            const double overlap = 0.05;
            var corners = tile.Corners(image.Width, image.Height).Take(maxTiles + 1).ToList();
            if (corners.Count is > 0 and <= maxTiles)
            {
                using var tiled = PdfShapeDrawing.ClipRectangle(surface, image.X, image.Y, image.Width, image.Height);
                foreach (var (cornerX, cornerY) in corners)
                {
                    picture.Draw(surface, image.X + cornerX, image.Y + cornerY, tile.WidthPoints + overlap, tile.HeightPoints + overlap);
                }

                return;
            }
        }

        if (image.Crop is {IsCropped: true} crop)
        {
            var (dx, dy, dw, dh) = crop.Expand(image.X, image.Y, image.Width, image.Height);
            using var clipped = PdfShapeDrawing.ClipRectangle(surface, image.X, image.Y, image.Width, image.Height);
            picture.Draw(surface, dx, dy, dw, dh);
        }
        else
        {
            picture.Draw(surface, image.X, image.Y, image.Width, image.Height);
        }
    }

    // An inline shape group (a grouped drawing embedded in a run): its child shapes scaled from the group's
    // child coordinate space into the inline box, painted back to front. The placed box is already in
    // points, its top at Y = baseline − height, so it is drawn directly.
    static void PaintInlineGroup(PdfRenderContext context, Surface surface, PlacedImage placed, InlineShapeGroup group)
    {
        var penX = placed.X;
        var top = placed.Y;
        var scaleX = placed.Width / group.ChildExtentX;
        var scaleY = placed.Height / group.ChildExtentY;

        Layer? rotated = null;
        if (group.RotationDegrees != 0)
        {
            rotated = PdfShapeDrawing.RotateAt(surface, group.RotationDegrees, penX + placed.Width * group.PivotX, top + placed.Height * group.PivotY);
        }

        foreach (var shape in group.Shapes)
        {
            var x = penX + shape.X * scaleX;
            var y = top + shape.Y * scaleY;
            var width = shape.Width * scaleX;
            var height = shape.Height * scaleY;

            if (shape.Geometry == GroupShapeGeometry.Line)
            {
                var startX = x;
                var startY = y;
                var endX = x + width;
                var endY = y + height;
                if (shape.FlipVertical)
                {
                    (startY, endY) = (endY, startY);
                }

                if (shape.FlipHorizontal)
                {
                    (startX, endX) = (endX, startX);
                }

                var strokeWidth = shape.LineWidthEmu > 0 ? shape.LineWidthEmu / OoxmlUnits.EmusPerPoint : 0.75;
                // Flat unless the line declares a cap (GroupShape.SquareCap), as the raster painters draw it
                var cap = shape.RoundCap ? LineCap.Round : shape.SquareCap ? LineCap.Square : LineCap.Butt;
                PdfShapeDrawing.StrokeLine(surface, PdfShapeDrawing.StrokePen(context, shape, strokeWidth, cap), startX, startY, endX, endY);
                continue;
            }

            var isEllipse = shape.Geometry == GroupShapeGeometry.Ellipse;

            if (shape.Shadow is { } shadow)
            {
                var shadowColor = PdfRenderContext.ParseColor(shadow.ColorHex).WithAlpha(shadow.Alpha);
                var shadowX = x + shadow.OffsetX * scaleX;
                var shadowY = y + shadow.OffsetY * scaleY;
                if (GroupShapePath(shape, shadowX, shadowY, width, height, isEllipse) is { } shadowPath)
                {
                    PdfShapeDrawing.Fill(surface, shadowPath, context.GetFill(shadowColor, GroupFillRule(shape)));
                }
            }

            if (shape.ImageData != null)
            {
                PdfShapeDrawing.DrawGroupPicture(context, surface, shape, x, y, width, height, isEllipse);
            }
            else if (shape.FillColorHex is { } fillHex &&
                     GroupShapePath(shape, x, y, width, height, isEllipse) is { } fillPath)
            {
                var color = PdfRenderContext.ParseColor(fillHex).WithAlpha(shape.FillAlpha);
                PdfShapeDrawing.Fill(surface, fillPath, context.GetFill(color, GroupFillRule(shape)));
            }

            if (shape.LineWidthEmu > 0)
            {
                var widthPoints = shape.LineWidthEmu / OoxmlUnits.EmusPerPoint;
                if (shape.OpenOutline &&
                    PdfShapeDrawing.BuildGroupShapePath(shape, x, y, width, height, close: false) is { } openPath)
                {
                    // An open stroke shows its ends, so it takes the declared cap rather than the
                    // square one the connector pieces need.
                    var pen = PdfShapeDrawing.StrokePen(context, shape, widthPoints, shape.RoundCap ? LineCap.Round : LineCap.Butt);
                    PdfShapeDrawing.Stroke(surface, openPath, pen);
                }
                else if (GroupShapePath(shape, x, y, width, height, isEllipse) is { } outlinePath)
                {
                    PdfShapeDrawing.Stroke(surface, outlinePath, PdfShapeDrawing.StrokePen(context, shape, widthPoints));
                }
            }
        }

        rotated?.Dispose();
    }

    // The group shape's outline: its contours when it has them, else its ellipse or rectangle.
    static PdfPath? GroupShapePath(GroupShape shape, double x, double y, double width, double height, bool isEllipse)
    {
        if (shape.Subpaths != null)
        {
            return PdfShapeDrawing.BuildGroupShapePath(shape, x, y, width, height);
        }

        if (isEllipse)
        {
            return PdfShapeDrawing.Ellipse(x, y, width, height);
        }

        return PdfShapeDrawing.Rectangle(x, y, width, height);
    }

    // Contours fill even-odd, which keeps ring shapes (frame) hollow.
    static FillRule GroupFillRule(GroupShape shape)
    {
        if (shape.Subpaths != null)
        {
            return FillRule.EvenOdd;
        }

        return FillRule.NonZero;
    }

    // A behind-text floating shape: fill and outline of either its freeform contours (subpaths, scaled from
    // the unit square into the box with flip/rotation baked in by BuildShapePath) or, absent those, its
    // preset box (rect or ellipse). The fill is a gradient, a pattern or a solid colour. An image-fill shape is
    // painted as a plain image by the body-float path, so it is skipped here.
    static void PaintShape(PdfRenderContext context, Surface surface, PlacedShape placed)
    {
        var shape = placed.Shape;
        if (shape.ImageData is {Length: > 0})
        {
            return;
        }

        // Honour the shape's fill/line opacity (a:alpha) — e.g. cover-letters/10's header banner is a 10%
        // accent tint that reads as near-white, not a solid panel.
        Fill? fill;
        var rule = shape.EvenOdd ? FillRule.EvenOdd : FillRule.NonZero;
        var gradient = shape.Gradient == null ? null : GradientPlacement.Of(shape.Gradient, shape, placed.X, placed.Y, placed.Width, placed.Height);
        using var shaded = shape.Pattern != null
            ? PdfShapeFill.Build(context, surface, shape.Pattern)
            : gradient is null or PlacedFanGradient
                ? null
                : PdfShapeFill.Build(gradient);
        if (gradient is PlacedFanGradient fan)
        {
            shape = shape.Contoured();
            using var outline = PdfShapeDrawing.BuildShapePath(shape, placed.X, placed.Y, placed.Width, placed.Height);
            PdfShapeFill.DrawFan(surface, outline, rule, fan);
            fill = null;
        }
        else if (shaded != null)
        {
            // A gradient and a pattern stand where the page has them, so a turned box's outline is turned
            // under them and not the surface
            if (shape.RotationDegrees != 0)
            {
                shape = shape.Contoured();
            }

            fill = new Fill(shaded, Rule: rule);
        }
        else if (shape.FillColorHex is { } fillHex)
        {
            fill = context.GetFill(PdfRenderContext.ParseColor(fillHex).WithAlpha(shape.FillAlpha), rule);
        }
        else
        {
            fill = null;
        }

        Stroke? stroke = null;
        if (shape.LineColorHex is { } lineHex)
        {
            var color = PdfRenderContext.ParseColor(lineHex).WithAlpha(shape.LineAlpha);
            stroke = PdfShapeDrawing.Dashed(context.GetStroke(color, ShapeStroke.WidthPoints(shape.LineWidthPoints), shape.RoundCap ? LineCap.Round : LineCap.Butt), shape.LineDashPattern);
        }

        if (fill == null &&
            stroke == null)
        {
            return;
        }

        if (shape.Subpaths is {Count: > 0})
        {
            Draw(PdfShapeDrawing.BuildShapePath(shape, placed.X, placed.Y, placed.Width, placed.Height));
            return;
        }

        // A preset box turns about its own centre (a contour has its rotation baked into its points).
        // Without this a rotated rectangle drew lying down: resumes/06's black strip up the page's left
        // edge, a 235x43pt rectangle turned 90°, came out as a wide bar across the top.
        Layer? turned = null;
        if (shape.RotationDegrees != 0)
        {
            turned = PdfShapeDrawing.RotateAt(surface, shape.RotationDegrees, placed.X + placed.Width / 2, placed.Y + placed.Height / 2);
        }

        if (shape.Preset == PresetShape.Ellipse)
        {
            Draw(PdfShapeDrawing.Ellipse(placed.X, placed.Y, placed.Width, placed.Height));
        }
        else
        {
            Draw(PdfShapeDrawing.Rectangle(placed.X, placed.Y, placed.Width, placed.Height));
        }

        turned?.Dispose();

        void Draw(PdfPath path)
        {
            using (path)
            {
                surface.SetFill(fill)
                    .SetStroke(stroke)
                    .DrawPath(path);
            }

            surface.SetStroke(null);
        }
    }

    // A cell's shading, across the pixels Word gives it (BorderStroke.CellShadingSpan).
    static void ShadeCell(PdfRenderContext context, Surface surface, PlacedTableRow row, PlacedCell cell)
    {
        var (x, width) = BorderStroke.CellShadingSpan(row, cell, PageStretch.Stretches(context.Stretch));
        PdfShapeDrawing.FillRectangle(context, surface, PdfRenderContext.ParseColor(cell.BackgroundColorHex!), x, cell.Y, width, cell.Height);
    }

    // Each cell: shading first, then its content, then its borders on top — Word's cell paint order.
    // A row with text spilling over its neighbours shades every cell first (PlacedTableRow.ShadesFirst).
    static void PaintTableRow(PdfRenderContext context, Surface surface, PlacedTableRow row)
    {
        foreach (var gap in row.Gaps)
        {
            PaintItem(context, surface, gap);
        }

        foreach (var fill in row.Fills)
        {
            PaintItem(context, surface, fill);
        }

        if (row.ShadesFirst)
        {
            foreach (var cell in row.Cells.Where(_ => !string.IsNullOrEmpty(_.BackgroundColorHex)))
            {
                ShadeCell(context, surface, row, cell);
            }
        }

        foreach (var cell in row.Cells)
        {
            if (!row.ShadesFirst &&
                !string.IsNullOrEmpty(cell.BackgroundColorHex))
            {
                ShadeCell(context, surface, row, cell);
            }

            foreach (var floating in cell.Floats)
            {
                PaintItem(context, surface, floating);
            }

            // See SkiaPainter.PaintTableRow — the clip bounds the content only, never the shading or
            // the borders.
            Layer? clip = null;
            if (cell.ClipContent)
            {
                var (clipX, clipWidth) = cell.ClipHorizontally
                    ? (cell.X - cell.ClipSpillLeft, cell.Width + cell.ClipSpillLeft + cell.ClipSpillRight)
                    : (-100000f, 200000f);
                var (clipY, clipHeight) = cell.ClipVertically
                    ? (cell.Y, cell.Height)
                    : (-100000f, 200000f);
                clip = PdfShapeDrawing.ClipRectangle(surface, clipX, clipY, clipWidth, clipHeight);
            }

            foreach (var content in cell.Content)
            {
                PaintItem(context, surface, content);
            }

            clip?.Dispose();

            if (cell.Borders is { } borders)
            {
                PaintCellBorders(context, surface, row, cell, borders);
            }

            if (cell.Diagonals is {HasAny: true} diagonals)
            {
                PaintCellDiagonals(context, surface, cell, diagonals);
            }
        }
    }

    // See SkiaPainter.PaintCellDiagonals.
    static void PaintCellDiagonals(PdfRenderContext context, Surface surface, PlacedCell cell, CellDiagonals diagonals)
    {
        double left = cell.X, top = cell.Y, right = cell.X + cell.Width, bottom = cell.Y + cell.Height;
        Diagonal(diagonals.Down, left, top, right, bottom);
        Diagonal(diagonals.Up, right, top, left, bottom);

        void Diagonal(BorderEdge edge, double x0, double y0, double x1, double y1)
        {
            if (BorderStroke.DiagonalThickness(edge) is > 0 and var thickness)
            {
                PdfShapeDrawing.StrokeLine(surface, EdgeStroke(context, edge, thickness, BorderStroke.DashPattern(edge.Style, thickness), 1), x0, y0, x1, y1);
            }
        }
    }

    // See SkiaPainter.PaintCellEdges — Word's cell geometry (BorderStroke.CellEdgeLines), a wave's zigzags
    // along its band.
    static void PaintCellBorders(PdfRenderContext context, Surface surface, PlacedTableRow row, PlacedCell cell, CellBorders borders)
    {
        foreach (var line in BorderStroke.CellEdgeLines(row, cell, borders, PageStretch.Stretches(context.Stretch)))
        {
            if (BorderStroke.Waves(line.Edge.Style) is {Length: > 0} waves)
            {
                StrokeWaves(context, surface, line.Edge, waves, line.Horizontal, line.From, line.To, line.At);
                continue;
            }

            var stroke = EdgeStroke(context, line.Edge, line.Thickness, line.Pattern, line.Shade);
            if (line.Horizontal)
            {
                PdfShapeDrawing.StrokeLine(surface, stroke, line.From, line.At, line.To, line.At);
            }
            else
            {
                PdfShapeDrawing.StrokeLine(surface, stroke, line.At, line.From, line.At, line.To);
            }
        }
    }

    // A paragraph border box: stroke each visible edge around the box the Fragmenter already expanded by
    // the edge spaces. Same edge geometry as a table cell, just around a paragraph rather than a cell.
    static void PaintBorder(PdfRenderContext context, Surface surface, PlacedBorder border, BorderStroke.Scope scope = BorderStroke.Scope.Paragraph)
    {
        float left = border.X, top = border.Y, right = border.X + border.Width, bottom = border.Y + border.Height;
        var borders = border.Borders;

        // See SkiaPainter.StrokeEdge — one band per line of a multi-line style, offset
        // perpendicular to the edge; single-line styles come back as one band at offset 0.
        // See SkiaPainter.PaintEdges — corner fill.
        var dl = BorderStroke.Draws(borders.Left);
        var dr = BorderStroke.Draws(borders.Right);
        var dt = BorderStroke.Draws(borders.Top);
        var db = BorderStroke.Draws(borders.Bottom);
        StrokeEdge(context, surface, borders.Top, horizontal: true, left, right, top, scope, outward: -1, extendStart: dl, extendEnd: dr);
        StrokeEdge(context, surface, borders.Bottom, horizontal: true, left, right, bottom, scope, outward: 1, extendStart: dl, extendEnd: dr);
        StrokeEdge(context, surface, borders.Left, horizontal: false, top, bottom, left, scope, outward: -1, extendStart: dt, extendEnd: db);
        StrokeEdge(context, surface, borders.Right, horizontal: false, top, bottom, right, scope, outward: 1, extendStart: dt, extendEnd: db);
    }

    // See SkiaPainter.StrokeWaves.
    static void StrokeWaves(PdfRenderContext context, Surface surface, BorderEdge edge, BorderStroke.WaveBand[] waves, bool horizontal, double from, double to, double at)
    {
        var color = PdfRenderContext.ParseColor(edge.ColorHex ?? "000000");
        foreach (var wave in waves)
        {
            var centre = at + wave.Offset;
            var points = new List<(double X, double Y)>();
            foreach (var (along, across) in BorderStroke.WavePoints(from, to, wave.Period, wave.Amplitude))
            {
                points.Add(horizontal ? (along, centre + across) : (centre + across, along));
            }

            if (PdfShapeDrawing.Polyline(points) is { } path)
            {
                PdfShapeDrawing.Stroke(surface, path, context.GetStroke(color, Math.Max(0.5, wave.Thickness)));
            }
        }
    }

    static void PaintRunBorder(PdfRenderContext context, Surface surface, double x, double y, double width, double height, BorderEdge edge)
    {
        double right = x + width, bottom = y + height;
        StrokeEdge(context, surface, edge, horizontal: true, x, right, y, outward: -1, extendStart: true, extendEnd: true);
        StrokeEdge(context, surface, edge, horizontal: true, x, right, bottom, outward: 1, extendStart: true, extendEnd: true);
        StrokeEdge(context, surface, edge, horizontal: false, y, bottom, x, outward: -1, extendStart: true, extendEnd: true);
        StrokeEdge(context, surface, edge, horizontal: false, y, bottom, right, outward: 1, extendStart: true, extendEnd: true);
    }

    // See SkiaPainter.StrokeEdge: outward is -1 for top/left and +1 for bottom/right, and the span
    // grows by the same offset so the bands close into concentric rectangles.
    static void StrokeEdge(PdfRenderContext context, Surface surface, BorderEdge edge, bool horizontal, double from, double to, double at, BorderStroke.Scope scope = BorderStroke.Scope.Paragraph, int outward = -1, bool extendStart = false, bool extendEnd = false)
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
            var half = band.Thickness / 2;
            var offset = band.Offset + shift;
            var line = at + outward * offset;
            var start = from - offset - (extendStart ? half : 0);
            var end = to + offset + (extendEnd ? half : 0);

            // A wave's verticals run only between its horizontals (SkiaPainter.StrokeEdge).
            if (waves.Length > 0)
            {
                StrokeWaves(context, surface, edge, waves, horizontal, horizontal ? start : from, horizontal ? end : to, line);
                continue;
            }

            // Solid corners, the pattern from the inner corner (SkiaPainter.StrokeEdge).
            if (BorderStroke.DashPattern(edge.Style, band.Thickness) is { } dash)
            {
                foreach (var span in BorderStroke.DashSpans(edge.Style, start, end, band.Thickness, horizontal, extendStart, extendEnd))
                {
                    Line(EdgeStroke(context, edge, band.Thickness, span.Solid ? null : dash, band.Shade), span.From, span.To);
                }

                continue;
            }

            Line(EdgeStroke(context, edge, band.Thickness, null, band.Shade), start, end);

            void Line(Stroke stroke, double lineStart, double lineEnd)
            {
                if (horizontal)
                {
                    PdfShapeDrawing.StrokeLine(surface, stroke, lineStart, line, lineEnd, line);
                }
                else
                {
                    PdfShapeDrawing.StrokeLine(surface, stroke, line, lineStart, line, lineEnd);
                }
            }
        }
    }

    // The dash pattern is in points, as Krilla takes it.
    static Stroke EdgeStroke(PdfRenderContext context, BorderEdge edge, double thickness, float[]? dashPoints, double shade) =>
        context.GetStroke(PdfRenderContext.ParseColor(edge.ColorHex ?? "000000").Shaded(shade), Math.Max(0.5, thickness), dash: dashPoints);
}
