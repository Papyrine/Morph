/// <summary>
/// WordArt drawn as vector paths, for a PDF made with no raster backend (Morph.Skia or Morph.ImageSharp)
/// loaded. The glyph outlines are read off the face (<see cref="GlyphOutlines"/>)
/// and filled in the WordArt's colour, its opacity in the fill's alpha:
/// <list type="bullet">
/// <item>an envelope warp (plain, as Word's watermark, wave, inflate, …) bends the line's outline onto its
/// envelope in the text rect (<see cref="WordArtEnvelope.Warp"/>), as the raster drawers do;</item>
/// <item>an arch or a circle places each glyph on its ellipse (<see cref="WordArtArch.Place"/>), turned
/// to its tangent;</item>
/// <item>any other transform sets the text straight, shrunk to fit and centred in the text rect.</item>
/// </list>
/// Shadow, glow and reflection need a raster backend and are left out, with a warning.
/// </summary>
static class PdfWordArtDrawing
{
    /// <summary>
    /// Draws <paramref name="wordArt"/>; false when its face has no outlines or the text no ink, and
    /// nothing was drawn.
    /// </summary>
    public static bool Draw(PdfRenderContext context, Surface surface, PlacedWordArt wordArt, Action<ExportWarning>? onWarning)
    {
        var visual = wordArt.Visual;
        var insets = visual.Insets;
        var left = (float) (wordArt.X + insets.Left);
        var top = (float) (wordArt.Y + insets.Top);
        var width = (float) (wordArt.Width - insets.Left - insets.Right);
        var height = (float) (wordArt.Height - insets.Top - insets.Bottom);
        if (width <= 0 ||
            height <= 0 ||
            string.IsNullOrWhiteSpace(visual.Text) ||
            context.GetOutlines(visual.FontFamily, visual.Bold, visual.Italic) is not { } outlines)
        {
            return false;
        }

        var fontSize = (float) (visual.FontSizePoints > 0 ? visual.FontSizePoints : 36);
        List<IReadOnlyList<(float X, float Y)>> contours;
        if (WordArtEnvelope.Covers(visual.Transform))
        {
            contours = [.. WordArtEnvelope.Warp(outlines.TextContours(visual.Text, fontSize), visual.Transform, visual.WarpAdjust, left, top, width, height)];
        }
        else if (WordArtArch.Covers(visual.Transform))
        {
            contours = Arch(context, outlines, visual, fontSize, left, top, width, height);
        }
        else
        {
            contours = Flat(outlines, visual.Text, fontSize, left, top, width, height);
        }

        if (contours.Count == 0)
        {
            return false;
        }

        if (visual.HasShadow ||
            visual.HasGlow ||
            visual.HasReflection)
        {
            onWarning?.Invoke(new(WarningKind.UnsupportedElement,
                "WordArt effects (shadow, glow, reflection) were left out of the PDF: no raster backend (Morph.Skia or Morph.ImageSharp) is loaded."));
        }

        // The fill's opacity is in its colour (AARRGGBB), so it fades the fill and not the outline; an
        // unfilled WordArt's fill is fully transparent and is not drawn at all.
        var fill = visual.FillColorHex is { } fillHex ? PdfRenderContext.ParseColor(fillHex) : PdfColor.Black;
        if (fill.Alpha > 0)
        {
            PdfShapeDrawing.Fill(surface, Path(contours), context.GetFill(fill, FillRule.NonZero));
        }

        if (visual is
            {
                OutlineColorHex: { } outlineHex,
                OutlineWidthPoints: > 0
            })
        {
            PdfShapeDrawing.Stroke(surface, Path(contours), PdfShapeDrawing.Joined(context.GetStroke(PdfRenderContext.ParseColor(outlineHex), visual.OutlineWidthPoints), visual.OutlineJoin));
        }

        return true;
    }

    // Each glyph on the arch's ellipse, as SkiaWordArtDrawer.TryRenderArch places it: the scale from the
    // ink height of the text at its declared size, the advances read off the face.
    static List<IReadOnlyList<(float X, float Y)>> Arch(
        PdfRenderContext context, GlyphOutlines outlines, IWordArtVisual visual, float fontSize,
        float left, float top, float width, float height)
    {
        var (_, inkTop, _, inkBottom) = Bounds(outlines.TextContours(visual.Text, fontSize));
        var inkHeight = inkBottom - inkTop;
        if (inkHeight <= 0)
        {
            return [];
        }

        var metrics = context.GetFace(visual.FontFamily, visual.Bold, visual.Italic).Metrics;
        var scale = WordArtArch.Scale(WordArtArch.ScaleSide(visual.Transform, width, height), inkHeight);
        var size = fontSize * scale;
        var glyphs = WordArtArch.Glyphs(visual.Text);
        var widening = BoldSimulation.For(visual.Bold, metrics) == SyntheticBold.None ? 0 : (float) BoldSimulation.AdvancePoints;
        var advances = glyphs
            .Select(_ => (float) _.EnumerateRunes().Sum(rune => metrics.AdvanceUnits(rune.Value)) / metrics.UnitsPerEm * size + widening)
            .ToList();
        var placements = WordArtArch.Place(
            advances, left, top, width, height, scale, WordArtArch.BaselineDepthEm(metrics) * size,
            visual.TextAlignment, visual.Transform);

        var result = new List<IReadOnlyList<(float X, float Y)>>();
        for (var index = 0; index < glyphs.Count; index++)
        {
            var (x, y, angle) = placements[index];
            var radians = angle * MathF.PI / 180;
            var cos = MathF.Cos(radians);
            var sin = MathF.Sin(radians);
            foreach (var contour in outlines.TextContours(glyphs[index], size))
            {
                result.Add(contour.Select(_ => (x + _.X * cos - _.Y * sin, y + _.X * sin + _.Y * cos)).ToList());
            }
        }

        return result;
    }

    // The text straight across the rect, shrunk to fit (never grown) and centred on its ink, as
    // SkiaWordArtDrawer.DrawFlatText draws it.
    static List<IReadOnlyList<(float X, float Y)>> Flat(
        GlyphOutlines outlines, string text, float fontSize, float left, float top, float width, float height)
    {
        var contours = outlines.TextContours(text, fontSize);
        var (inkLeft, inkTop, inkRight, inkBottom) = Bounds(contours);
        var inkWidth = inkRight - inkLeft;
        var inkHeight = inkBottom - inkTop;
        if (inkWidth <= 0 ||
            inkHeight <= 0)
        {
            return [];
        }

        var scale = Math.Min(1, Math.Min(width / inkWidth, height / inkHeight));
        var offsetX = left + (width - inkWidth * scale) / 2 - inkLeft * scale;
        var offsetY = top + (height - inkHeight * scale) / 2 - inkTop * scale;
        return contours
            .Select(IReadOnlyList<(float X, float Y)> (_) => _.Select(point => (offsetX + point.X * scale, offsetY + point.Y * scale)).ToList())
            .ToList();
    }

    static (float Left, float Top, float Right, float Bottom) Bounds(IEnumerable<IReadOnlyList<(float X, float Y)>> contours)
    {
        float left = float.MaxValue, top = float.MaxValue, right = float.MinValue, bottom = float.MinValue;
        foreach (var contour in contours)
        {
            foreach (var (x, y) in contour)
            {
                left = Math.Min(left, x);
                right = Math.Max(right, x);
                top = Math.Min(top, y);
                bottom = Math.Max(bottom, y);
            }
        }

        if (left > right)
        {
            return (0, 0, 0, 0);
        }

        return (left, top, right, bottom);
    }

    static PdfPath Path(IReadOnlyList<IReadOnlyList<(float X, float Y)>> contours)
    {
        using var builder = new PathBuilder();
        foreach (var contour in contours)
        {
            if (contour.Count < 2)
            {
                continue;
            }

            builder.MoveTo(contour[0].X, contour[0].Y);
            for (var index = 1; index < contour.Count; index++)
            {
                builder.LineTo(contour[index].X, contour[index].Y);
            }

            builder.Close();
        }

        return builder.Build();
    }
}
