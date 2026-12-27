/// <summary>
/// Writes one page of a <see cref="LaidOutDocument"/> as SVG markup for a browser to draw — the vector
/// counterpart of <see cref="ImageSharpPainter"/>, reading the same <see cref="PlacedItem"/> tree with the
/// same geometry helpers (<see cref="TextDecorations"/>, <see cref="BorderStroke"/>, <see cref="LeaderTiling"/>),
/// in the same order, so a page drawn either way puts its ink in the same places. The SVG is in points
/// (its <c>viewBox</c> is the page), so it scales to any zoom without being written again.
///
/// <para>Text is placed glyph by glyph: every character carries its own <c>x</c>, taken from the layout
/// SixLabors.Fonts gives the run — the layout <see cref="ImageSharpPainter"/> draws — so the browser's own
/// advances and kerning never move a glyph. The browser only rasterises, in the face
/// <c>fontFamily</c> names, which must be the face the context resolved (the viewer's Aptos).</para>
///
/// <para>A spike (the Morph.Blazor README, "Pages drawn as SVG"). A picture stored as SVG is written as the
/// paths <see cref="SvgDrawing"/> reads it into — the very paths <c>ImageSharpVectorDrawing</c> fills for
/// the raster painter — so the browser draws it, recoloured, cropped and cut as that painter does. A
/// raster picture the browser cannot be handed as it is — tiled, recoloured, in a format no browser
/// decodes — and warped WordArt are embedded as the bitmap the raster painter draws of them. A placed
/// item it does not know is listed in <see cref="SvgPage.Unsupported"/>, and the caller paints that page
/// as a PNG instead.</para>
/// </summary>
static class SvgPainter
{
    // Ids for clips and gradients must be unique in the whole HTML document the SVG lands in, not only
    // in this SVG: several pages share one id space.
    static long renders;

    public static SvgPage PaintPage(LaidOutPage page, ImageSharpRenderContext context, string fontFamily)
    {
        var writer = new Writer(context, fontFamily, $"m{Interlocked.Increment(ref renders)}x");
        writer.Page(page);
        return new(writer.Markup(), writer.Images, writer.Unsupported);
    }

    /// <summary>Empties the glyph positions kept across pages, to measure a page written from cold.</summary>
    internal static void ForgetGlyphs() => GlyphPositions.Clear();

    sealed class Writer(ImageSharpRenderContext context, string fontFamily, string idPrefix)
    {
        readonly StringBuilder svg = new(16384);
        readonly Dictionary<byte[], int> imageIndex = new(ReferenceEqualityComparer.Instance);

        // Each bitmap written on this page, so that a picture drawn many times alike is encoded once.
        readonly Dictionary<Image<Rgba32>, int> bitmapIndex = new(ReferenceEqualityComparer.Instance);

        // Each drawing written on this page, by its recolour and the scale it is drawn at: the id of its
        // first copy's paths and where that copy was placed. SvgDrawing.For hands out one instance per
        // picture part, as stable a key as the part's bytes.
        readonly Dictionary<(SvgDrawing Drawing, ImageRecolor? Recolor, double ScaleX, double ScaleY), (string Id, double OffsetX, double OffsetY)> drawings = [];
        int ids;

        // The page's PageStretch, set as the page starts.
        (float X, float Y) stretch = (1, 1);

        public List<byte[]> Images { get; } = [];
        public SortedSet<string> Unsupported { get; } = [];

        public string Markup() => svg.ToString();

        public void Page(LaidOutPage page)
        {
            var width = page.Settings.WidthPoints;
            var height = page.Settings.HeightPoints;
            svg.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 ");
            Number(width);
            svg.Append(' ');
            Number(height);
            // Ligatures off because a ligature is one glyph where the x list expects one per character; a run
            // that has some asks for them itself (Clusters).
            svg.Append("\" preserveAspectRatio=\"none\" style=\"font-family:'");
            svg.Append(fontFamily);
            svg.Append("';font-kerning:none;font-variant-ligatures:none;text-rendering:geometricPrecision\">");

            var background = page.Settings.BackgroundColorHex;
            svg.Append("<rect width=\"");
            Number(width);
            svg.Append("\" height=\"");
            Number(height);
            svg.Append('"');
            Paint("fill", string.IsNullOrEmpty(background) ? Color.White : ImageSharpRenderContext.ParseColor(background));
            svg.Append("/>");

            // Word prints a page one pixel of its 120-dpi grid larger each way than the paper
            // (PageStretch, ImageSharpPainter.PaintPage).
            stretch = PageStretch.Of(page.Settings, context.Compatibility);
            var stretches = PageStretch.Stretches(stretch);
            if (stretches)
            {
                Scale(stretch);
            }

            foreach (var item in page.Items)
            {
                Item(item);
            }

            if (page.Settings.PageBorders is {HasAnyBorder: true} pageBorders)
            {
                var (borderX, borderY, borderWidth, borderHeight) = pageBorders.EdgeRect(page.Settings);
                Edges(borderX, borderY, borderWidth, borderHeight, pageBorders.Edges, BorderStroke.Scope.Page);
            }

            if (stretches)
            {
                svg.Append("</g>");
            }

            svg.Append("</svg>");
        }

        void Item(PlacedItem item)
        {
            switch (item)
            {
                case PlacedLine line:
                    Line(line);
                    break;
                case PlacedTableRow row:
                    TableRow(row);
                    break;
                case PlacedImage image:
                    Picture(image);
                    break;
                case PlacedShape shape:
                    Unstretched(() => Shape(shape));
                    break;
                case PlacedWordArt wordArt:
                    Unstretched(() => WordArt(wordArt));
                    break;
                case PlacedShading shading:
                    Rect(shading.X, shading.Y, shading.Width, shading.Height, ImageSharpRenderContext.ParseColor(shading.ColorHex));
                    break;
                case PlacedBorder border:
                    Edges(border.X, border.Y, border.Width, border.Height, border.Borders);
                    break;
                case PlacedRotatedGroup group:
                    svg.Append("<g transform=\"rotate(");
                    Number(group.RotationDegrees);
                    svg.Append(' ');
                    Number(group.X + group.Width / 2);
                    svg.Append(' ');
                    Number(group.Y + group.Height / 2);
                    svg.Append(')');
                    if (group.IsMirrored)
                    {
                        svg.Append(" translate(");
                        Number(group.FlipHorizontal ? 2 * group.X + group.Width : 0);
                        svg.Append(' ');
                        Number(group.FlipVertical ? 2 * group.Y + group.Height : 0);
                        svg.Append(") scale(");
                        svg.Append(group.FlipHorizontal ? "-1 " : "1 ");
                        svg.Append(group.FlipVertical ? "-1)" : "1)");
                    }

                    svg.Append("\">");
                    foreach (var child in group.Items)
                    {
                        Item(child);
                    }

                    svg.Append("</g>");
                    break;
                case PlacedScaledGroup scaled:
                    svg.Append("<g transform=\"matrix(");
                    Number3(scaled.Scale);
                    svg.Append(" 0 0 ");
                    Number3(scaled.Scale);
                    svg.Append(' ');
                    Number(scaled.X);
                    svg.Append(' ');
                    Number(scaled.Y);
                    svg.Append(")\">");
                    foreach (var child in scaled.Items)
                    {
                        Item(child);
                    }

                    svg.Append("</g>");
                    break;
                case PlacedClipGroup {Figures: { } figures} clip:
                    var id = NextId();
                    svg.Append("<clipPath id=\"");
                    svg.Append(id);
                    svg.Append("\"><path d=\"");
                    foreach (var figure in figures)
                    {
                        Contour(figure.Select(_ => (clip.X + _.X, clip.Y + _.Y)));
                    }

                    svg.Append("\"/></clipPath><g clip-path=\"url(#");
                    svg.Append(id);
                    svg.Append(")\">");
                    foreach (var child in clip.Items)
                    {
                        Item(child);
                    }

                    svg.Append("</g>");
                    break;
                case PlacedClipGroup clip:
                    OpenClip(clip.X, clip.Y, clip.Width, clip.Height);
                    foreach (var child in clip.Items)
                    {
                        Item(child);
                    }

                    svg.Append("</svg>");
                    break;
                default:
                    Unsupported.Add(item.GetType().Name);
                    break;
            }
        }

        // A rectangular clip that needs no id: a nested viewport whose viewBox is its own box, so its
        // children keep page coordinates and are cut at its edges.
        void OpenClip(double x, double y, double width, double height)
        {
            svg.Append("<svg x=\"");
            Number(x);
            svg.Append("\" y=\"");
            Number(y);
            svg.Append("\" width=\"");
            Number(width);
            svg.Append("\" height=\"");
            Number(height);
            svg.Append("\" viewBox=\"");
            Number(x);
            svg.Append(' ');
            Number(y);
            svg.Append(' ');
            Number(width);
            svg.Append(' ');
            Number(height);
            svg.Append("\" preserveAspectRatio=\"none\" overflow=\"hidden\">");
        }

        void Line(PlacedLine line)
        {
            // Word's change bar beside a revised line (ImageSharpPainter.PaintLine).
            if (line.ChangeBar is var (barTop, barBottom))
            {
                var barX = context.PageSettings.MarginLeft / 2;
                Stroke(barX, barTop, barX, barBottom, Color.Black, 0.75, null);
            }

            var ascent = line.Baseline - line.Y;
            for (var runIndex = 0; runIndex < line.Runs.Count; runIndex++)
            {
                var run = line.Runs[runIndex];
                if (run.Leader != TabLeader.None)
                {
                    Leader(run, line.Baseline);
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
                    Rect(run.X, line.Y, run.Width, line.Height, ImageSharpRenderContext.ParseColor(properties.BackgroundColorHex));
                }

                var baseline = line.Baseline - run.BaselineShift;
                Text(run, baseline);

                if (properties.Underline || properties.Strikethrough || properties.DoubleStrikethrough)
                {
                    Decorations(run, properties, color, baseline, ascent);
                }

                if (properties.Border is { } runBorder &&
                    BorderStroke.Draws(runBorder) &&
                    BorderStroke.RunBorderSpan(line.Runs, runIndex) is var (spanX, spanWidth))
                {
                    var (boxX, boxY, boxWidth, boxHeight) = BorderStroke.RunBorderBox(runBorder, spanX, spanWidth, line.Y, line.Height, BorderStroke.LinePad(line.Runs), !run.BorderInside);
                    Edges(boxX, boxY, boxWidth, boxHeight, CellBorders.Uniform(runBorder));
                }
            }

            foreach (var image in line.Images)
            {
                Picture(image);
            }
        }

        // A picture, or the items painted for one (see SkiaPainter.PaintPicture).
        void Picture(PlacedImage image)
        {
            if ((image.Composed ?? context.SoftPictures.Drawn(image)) is { } items)
            {
                foreach (var item in items)
                {
                    Item(item);
                }

                return;
            }

            Unstretched(() => Image(image));
        }

        // Word leaves pictures, shapes and WordArt out of the page's stretch (PageStretch,
        // ImageSharpPainter.Unstretch): drawn in a group that undoes it about the page's corner.
        void Unstretched(Action write)
        {
            if (!PageStretch.Stretches(stretch))
            {
                write();
                return;
            }

            Scale(PageStretch.Unstretched(stretch));
            write();
            svg.Append("</g>");
        }

        void Scale((float X, float Y) factors)
        {
            svg.Append("<g transform=\"scale(");
            Fixed(factors.X, 1000000);
            svg.Append(' ');
            Fixed(factors.Y, 1000000);
            svg.Append(")\">");
        }

        // A run's glyphs, each at the pen position ImageSharpPainter.DrawTracked draws it at: the run's own
        // layout when it is untracked, one glyph at a time with the tracking added when it is.
        //
        // Spaces are left out. They draw nothing, every glyph after one carries its own x anyway, and a
        // browser does not keep them: Chromium drops a run's leading space even under white-space:pre, and
        // the x list then shifts onto the characters before their own — a space's width left for the
        // rest of the run.
        void Text(PlacedRun run, double baseline)
        {
            var (text, properties, penX, glyphX) = (run.Text, run.Properties, (double) run.X, run.GlyphX);
            if (!HasInk(text))
            {
                return;
            }

            var font = context.GetFont(glyphX == null ? properties : PlacedRun.GlyphFont(properties));
            var glyphs = ImageSharpPainter.DrawnGlyphs(context, run, font);

            // w14:shadow under the glyphs and w14:textOutline over them, as ImageSharpPainter draws them.
            if (TextEffectGeometry.DrawnShadow(properties) is { } shadow)
            {
                var (offsetX, offsetY) = TextEffectGeometry.ShadowOffset(shadow, properties.FontSizePoints);
                var shadowColor = ImageSharpRenderContext.ParseColor(shadow.ColorHex).WithAlpha(TextEffectGeometry.ShadowAlpha(shadow) / 255f);
                TextElement(text, properties, penX + offsetX, baseline + offsetY, shadowColor, null, glyphX, glyphs);
            }

            // Written before the text it fills, which it stands beside
            var paintId = run.StretchedGradient(baseline) switch
            {
                null => null,
                PlacedFanGradient fan => FanPattern(fan),
                { } gradient => Gradient(gradient)
            };
            var (drawnOutline, hollow) = TextEffectGeometry.DrawnOutline(properties);
            if (!hollow)
            {
                TextElement(text, properties, penX, baseline, null, null, glyphX, glyphs, paintId);
            }

            if (drawnOutline is { } outline)
            {
                TextElement(text, properties, penX, baseline, null, outline, glyphX, glyphs);
            }
        }

        void TextElement(string text, RunProperties properties, double penX, double baseline, Color? fillOverride, TextOutline? outlineOnly, IReadOnlyList<float>? glyphX, IReadOnlyList<(GlyphCluster Cluster, float X)>? glyphs = null, string? paintId = null)
        {
            // A run drawn at Word's pen (PlacedRun.GlyphX) puts each character where the layout says, at the
            // size Word draws it (PlacedRun.GlyphFont), as ImageSharpPainter.DrawTracked does.
            var placed = PlacedRun.Positions(glyphX, text);
            var font = context.GetFont(placed == null ? properties : PlacedRun.GlyphFont(properties));
            if (glyphs != null)
            {
                var outlined = new List<(ushort Glyph, float X)>();
                svg.Append("<text");
                Look();
                FeatureSettings(GlyphFeatures.Of(properties));
                svg.Append('>');
                Clusters(text, properties, glyphs, penX, outlined);
                svg.Append("</text>");
                if (outlined.Count > 0)
                {
                    svg.Append("<path d=\"");
                    Outlines(font, outlined, penX, baseline);
                    svg.Append('"');
                    Paints();
                    svg.Append("/>");
                }

                return;
            }

            var positions = placed ??
                            (properties.CharacterSpacingPoints == 0 || text.Length <= 1
                                ? GlyphPositions.Of(font, TextShaping.ResolveKerningMode(properties), text)
                                : Tracked(font, text, (float) properties.CharacterSpacingPoints));

            svg.Append("<text x=\"");
            var first = true;
            for (var index = 0; index < text.Length; index++)
            {
                // A surrogate pair is one character to the browser's list, positioned by its first half.
                if (Skipped(text[index]) ||
                    (char.IsLowSurrogate(text[index]) &&
                     index > 0))
                {
                    continue;
                }

                if (!first)
                {
                    svg.Append(' ');
                }

                first = false;
                Number(penX + positions[index]);
            }

            svg.Append('"');
            Look();
            svg.Append('>');
            Escape(text);
            svg.Append("</text>");

            void Look()
            {
                svg.Append(" y=\"");
                Number(baseline);
                svg.Append("\" font-size=\"");
                Number(font.Size);
                svg.Append('"');
                if (font.IsBold)
                {
                    svg.Append(" font-weight=\"700\"");
                }

                if (font.IsItalic)
                {
                    svg.Append(" font-style=\"italic\"");
                }

                Paints();
            }

            void Paints()
            {
                var color = fillOverride ?? ImageSharpRenderContext.ParseColor(properties.ColorHex);
                if (outlineOnly != null)
                {
                    svg.Append(" fill=\"none\"");
                    Paint("stroke", ImageSharpRenderContext.ParseColor(outlineOnly.ColorHex));
                    svg.Append(outlineOnly.Join.SvgAttributes);
                    svg.Append(" stroke-width=\"");
                    Number(outlineOnly.WidthPoints);
                    svg.Append('"');
                }
                else
                {
                    PaintOr("fill", color, paintId);
                }

                // A bold run in a face that is not bold: the outline is stroked as well (BoldSimulation).
                if (outlineOnly == null &&
                    properties.SyntheticBold != SyntheticBold.None)
                {
                    PaintOr("stroke", color, paintId);
                    svg.Append(" stroke-width=\"");
                    Number(BoldSimulation.StrokeWidthPoints(properties.SyntheticBold, VerticalRunPosition.RenderSizePoints(properties), 72.0 / context.Dpi));
                    svg.Append('"');
                }

                // The synthesised oblique and the w:w stretch as one matrix about the run's start and the
                // baseline, as ImageSharpPainter.DrawTracked builds it.
                var oblique = properties.Italic &&
                              !font.IsItalic;
                var scale = properties.CharacterScalePercent / 100;
                if (oblique || scale != 1)
                {
                    var skew = oblique ? FontHelpers.SyntheticItalicSkew : 0;
                    svg.Append(" transform=\"matrix(");
                    Number3(scale);
                    svg.Append(" 0 ");
                    Number3(-scale * skew);
                    svg.Append(" 1 ");
                    Number(scale * skew * baseline + penX * (1 - scale));
                    svg.Append(" 0)\"");
                }
            }
        }

        // The font features a run asks for, which win over the page's font-variant-ligatures.
        void FeatureSettings(GlyphFeatures features)
        {
            var before = " style=\"font-feature-settings:'";
            foreach (var tag in features.Tags)
            {
                svg.Append(before);
                svg.Append(tag);
                before = "','";
            }

            if (before == "','")
            {
                svg.Append("'\"");
            }
        }

        // The text of a run drawn by glyphs of its own (PlacedRun.Glyphs), for the browser to put the same
        // glyphs together from the same font: it joins the letters under one x and no others (Edge 143),
        // and draws the result as it draws the text beside it, where an outline comes out lighter. A glyph
        // that the letters around it chose (a contextual alternate) is not one the browser makes of that
        // letter alone, and is left for Outlines.
        void Clusters(string text, RunProperties properties, IReadOnlyList<(GlyphCluster Cluster, float X)> glyphs, double penX, List<(ushort Glyph, float X)> outlined)
        {
            var features = GlyphFeatures.Of(properties);
            var metrics = context.LayoutMetrics(properties.FontFamily, properties.Bold, properties.Italic)!;
            var letters = new StringBuilder();
            var separator = "";
            for (var index = 0; index < glyphs.Count;)
            {
                var (cluster, x) = glyphs[index];
                var end = index + 1;
                while (end < glyphs.Count &&
                       glyphs[end].Cluster.Length == 0)
                {
                    end++;
                }

                var characters = text.Substring(cluster.Start, cluster.Length);
                if (!HasInk(characters))
                {
                    index = end;
                    continue;
                }

                if (!IsMadeAlone(characters))
                {
                    for (; index < end; index++)
                    {
                        outlined.Add((glyphs[index].Cluster.Glyph, glyphs[index].X));
                    }

                    continue;
                }

                var joined = characters.Length > 1 &&
                             !char.IsHighSurrogate(characters[0]);
                if (joined)
                {
                    Close();
                }

                svg.Append(separator.Length == 0 ? "<tspan x=\"" : separator);
                Number(penX + x);
                separator = " ";
                letters.Append(characters);
                if (joined)
                {
                    Close();
                }

                index = end;

                bool IsMadeAlone(string alone)
                {
                    var made = metrics.Substitute(alone, features) ?? metrics.Glyphs(alone);
                    if (made.Count != end - index)
                    {
                        return false;
                    }

                    for (var offset = 0; offset < made.Count; offset++)
                    {
                        if (made[offset].Glyph != glyphs[index + offset].Cluster.Glyph)
                        {
                            return false;
                        }
                    }

                    return true;
                }
            }

            Close();

            void Close()
            {
                if (separator.Length == 0)
                {
                    return;
                }

                svg.Append("\">");
                Escape(letters.ToString());
                svg.Append("</tspan>");
                letters.Clear();
                separator = "";
            }
        }

        // Path data of glyphs, flattened at sixteen times the size they are written at.
        void Outlines(Font font, List<(ushort Glyph, float X)> glyphs, double penX, double baseline)
        {
            const int detail = 16;
            var ids = new ushort[glyphs.Count];
            var points = new Vector2[glyphs.Count];
            for (var index = 0; index < ids.Length; index++)
            {
                ids[index] = glyphs[index].Glyph;
                points[index] = new(glyphs[index].X * detail, 0);
            }

            var paths = TextBuilder.GeneratePaths(ids, points, new() {Font = font, Dpi = 72 * detail, TextBaseline = TextBaseline.Alphabetic});
            foreach (var path in paths)
            {
                foreach (var contour in path.Flatten())
                {
                    var command = 'M';
                    foreach (var point in contour.Points.Span)
                    {
                        svg.Append(command);
                        Number(penX + point.X / detail);
                        svg.Append(' ');
                        Number(baseline + point.Y / detail);
                        command = 'L';
                    }

                    svg.Append('Z');
                }
            }
        }

        // A space, or a control character, which is no character to a browser either.
        static bool Skipped(char ch) => ch <= ' ';

        static bool HasInk(string text)
        {
            foreach (var ch in text)
            {
                if (!Skipped(ch))
                {
                    return true;
                }
            }

            return false;
        }

        float[] Tracked(Font font, string text, float tracking)
        {
            var positions = new float[text.Length];
            var x = 0f;
            for (var index = 0; index < text.Length; index++)
            {
                var length = char.IsHighSurrogate(text[index]) &&
                             index + 1 < text.Length
                    ? 2
                    : 1;
                positions[index] = x;
                if (length == 2)
                {
                    positions[index + 1] = x;
                }

                x += context.MeasureText(font, text.AsSpan(index, length)) + tracking;
                index += length - 1;
            }

            return positions;
        }

        void Decorations(PlacedRun run, RunProperties properties, Color color, double baseline, double ascent)
        {
            var underlineColor = properties.UnderlineColorHex == null
                ? color
                : ImageSharpRenderContext.ParseColor(properties.UnderlineColorHex);
            var rules = new List<TextDecorations.Rule>();
            var waves = new List<TextDecorations.Wave>();
            var font = context.GetFont(properties);
            TextDecorations.Collect(properties, run.Text, run.X, run.Width, (float) baseline, (float) ascent, _ => run.PrefixWidth(_, prefix => (float) (context.MeasureText(font, prefix) + properties.CharacterSpacingPoints * prefix.Length)), rules, waves, run.Strike);
            foreach (var rule in rules)
            {
                var paintId = RulePaint(rule.IsStrike, rule.Box);
                Stroke(rule.X0, rule.Y, rule.X1, rule.Y, rule.IsStrike ? color : underlineColor, rule.Thickness, null, paintId);
            }

            foreach (var wave in waves)
            {
                var paintId = RulePaint(false, wave.Box);
                Polyline(wave.Points.Select(_ => ((double) _.X, (double) _.Y)), underlineColor, wave.Thickness, paintId);
            }

            string? RulePaint(bool strike, (float X, float Y, float Width, float Height) box) =>
                GradientPlacement.OfRule(TextDecorations.Gradient(properties, strike), box.X, box.Y, box.Width, box.Height) is { } gradient
                    ? Gradient(gradient)
                    : null;
        }

        void Leader(PlacedRun run, double baseline)
        {
            if (run.Width <= 0)
            {
                return;
            }

            var color = ImageSharpRenderContext.ParseColor(run.Properties.ColorHex);
            var fontSize = run.Properties.FontSizePoints;
            var leaderChar = LeaderTiling.Glyph(run.Leader);
            var font = context.GetFont(run.Properties);
            var pitch = LeaderTiling.PitchPoints(context, run, context.MeasureText(font, leaderChar.ToString()));
            if (!LeaderTiling.TryGetRange(run.X, run.Width, pitch, context.PageSettings.WidthPoints, out var startX, out var count))
            {
                return;
            }

            if (LeaderTiling.IsRule(run.Leader))
            {
                var underscoreY = baseline + fontSize * 0.12;
                Stroke(startX, underscoreY, startX + count * pitch, underscoreY, color, Math.Max(0.5, fontSize / 16), null);
                return;
            }

            // The leader's dots in one element, each at its own x on the page's grid.
            svg.Append("<text x=\"");
            for (var index = 0; index < count; index++)
            {
                if (index > 0)
                {
                    svg.Append(' ');
                }

                Number(startX + index * pitch);
            }

            svg.Append("\" y=\"");
            Number(baseline);
            svg.Append("\" font-size=\"");
            Number(font.Size);
            svg.Append('"');
            if (font.IsBold)
            {
                svg.Append(" font-weight=\"700\"");
            }

            if (font.IsItalic)
            {
                svg.Append(" font-style=\"italic\"");
            }

            Paint("fill", color);
            svg.Append('>');
            svg.Append(leaderChar, count);
            svg.Append("</text>");
        }

        // A warped WordArt figure is the rasteriser's bitmap, as ImageSharpPainter.PaintWordArt draws it:
        // the box with WordArtRasterPage.Padding on every side.
        void WordArt(PlacedWordArt wordArt)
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
            ImageElement(AddImage(png), wordArt.X - pad, wordArt.Y - pad, wordArt.Width + 2 * pad, wordArt.Height + 2 * pad, 1);
        }

        void Image(PlacedImage image)
        {
            if (image.ShapeGroup is { } group)
            {
                InlineGroup(image, group);
                return;
            }

            var vector = image.Vector;
            if (vector == null &&
                (image.Tile != null ||
                 image.Recolor != null ||
                 image.Data is { } raw &&
                 !Decodable(raw)))
            {
                RasterPicture(image);
                return;
            }

            // A drawing ignores a tile, as the raster painter's GetVectorImage does.
            var index = -1;
            if (vector == null)
            {
                if (image.Data is not { } data)
                {
                    return;
                }

                index = AddImage(data);
            }

            var centreX = image.X + image.Width / 2;
            var centreY = image.Y + image.Height / 2;
            var rotated = Math.Abs(image.RotationDegrees) > 0.01;
            var transformed = rotated || image.FlipHorizontal || image.FlipVertical;
            if (transformed)
            {
                // The flips mirror the picture before the turn spins it, both about the box's centre
                // (ImageSharpRenderContext.GetProcessedImage, and the box-centred placement after it).
                svg.Append("<g transform=\"");
                if (rotated)
                {
                    svg.Append("rotate(");
                    Number(image.RotationDegrees);
                    svg.Append(' ');
                    Number(centreX);
                    svg.Append(' ');
                    Number(centreY);
                    svg.Append(") ");
                }

                svg.Append("matrix(");
                svg.Append(image.FlipHorizontal ? "-1" : "1");
                svg.Append(" 0 0 ");
                svg.Append(image.FlipVertical ? "-1" : "1");
                svg.Append(' ');
                Number(image.FlipHorizontal ? 2 * centreX : 0);
                svg.Append(' ');
                Number(image.FlipVertical ? 2 * centreY : 0);
                svg.Append(")\">");
            }

            // The outline the picture is cut to, inside the turn and the flips so it goes with the picture.
            var cut = image.ClipToEllipse || image.ClipSubpaths != null;
            if (cut)
            {
                var id = NextId();
                svg.Append("<clipPath id=\"");
                svg.Append(id);
                svg.Append("\">");
                if (image.ClipSubpaths is { } contours)
                {
                    svg.Append("<path d=\"");
                    foreach (var contour in contours)
                    {
                        if (contour.Count >= 3)
                        {
                            Contour(contour.Select(_ => (image.X + _.X * image.Width, image.Y + _.Y * image.Height)));
                        }
                    }

                    svg.Append("\"/>");
                }
                else
                {
                    Ellipse(centreX, centreY, image.Width / 2, image.Height / 2);
                    svg.Append("/>");
                }

                svg.Append("</clipPath><g clip-path=\"url(#");
                svg.Append(id);
                svg.Append(")\">");
            }

            if (vector != null)
            {
                Drawing(vector, image.Recolor, image.X, image.Y, image.Width, image.Height, image.Crop, image.Opacity);
            }
            else if (image.Crop is {IsCropped: true} crop)
            {
                var (expandedX, expandedY, expandedWidth, expandedHeight) = crop.Expand(image.X, image.Y, image.Width, image.Height);
                OpenClip(image.X, image.Y, image.Width, image.Height);
                ImageElement(index, expandedX, expandedY, expandedWidth, expandedHeight, image.Opacity);
                svg.Append("</svg>");
            }
            else
            {
                ImageElement(index, image.X, image.Y, image.Width, image.Height, image.Opacity);
            }

            if (cut)
            {
                svg.Append("</g>");
            }

            Outline(image);
            if (transformed)
            {
                svg.Append("</g>");
            }
        }

        // A raster picture the browser cannot be handed as it is — a tiled or recoloured one, a format no
        // browser decodes: the bitmap ImageSharpPainter.PaintImage draws of it, at the context's DPI and at
        // the same pixel position, as a PNG of its own.
        void RasterPicture(PlacedImage image)
        {
            var width = (int) Math.Round(Pixels(image.Width));
            var height = (int) Math.Round(Pixels(image.Height));
            var cut = image.ClipToEllipse || image.ClipSubpaths != null;
            var rotation = cut ? 0 : (float) image.RotationDegrees;
            Image<Rgba32>? processed = null;
            if (image.Data is { } data)
            {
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

            var left = (int) Math.Round(Pixels(image.X));
            var top = (int) Math.Round(Pixels(image.Y));
            if (Math.Abs(image.RotationDegrees) > 0.01)
            {
                left = (int) Math.Round(Pixels(image.X + image.Width / 2) - processed.Width / 2f);
                top = (int) Math.Round(Pixels(image.Y + image.Height / 2) - processed.Height / 2f);
            }

            ImageElement(AddBitmap(processed), Points(left), Points(top), Points(processed.Width), Points(processed.Height), 1);
            Outline(image, image.RotationDegrees);
        }

        // A bitmap of the context's own, which hands out the one instance for each treatment of a picture.
        int AddBitmap(Image<Rgba32> bitmap)
        {
            if (!bitmapIndex.TryGetValue(bitmap, out var index))
            {
                var pixels = new byte[bitmap.Width * bitmap.Height * 4];
                bitmap.CopyPixelDataTo(pixels);
                using var png = new MemoryStream();
                PngWriter.Write(png, pixels, bitmap.Width, bitmap.Height, bitmap.Width * 4);
                index = AddImage(png.ToArray());
                bitmapIndex[bitmap] = index;
            }

            return index;
        }

        double Pixels(double points) => points * context.Dpi / 72.0;

        double Points(double pixels) => pixels * 72.0 / context.Dpi;

        void Outline(PlacedImage image, double rotationDegrees = 0)
        {
            // The picture's a:ln: a band around its box, outside it, or for a bevelled picture centred on
            // its edge or inside it (ImageSharpPainter.PaintImage).
            if (image.Outline is { } outline)
            {
                var strokeWidth = outline.WidthPoints;
                var offset = outline.PathOffset;
                svg.Append("<rect");
                if (Math.Abs(rotationDegrees) > 0.01)
                {
                    svg.Append(" transform=\"rotate(");
                    Number(rotationDegrees);
                    svg.Append(' ');
                    Number(image.X + image.Width / 2);
                    svg.Append(' ');
                    Number(image.Y + image.Height / 2);
                    svg.Append(")\"");
                }

                Attribute("x", image.X - offset);
                Attribute("y", image.Y - offset);
                Attribute("width", image.Width + 2 * offset);
                Attribute("height", image.Height + 2 * offset);
                svg.Append(" fill=\"none\"");
                Paint("stroke", ImageSharpShapeDrawing.ParseColor(outline.ColorHex, outline.Alpha));
                Attribute("stroke-width", strokeWidth);
                svg.Append(outline.Join.SvgBoxAttributes);
                svg.Append("/>");
            }
        }

        // An inline shape group, its children scaled from the group's own coordinates into the box
        // (ImageSharpPainter.PaintInlineGroup); the geometry comes from the same path builder, flattened.
        void InlineGroup(PlacedImage placed, InlineShapeGroup group)
        {
            var sx = placed.Width / group.ChildExtentX;
            var sy = placed.Height / group.ChildExtentY;
            var rotated = group.RotationDegrees != 0;
            if (rotated)
            {
                svg.Append("<g transform=\"rotate(");
                Number(group.RotationDegrees);
                svg.Append(' ');
                Number(placed.X + placed.Width * group.PivotX);
                svg.Append(' ');
                Number(placed.Y + placed.Height * group.PivotY);
                svg.Append(")\">");
            }

            foreach (var shape in group.Shapes)
            {
                var x1 = placed.X + shape.X * sx;
                var y1 = placed.Y + shape.Y * sy;
                var width = shape.Width * sx;
                var height = shape.Height * sy;
                if (shape.Geometry == GroupShapeGeometry.Line)
                {
                    var (startX, endX) = shape.FlipHorizontal ? (x1 + width, x1) : (x1, x1 + width);
                    var (startY, endY) = shape.FlipVertical ? (y1 + height, y1) : (y1, y1 + height);
                    var lineWidth = shape.LineWidthEmu > 0 ? shape.LineWidthEmu / OoxmlUnits.EmusPerPointF : 0.75;
                    svg.Append("<line");
                    Attribute("x1", startX);
                    Attribute("y1", startY);
                    Attribute("x2", endX);
                    Attribute("y2", endY);
                    Paint("stroke", ImageSharpShapeDrawing.ParseColor(shape.ColorHex, shape.LineAlpha));
                    Attribute("stroke-width", lineWidth);
                    Dash(shape.LineDashPattern, lineWidth);
                    // Flat unless the line declares a cap (GroupShape.SquareCap), as ImageSharpPainter draws it
                    svg.Append(shape.RoundCap ? " stroke-linecap=\"round\"" : shape.SquareCap ? " stroke-linecap=\"square\"" : " stroke-linecap=\"butt\"");
                    svg.Append("/>");
                    continue;
                }

                var isEllipse = shape.Geometry == GroupShapeGeometry.Ellipse;
                if (shape.Shadow is { } shadow)
                {
                    GroupGeometry(shape, x1 + shadow.OffsetX * sx, y1 + shadow.OffsetY * sy, width, height, isEllipse, close: true);
                    Paint("fill", ImageSharpShapeDrawing.ParseColor(shadow.ColorHex, shadow.Alpha));
                    svg.Append("/>");
                }

                if (shape.ImageData != null)
                {
                    GroupPicture(shape, x1, y1, width, height, isEllipse);
                }
                else if (shape.FillColorHex is { } fillHex)
                {
                    GroupGeometry(shape, x1, y1, width, height, isEllipse, close: true);
                    Paint("fill", ImageSharpShapeDrawing.ParseColor(fillHex, shape.FillAlpha));
                    svg.Append("/>");
                }

                if (shape.LineWidthEmu > 0)
                {
                    var strokeWidth = shape.LineWidthEmu / OoxmlUnits.EmusPerPointF;
                    GroupGeometry(shape, x1, y1, width, height, isEllipse, close: !shape.OpenOutline);
                    svg.Append(" fill=\"none\"");
                    Paint("stroke", ImageSharpShapeDrawing.ParseColor(shape.ColorHex, shape.LineAlpha));
                    Attribute("stroke-width", strokeWidth);
                    if (shape.LineDashPattern is not {Count: >= 2} &&
                        shape.RoundCap)
                    {
                        svg.Append(" stroke-linecap=\"round\"");
                    }

                    svg.Append(shape.SvgLineJoin);
                    Dash(shape.LineDashPattern, strokeWidth);
                    svg.Append("/>");
                }
            }

            if (rotated)
            {
                svg.Append("</g>");
            }
        }

        // A group's pic:pic in its child rectangle, cut to the shape's outline when that is an ellipse
        // (ImageSharpShapeDrawing.RenderGroupPicture): an SVG picture's drawing, the picture's own bytes
        // where the browser can take them, otherwise the bitmap the raster painter draws.
        void GroupPicture(GroupShape shape, double x, double y, double width, double height, bool isEllipse)
        {
            var vector = SvgDrawing.For(shape.ImageData, shape.ImageContentType);
            var bytes = shape.ImageContentType == "image/svg+xml"
                ? shape.ImageRasterFallbackData
                : shape.ImageData;
            if (vector == null &&
                bytes == null)
            {
                return;
            }

            string? clipId = null;
            if (isEllipse)
            {
                clipId = NextId();
                svg.Append("<clipPath id=\"");
                svg.Append(clipId);
                svg.Append("\">");
                GroupGeometry(shape, x, y, width, height, isEllipse, close: true);
                svg.Append("/></clipPath><g clip-path=\"url(#");
                svg.Append(clipId);
                svg.Append(")\">");
            }

            if (vector != null)
            {
                Drawing(vector, shape.ImageRecolor, x, y, width, height, shape.ImageCrop, shape.ImageOpacity);
            }
            else if (shape.ImageRecolor == null &&
                     Decodable(bytes!))
            {
                var index = AddImage(bytes!);
                if (shape.ImageCrop is {IsCropped: true} crop)
                {
                    var (expandedX, expandedY, expandedWidth, expandedHeight) = crop.Expand(x, y, width, height);
                    OpenClip(x, y, width, height);
                    ImageElement(index, expandedX, expandedY, expandedWidth, expandedHeight, shape.ImageOpacity);
                    svg.Append("</svg>");
                }
                else
                {
                    ImageElement(index, x, y, width, height, shape.ImageOpacity);
                }
            }
            else
            {
                var pixelWidth = (int) Pixels(width);
                var pixelHeight = (int) Pixels(height);
                var processed = context.GetProcessedImage(bytes!, pixelWidth, pixelHeight, shape.ImageCrop, shape.ImageRecolor, rotationDegrees: 0, opacity: shape.ImageOpacity);
                if (processed != null)
                {
                    ImageElement(AddBitmap(processed), Points((int) Pixels(x)), Points((int) Pixels(y)), Points(processed.Width), Points(processed.Height), 1);
                }
            }

            if (clipId != null)
            {
                svg.Append("</g>");
            }
        }

        // Opens the element for a group shape's outline, leaving it for the caller to paint and close.
        void GroupGeometry(GroupShape shape, double x, double y, double width, double height, bool isEllipse, bool close)
        {
            if (ImageSharpShapeDrawing.BuildGroupShapePath(shape, (float) x, (float) y, (float) width, (float) height, close) is { } path)
            {
                svg.Append("<path fill-rule=\"evenodd\" d=\"");
                foreach (var simple in path.Flatten())
                {
                    Contour(ToPoints(simple.Points.Span), simple.IsClosed);
                }

                svg.Append('"');
                return;
            }

            if (isEllipse)
            {
                Ellipse(x + width / 2, y + height / 2, width / 2, height / 2);
                return;
            }

            svg.Append("<rect");
            Attribute("x", x);
            Attribute("y", y);
            Attribute("width", width);
            Attribute("height", height);
        }

        static List<(double X, double Y)> ToPoints(ReadOnlySpan<PointF> points)
        {
            var list = new List<(double X, double Y)>(points.Length);
            foreach (var point in points)
            {
                list.Add((point.X, point.Y));
            }

            return list;
        }

        // A floating shape: its freeform contours (rotation already baked in) or its preset box turned
        // about its centre, filled solid, with a gradient or with a pattern, and outlined
        // (ImageSharpPainter.PaintShape).
        void Shape(PlacedShape placed)
        {
            var shape = placed.Shape.Stroked();
            if (shape.ImageData is {Length: > 0})
            {
                return;
            }

            double x = placed.X, y = placed.Y, width = placed.Width, height = placed.Height;
            string? paintId = null;
            var hasFill = shape.FillColorHex != null;
            var hasLine = shape.LineColorHex != null;
            if (shape.Gradient != null ||
                shape.Pattern != null)
            {
                var gradient = shape.Gradient == null ? null : GradientPlacement.Of(shape.Gradient, shape, x, y, width, height);

                // Both stand where the page has them, so a turned box's outline is turned under them
                if (shape.RotationDegrees != 0)
                {
                    shape = shape.Contoured();
                }

                if (gradient is PlacedFanGradient fan)
                {
                    Fan(shape, x, y, width, height, fan);
                    hasFill = false;
                }
                else
                {
                    paintId = gradient == null ? Pattern(shape.Pattern!) : Gradient(gradient);
                    hasFill = true;
                }
            }

            if (!hasFill &&
                !hasLine)
            {
                return;
            }

            Outline(shape, x, y, width, height);
            if (paintId != null)
            {
                svg.Append(" fill=\"url(#");
                svg.Append(paintId);
                svg.Append(")\"");
            }
            else if (hasFill)
            {
                Paint("fill", ImageSharpShapeDrawing.ParseColor(shape.FillColorHex!, shape.FillAlpha));
            }
            else
            {
                svg.Append(" fill=\"none\"");
            }

            if (shape.EvenOdd)
            {
                svg.Append(" fill-rule=\"evenodd\"");
            }

            if (shape.LineColorHex is { } lineHex)
            {
                var lineWidth = ShapeStroke.WidthPoints(shape.LineWidthPoints);
                Paint("stroke", ImageSharpShapeDrawing.ParseColor(lineHex, shape.LineAlpha));
                Attribute("stroke-width", lineWidth);
                Dash(shape.LineDashPattern, lineWidth);
                svg.Append(shape.SvgLineJoin);
                if (shape.RoundCap)
                {
                    svg.Append(" stroke-linecap=\"round\"");
                }
            }

            svg.Append("/>");
        }

        // The element of a shape's outline, without its fill and line and left open.
        void Outline(FloatingShapeElement shape, double x, double y, double width, double height)
        {
            if (shape.Subpaths is {Count: > 0})
            {
                var rotation = shape.RotationDegrees * Math.PI / 180.0;
                var cos = Math.Cos(rotation);
                var sin = Math.Sin(rotation);
                svg.Append("<path d=\"");
                foreach (var contour in shape.Subpaths)
                {
                    Contour(contour.Select(_ =>
                    {
                        var localX = (shape.FlipHorizontal ? 1 - _.X : _.X) * width - width / 2;
                        var localY = (shape.FlipVertical ? 1 - _.Y : _.Y) * height - height / 2;
                        return (x + width / 2 + localX * cos - localY * sin, y + height / 2 + localX * sin + localY * cos);
                    }), close: !shape.OpenOutline && contour.Count > 2);
                }

                svg.Append('"');
            }
            else
            {
                if (shape.Preset == PresetShape.Ellipse)
                {
                    Ellipse(x + width / 2, y + height / 2, width / 2, height / 2);
                }
                else
                {
                    // A path rather than a <rect>: a line drawn as a box of no height is a rect SVG does
                    // not render at all, where its outline is the line.
                    svg.Append("<path d=\"");
                    Contour([(x, y), (x + width, y), (x + width, y + height), (x, y + height)]);
                    svg.Append('"');
                }

                if (shape.RotationDegrees != 0)
                {
                    svg.Append(" transform=\"rotate(");
                    Number(shape.RotationDegrees);
                    svg.Append(' ');
                    Number(x + width / 2);
                    svg.Append(' ');
                    Number(y + height / 2);
                    svg.Append(")\"");
                }
            }
        }

        // ImageSharpPainter.BuildGradientBrush, for a gradient of one piece.
        string Gradient(PlacedGradient gradient)
        {
            var id = NextId();
            if (gradient is PlacedRadialGradient radial)
            {
                svg.Append("<radialGradient id=\"");
                svg.Append(id);
                svg.Append("\" gradientUnits=\"userSpaceOnUse\"");
                Attribute("cx", radial.Centre.X);
                Attribute("cy", radial.Centre.Y);
                Attribute("r", radial.Radius);
                Attribute3("fx", radial.Focus.X);
                Attribute3("fy", radial.Focus.Y);
                if (!radial.Shape.IsIdentity)
                {
                    svg.Append(" gradientTransform=\"matrix(");
                    Number3(radial.Shape.M11);
                    svg.Append(' ');
                    Number3(radial.Shape.M12);
                    svg.Append(' ');
                    Number3(radial.Shape.M21);
                    svg.Append(' ');
                    Number3(radial.Shape.M22);
                    svg.Append(' ');
                    Number3(radial.Shape.M31);
                    svg.Append(' ');
                    Number3(radial.Shape.M32);
                    svg.Append(")\"");
                }

                svg.Append('>');
                Stops(gradient);
                svg.Append("</radialGradient>");
                return id;
            }

            var linear = (PlacedLinearGradient) gradient;
            svg.Append("<linearGradient id=\"");
            svg.Append(id);
            Axis(linear.Start, linear.End);
            svg.Append('>');
            Stops(gradient);
            svg.Append("</linearGradient>");
            return id;
        }

        void Axis((double X, double Y) start, (double X, double Y) end)
        {
            svg.Append("\" gradientUnits=\"userSpaceOnUse\"");
            Attribute("x1", start.X);
            Attribute("y1", start.Y);
            Attribute("x2", end.X);
            Attribute("y2", end.Y);
        }

        void Stops(PlacedGradient gradient)
        {
            foreach (var stop in gradient.Stops)
            {
                svg.Append("<stop");
                Attribute3("offset", stop.Position);
                Paint("stop-color", ImageSharpShapeDrawing.ParseColor(stop.ColorHex, stop.Alpha));
                svg.Append("/>");
            }
        }

        // The pieces of a fan inside the shape's outline, their edges unsmoothed where they meet
        // (FanGradientBrush). They share one list of stops.
        void Fan(FloatingShapeElement shape, double x, double y, double width, double height, PlacedFanGradient fan)
        {
            var clipId = NextId();
            svg.Append("<clipPath id=\"");
            svg.Append(clipId);
            svg.Append("\">");
            Outline(shape, x, y, width, height);
            if (shape.EvenOdd)
            {
                svg.Append(" clip-rule=\"evenodd\"");
            }

            svg.Append("/></clipPath><g clip-path=\"url(#");
            svg.Append(clipId);
            svg.Append(")\" shape-rendering=\"crispEdges\">");
            Pieces(fan);
            svg.Append("</g>");
        }

        void Pieces(PlacedFanGradient fan)
        {
            var stopsId = NextId();
            svg.Append("<linearGradient id=\"");
            svg.Append(stopsId);
            svg.Append("\">");
            Stops(fan);
            svg.Append("</linearGradient>");
            foreach (var piece in fan.Pieces)
            {
                var id = NextId();
                svg.Append("<linearGradient id=\"");
                svg.Append(id);
                Axis(piece.Start, piece.End);
                svg.Append(" href=\"#");
                svg.Append(stopsId);
                svg.Append("\"/><path d=\"");
                Contour(piece.Outline);
                svg.Append("\" fill=\"url(#");
                svg.Append(id);
                svg.Append(")\"/>");
            }
        }

        // A fan for what is no outline to clip it by, a run's glyphs: its pieces as one cell that holds them all.
        string FanPattern(PlacedFanGradient fan)
        {
            var points = fan.Pieces.SelectMany(_ => _.Outline).ToList();
            var (left, top) = (points.Min(_ => _.X), points.Min(_ => _.Y));
            var (width, height) = (points.Max(_ => _.X) - left, points.Max(_ => _.Y) - top);
            var id = NextId();
            svg.Append("<pattern id=\"");
            svg.Append(id);
            svg.Append("\" patternUnits=\"userSpaceOnUse\"");
            Attribute("x", left);
            Attribute("y", top);
            Attribute("width", width);
            Attribute("height", height);

            // What is in a pattern is measured from the pattern's own corner; the view box makes it the page's
            svg.Append(" viewBox=\"");
            Number(left);
            svg.Append(' ');
            Number(top);
            svg.Append(' ');
            Number(width);
            svg.Append(' ');
            Number(height);
            svg.Append("\" preserveAspectRatio=\"none\" shape-rendering=\"crispEdges\">");
            Pieces(fan);
            svg.Append("</pattern>");
            return id;
        }

        // TiledPatternBrush: a cell the browser repeats from the page's corner.
        string Pattern(PatternFill pattern)
        {
            var id = NextId();
            svg.Append("<pattern id=\"");
            svg.Append(id);
            svg.Append("\" patternUnits=\"userSpaceOnUse\"");
            Attribute("width", PatternFill.CellPoints);
            Attribute("height", PatternFill.CellPoints);
            svg.Append('>');
            foreach (var (colorHex, alpha, rectangles) in pattern.Layers())
            {
                svg.Append("<path d=\"");
                foreach (var (left, top, across, down) in rectangles)
                {
                    const double side = PatternFill.PixelPoints;
                    Contour([(left * side, top * side), ((left + across) * side, top * side), ((left + across) * side, (top + down) * side), (left * side, (top + down) * side)]);
                }

                svg.Append('"');
                Paint("fill", ImageSharpShapeDrawing.ParseColor(colorHex, alpha));
                svg.Append("/>");
            }

            svg.Append("</pattern>");
            return id;
        }

        // As ImageSharpPainter.ShadeCell.
        void ShadeCell(PlacedTableRow row, PlacedCell cell)
        {
            var (x, width) = BorderStroke.CellShadingSpan(row, cell, PageStretch.Stretches(stretch));
            Rect(x, cell.Y, width, cell.Height, ImageSharpRenderContext.ParseColor(cell.BackgroundColorHex));
        }

        // As ImageSharpPainter.PaintTableRow, PlacedTableRow.ShadesFirst included.
        void TableRow(PlacedTableRow row)
        {
            foreach (var gap in row.Gaps)
            {
                Item(gap);
            }

            foreach (var fill in row.Fills)
            {
                Item(fill);
            }

            if (row.ShadesFirst)
            {
                foreach (var cell in row.Cells.Where(_ => !string.IsNullOrEmpty(_.BackgroundColorHex)))
                {
                    ShadeCell(row, cell);
                }
            }

            foreach (var cell in row.Cells)
            {
                if (!row.ShadesFirst &&
                    !string.IsNullOrEmpty(cell.BackgroundColorHex))
                {
                    ShadeCell(row, cell);
                }

                foreach (var floating in cell.Floats)
                {
                    Item(floating);
                }

                // The clip bounds the content only, never the shading or the borders.
                var clipped = cell.ClipContent;
                if (clipped)
                {
                    var (clipX, clipWidth) = cell.ClipHorizontally
                        ? (cell.X - cell.ClipSpillLeft, cell.Width + cell.ClipSpillLeft + cell.ClipSpillRight)
                        : (-100000d, 200000d);
                    var (clipY, clipHeight) = cell.ClipVertically
                        ? (cell.Y, cell.Height)
                        : (-100000d, 200000d);
                    OpenClip(clipX, clipY, clipWidth, clipHeight);
                }

                foreach (var content in cell.Content)
                {
                    Item(content);
                }

                if (clipped)
                {
                    svg.Append("</svg>");
                }

                if (cell.Borders is { } borders)
                {
                    CellEdges(row, cell, borders);
                }

                if (cell.Diagonals is {HasAny: true} diagonals)
                {
                    Diagonal(diagonals.Down, cell.X, cell.Y, cell.X + cell.Width, cell.Y + cell.Height);
                    Diagonal(diagonals.Up, cell.X + cell.Width, cell.Y, cell.X, cell.Y + cell.Height);
                }
            }
        }

        void Diagonal(BorderEdge edge, double x0, double y0, double x1, double y1)
        {
            if (BorderStroke.DiagonalThickness(edge) is > 0 and var thickness)
            {
                Stroke(x0, y0, x1, y1, Shaded(ImageSharpRenderContext.ParseColor(edge.ColorHex), 1), thickness, BorderStroke.DashPattern(edge.Style, thickness));
            }
        }

        // Word's cell geometry, a wave's zigzags along its band (ImageSharpPainter.PaintCellEdges).
        void CellEdges(PlacedTableRow row, PlacedCell cell, CellBorders borders)
        {
            foreach (var line in BorderStroke.CellEdgeLines(row, cell, borders, PageStretch.Stretches(stretch)))
            {
                if (BorderStroke.Waves(line.Edge.Style) is {Length: > 0} waves)
                {
                    Waves(line.Edge, waves, line.Horizontal, line.From, line.To, line.At);
                    continue;
                }

                var color = Shaded(ImageSharpRenderContext.ParseColor(line.Edge.ColorHex), line.Shade);
                var dash = line.Pattern;
                if (line.Horizontal)
                {
                    Stroke(line.From, line.At, line.To, line.At, color, line.Thickness, dash);
                }
                else
                {
                    Stroke(line.At, line.From, line.At, line.To, color, line.Thickness, dash);
                }
            }
        }

        void Edges(double x, double y, double width, double height, CellBorders borders, BorderStroke.Scope scope = BorderStroke.Scope.Paragraph)
        {
            double right = x + width, bottom = y + height;
            var drawsLeft = BorderStroke.Draws(borders.Left);
            var drawsRight = BorderStroke.Draws(borders.Right);
            var drawsTop = BorderStroke.Draws(borders.Top);
            var drawsBottom = BorderStroke.Draws(borders.Bottom);
            Edge(borders.Top, horizontal: true, x, right, y, scope, outward: -1, drawsLeft, drawsRight);
            Edge(borders.Bottom, horizontal: true, x, right, bottom, scope, outward: 1, drawsLeft, drawsRight);
            Edge(borders.Left, horizontal: false, y, bottom, x, scope, outward: -1, drawsTop, drawsBottom);
            Edge(borders.Right, horizontal: false, y, bottom, right, scope, outward: 1, drawsTop, drawsBottom);
        }

        // ImageSharpPainter.StrokeEdge: one band per line of a multi-line style, offset away from the box,
        // each grown at both ends to meet the perpendicular edges' matching band.
        void Edge(BorderEdge edge, bool horizontal, double from, double to, double at, BorderStroke.Scope scope, int outward, bool extendStart, bool extendEnd)
        {
            if (!BorderStroke.Draws(edge))
            {
                return;
            }

            var waves = BorderStroke.Waves(edge.Style);
            var bands = BorderStroke.Bands(edge.Style, edge.WidthPoints, scope, trailingEdge: outward > 0);
            var shift = BorderStroke.OutwardShift(bands, scope);
            var baseColor = ImageSharpRenderContext.ParseColor(edge.ColorHex);
            foreach (var band in bands)
            {
                var offset = band.Offset + shift;
                var half = band.Thickness / 2;
                var line = at + outward * offset;
                var start = from - offset - (extendStart ? half : 0);
                var end = to + offset + (extendEnd ? half : 0);

                // A wave's verticals run only between its horizontals (SkiaPainter.StrokeEdge).
                if (waves.Length > 0)
                {
                    Waves(edge, waves, horizontal, horizontal ? start : from, horizontal ? end : to, line);
                    continue;
                }

                var color = Shaded(baseColor, band.Shade);

                // Solid corners, the pattern from the inner corner (SkiaPainter.StrokeEdge).
                if (BorderStroke.DashPattern(edge.Style, band.Thickness) is { } dash)
                {
                    foreach (var span in BorderStroke.DashSpans(edge.Style, start, end, band.Thickness, horizontal, extendStart, extendEnd))
                    {
                        Line(span.From, span.To, span.Solid ? null : dash);
                    }

                    continue;
                }

                Line(start, end, null);

                void Line(double lineStart, double lineEnd, float[]? pattern)
                {
                    if (horizontal)
                    {
                        Stroke(lineStart, line, lineEnd, line, color, band.Thickness, pattern);
                    }
                    else
                    {
                        Stroke(line, lineStart, line, lineEnd, color, band.Thickness, pattern);
                    }
                }
            }
        }

        void Waves(BorderEdge edge, BorderStroke.WaveBand[] waves, bool horizontal, double from, double to, double at)
        {
            var color = ImageSharpRenderContext.ParseColor(edge.ColorHex);
            foreach (var wave in waves)
            {
                var centre = at + wave.Offset;
                var points = BorderStroke.WavePoints(from, to, wave.Period, wave.Amplitude)
                    .Select(_ => horizontal ? (_.Along, centre + _.Across) : (centre + _.Across, _.Along))
                    .ToList();
                if (points.Count > 1)
                {
                    Polyline(points, color, wave.Thickness);
                }
            }
        }

        static Color Shaded(Color color, double shade)
        {
            if (shade >= 1)
            {
                return color;
            }

            var pixel = color.ToPixel<Rgba32>();
            return Color.FromPixel(new Rgba32((byte) (pixel.R * shade), (byte) (pixel.G * shade), (byte) (pixel.B * shade), pixel.A));
        }

        // Primitives

        // A straight stroke: an axis-aligned solid one as the rectangle it covers, which a browser fills
        // without a stroker; anything else as a line with butt ends, ImageSharp's default.
        void Stroke(double x0, double y0, double x1, double y1, Color color, double thickness, float[]? dash, string? paintId = null)
        {
            if (thickness <= 0)
            {
                return;
            }

            if (dash == null &&
                (y0 == y1 || x0 == x1))
            {
                if (y0 == y1)
                {
                    Rect(Math.Min(x0, x1), y0 - thickness / 2, Math.Abs(x1 - x0), thickness, color, paintId);
                }
                else
                {
                    Rect(x0 - thickness / 2, Math.Min(y0, y1), thickness, Math.Abs(y1 - y0), color);
                }

                return;
            }

            svg.Append("<line");
            Attribute("x1", x0);
            Attribute("y1", y0);
            Attribute("x2", x1);
            Attribute("y2", y1);
            Paint("stroke", color);
            Attribute("stroke-width", thickness);
            if (dash != null)
            {
                svg.Append(" stroke-dasharray=\"");
                for (var index = 0; index < dash.Length; index++)
                {
                    if (index > 0)
                    {
                        svg.Append(' ');
                    }

                    Number(dash[index]);
                }

                svg.Append('"');
            }

            svg.Append("/>");
        }

        // A preset dash (a:prstDash) is declared in multiples of the stroke's width.
        void Dash(IReadOnlyList<double>? pattern, double strokeWidth)
        {
            if (pattern is not {Count: >= 2} || strokeWidth <= 0)
            {
                return;
            }

            svg.Append(" stroke-dasharray=\"");
            for (var index = 0; index < pattern.Count; index++)
            {
                if (index > 0)
                {
                    svg.Append(' ');
                }

                Number(pattern[index] * strokeWidth);
            }

            svg.Append('"');
        }

        void Polyline(IEnumerable<(double X, double Y)> points, Color color, double thickness, string? paintId = null)
        {
            svg.Append("<polyline fill=\"none\" points=\"");
            var first = true;
            foreach (var (x, y) in points)
            {
                if (!first)
                {
                    svg.Append(' ');
                }

                first = false;
                Number(x);
                svg.Append(',');
                Number(y);
            }

            svg.Append('"');
            PaintOr("stroke", color, paintId);
            Attribute("stroke-width", thickness);
            svg.Append("/>");
        }

        void Contour(IEnumerable<(double X, double Y)> points, bool close = true)
        {
            var first = true;
            foreach (var (x, y) in points)
            {
                svg.Append(first ? 'M' : 'L');
                first = false;
                Number(x);
                svg.Append(' ');
                Number(y);
            }

            if (!first &&
                close)
            {
                svg.Append('Z');
            }
        }

        // Opens an ellipse, leaving it for the caller to paint and close.
        void Ellipse(double centreX, double centreY, double radiusX, double radiusY)
        {
            svg.Append("<ellipse");
            Attribute("cx", centreX);
            Attribute("cy", centreY);
            Attribute("rx", radiusX);
            Attribute("ry", radiusY);
        }

        void Rect(double x, double y, double width, double height, Color color, string? paintId = null)
        {
            if (width <= 0 || height <= 0)
            {
                return;
            }

            svg.Append("<rect");
            Attribute("x", x);
            Attribute("y", y);
            Attribute("width", width);
            Attribute("height", height);
            PaintOr("fill", color, paintId);
            svg.Append("/>");
        }

        // An SVG picture's drawing as the paths it is, placed, cropped and cut as ImageSharpVectorDrawing
        // rasterises it for the raster painter: the drawing's frame stretched over the box (or, cropped,
        // over the larger frame SvgDrawing.Place gives), nothing drawn outside the box or that frame, and
        // each run of paths under one clip cut to it and every clip it nests in. The opacity is the whole
        // picture's, laid over once, as the raster painter fades the finished bitmap.
        //
        // The paths are written once per page for each size the drawing is drawn at, by its first copy, and
        // each copy after it is a <use> of them moved by the difference: a sheet of labels repeats one
        // illustration dozens of times. Only the offset differs from one copy to the next, so a stroke keeps
        // the width the raster painter gives it. The first copy is drawn where it stands rather than from
        // <defs>: WebKit keeps the paths of <defs> as well as the copy each <use> makes of them, which held
        // a picture drawn once on a page twice (35-50 MB more for 24 pages of the app's sample).
        void Drawing(SvgDrawing drawing, ImageRecolor? recolor, double x, double y, double width, double height, ImageCrop? crop, double opacity)
        {
            var placement = drawing.Place(x, y, width, height, crop);
            if (!placement.IsVisible)
            {
                return;
            }

            OpenClip(placement.Left, placement.Top, placement.Right - placement.Left, placement.Bottom - placement.Top);
            if (opacity < 1)
            {
                svg.Append("<g");
                Attribute("opacity", opacity);
                svg.Append('>');
            }

            var key = (drawing, recolor, placement.ScaleX, placement.ScaleY);
            if (drawings.TryGetValue(key, out var first))
            {
                svg.Append("<use href=\"#");
                svg.Append(first.Id);
                svg.Append('"');
                Attribute("x", placement.OffsetX - first.OffsetX);
                Attribute("y", placement.OffsetY - first.OffsetY);
                svg.Append("/>");
            }
            else
            {
                var id = NextId();
                drawings[key] = (id, placement.OffsetX, placement.OffsetY);
                svg.Append("<g id=\"");
                svg.Append(id);
                svg.Append("\">");
                DrawingPaths(drawing.Recolored(recolor), placement);
                svg.Append("</g>");
            }

            if (opacity < 1)
            {
                svg.Append("</g>");
            }

            svg.Append("</svg>");
        }

        // A drawing's paths, run by run under their clips, at the placement given.
        void DrawingPaths(SvgDrawing drawing, SvgPlacement placement)
        {
            var paths = drawing.Paths;
            var start = 0;
            while (start < paths.Count)
            {
                var clip = paths[start].Clip;
                var end = start + 1;
                while (end < paths.Count &&
                       ReferenceEquals(paths[end].Clip, clip))
                {
                    end++;
                }

                var opened = 0;
                for (var level = clip; level != null; level = level.Parent)
                {
                    var id = NextId();
                    svg.Append("<clipPath id=\"");
                    svg.Append(id);
                    svg.Append("\"><path d=\"");
                    Figures(level.Figures, placement, closeAll: true);
                    svg.Append('"');
                    if (level.EvenOdd)
                    {
                        svg.Append(" clip-rule=\"evenodd\"");
                    }

                    svg.Append("/></clipPath><g clip-path=\"url(#");
                    svg.Append(id);
                    svg.Append(")\">");
                    opened++;
                }

                for (var index = start; index < end; index++)
                {
                    DrawingPath(paths[index], placement);
                }

                for (var level = 0; level < opened; level++)
                {
                    svg.Append("</g>");
                }

                start = end;
            }
        }

        // One path of a drawing, filled and then stroked as ImageSharpVectorDrawing.Paint does it. One
        // element does both: SVG fills a figure left open as if it were closed, and strokes it open.
        void DrawingPath(SvgPath path, SvgPlacement placement)
        {
            svg.Append("<path d=\"");
            Figures(path.Figures, placement, closeAll: false);
            svg.Append('"');
            if (path.FillColorHex is { } fill)
            {
                Paint("fill", ImageSharpShapeDrawing.ParseColor(fill, path.FillAlpha));
                if (path.EvenOdd)
                {
                    svg.Append(" fill-rule=\"evenodd\"");
                }
            }
            else
            {
                svg.Append(" fill=\"none\"");
            }

            if (path.Stroke is { } stroke)
            {
                Paint("stroke", ImageSharpShapeDrawing.ParseColor(stroke.ColorHex, stroke.Alpha));
                Attribute("stroke-width", stroke.Width * placement.StrokeScale);
                if (stroke.Cap == SvgLineCap.Round)
                {
                    svg.Append(" stroke-linecap=\"round\"");
                }
                else if (stroke.Cap == SvgLineCap.Square)
                {
                    svg.Append(" stroke-linecap=\"square\"");
                }

                // SVG's own miter gives way to a bevel past the limit, which is the raster painter's
                // MiterRevert.
                if (stroke.Join == SvgLineJoin.Round)
                {
                    svg.Append(" stroke-linejoin=\"round\"");
                }
                else if (stroke.Join == SvgLineJoin.Bevel)
                {
                    svg.Append(" stroke-linejoin=\"bevel\"");
                }
                else if (Math.Abs(stroke.MiterLimit - 4) > 0.001)
                {
                    Attribute("stroke-miterlimit", stroke.MiterLimit);
                }
            }

            svg.Append("/>");
        }

        // A drawing's figures as path data on the page, each point mapped by the placement. A command
        // letter is written only where it changes, since SVG repeats the last one for the numbers that
        // follow: a picture can hold thousands of segments.
        void Figures(IReadOnlyList<SvgFigure> figures, SvgPlacement placement, bool closeAll)
        {
            foreach (var figure in figures)
            {
                svg.Append('M');
                Point(figure.StartX, figure.StartY);
                var command = 'M';
                foreach (var segment in figure.Segments)
                {
                    var next = segment.IsCurve ? 'C' : 'L';
                    svg.Append(next == command ? ' ' : next);
                    command = next;
                    if (segment.IsCurve)
                    {
                        Point(segment.Control1X, segment.Control1Y);
                        svg.Append(' ');
                        Point(segment.Control2X, segment.Control2Y);
                        svg.Append(' ');
                    }

                    Point(segment.X, segment.Y);
                }

                if (closeAll ||
                    figure.Closed)
                {
                    svg.Append('Z');
                }
            }

            void Point(double pointX, double pointY)
            {
                Number(pointX * placement.ScaleX + placement.OffsetX);
                svg.Append(' ');
                Number(pointY * placement.ScaleY + placement.OffsetY);
            }
        }

        void ImageElement(int index, double x, double y, double width, double height, double opacity)
        {
            svg.Append("<image data-i=\"");
            svg.Append(index);
            svg.Append('"');
            Attribute("x", x);
            Attribute("y", y);
            Attribute("width", width);
            Attribute("height", height);
            svg.Append(" preserveAspectRatio=\"none\"");
            if (opacity < 1)
            {
                Attribute("opacity", opacity);
            }

            svg.Append("/>");
        }

        int AddImage(byte[] data)
        {
            if (!imageIndex.TryGetValue(data, out var index))
            {
                index = Images.Count;
                Images.Add(data);
                imageIndex[data] = index;
            }

            return index;
        }

        // The raster formats every browser decodes in an SVG <image>.
        static bool Decodable(byte[] data) =>
            data.Length > 12 &&
            ((data[0] == 0x89 &&
              data[1] == 0x50 &&
              data[2] == 0x4E &&
              data[3] == 0x47) ||
             (data[0] == 0xFF &&
              data[1] == 0xD8) ||
             (data[0] == 0x47 &&
              data[1] == 0x49 &&
              data[2] == 0x46) ||
             (data[0] == 0x42 &&
              data[1] == 0x4D) ||
             (data[0] == 0x52 &&
              data[1] == 0x49 &&
              data[2] == 0x46 &&
              data[3] == 0x46 &&
              data[8] == 0x57 &&
              data[9] == 0x45 &&
              data[10] == 0x42 &&
              data[11] == 0x50));

        string NextId() => $"{idPrefix}{ids++}";

        // The colour, or what NextId named that the attribute is painted with instead.
        void PaintOr(string attribute, Color color, string? paintId)
        {
            if (paintId == null)
            {
                Paint(attribute, color);
                return;
            }

            svg.Append(' ');
            svg.Append(attribute);
            svg.Append("=\"url(#");
            svg.Append(paintId);
            svg.Append(")\"");
        }

        void Paint(string attribute, Color color)
        {
            var pixel = color.ToPixel<Rgba32>();
            svg.Append(' ');
            svg.Append(attribute);
            svg.Append("=\"#");
            Hex(pixel.R);
            Hex(pixel.G);
            Hex(pixel.B);
            svg.Append('"');
            if (pixel.A < 255)
            {
                svg.Append(' ');
                svg.Append(attribute == "stop-color" ? "stop" : attribute);
                svg.Append("-opacity=\"");
                Number3(pixel.A / 255.0);
                svg.Append('"');
            }
        }

        void Hex(byte value)
        {
            const string digits = "0123456789abcdef";
            svg.Append(digits[value >> 4]);
            svg.Append(digits[value & 15]);
        }

        void Attribute(string name, double value)
        {
            svg.Append(' ');
            svg.Append(name);
            svg.Append("=\"");
            Number(value);
            svg.Append('"');
        }

        void Attribute3(string name, double value)
        {
            svg.Append(' ');
            svg.Append(name);
            svg.Append("=\"");
            Number3(value);
            svg.Append('"');
        }

        // Points to two decimals — a fiftieth of a pixel at 144 dpi — written by hand: number formatting
        // is the hot path of the whole writer on an interpreted runtime.
        void Number(double value) => Fixed(value, 100);

        void Number3(double value) => Fixed(value, 1000);

        void Fixed(double value, long scale)
        {
            if (!double.IsFinite(value))
            {
                svg.Append('0');
                return;
            }

            var scaled = (long) Math.Round(value * scale);
            if (scaled < 0)
            {
                svg.Append('-');
                scaled = -scaled;
            }

            svg.Append(scaled / scale);
            var fraction = scaled % scale;
            if (fraction == 0)
            {
                return;
            }

            svg.Append('.');
            for (var unit = scale / 10; unit > 0 && fraction > 0; unit /= 10)
            {
                svg.Append((char) ('0' + fraction / unit));
                fraction %= unit;
            }
        }

        void Escape(string text)
        {
            foreach (var ch in text)
            {
                switch (ch)
                {
                    case '&':
                        svg.Append("&amp;");
                        break;
                    case '<':
                        svg.Append("&lt;");
                        break;
                    case '>':
                        svg.Append("&gt;");
                        break;
                    case <= ' ':
                        // Left out, with its x (Text).
                        break;
                    default:
                        svg.Append(ch);
                        break;
                }
            }
        }
    }

    /// <summary>
    /// Where each character of a run starts, in points from the run's start, as SixLabors.Fonts lays the
    /// run out for ImageSharpPainter. Kept across documents, since an edit lays out a fresh document whose
    /// lines are nearly all the lines it had: the key is the face and the text, never a font object.
    /// </summary>
    static class GlyphPositions
    {
        const int limit = 100000;
        static readonly Lock gate = new();
        static readonly Dictionary<(string Family, bool Bold, bool Italic, float Size, KerningMode Kerning, string Text), float[]> cache = [];

        public static float[] Of(Font font, KerningMode kerning, string text)
        {
            var key = (font.Family.Name, font.IsBold, font.IsItalic, font.Size, kerning, text);
            lock (gate)
            {
                if (cache.TryGetValue(key, out var cached))
                {
                    return cached;
                }
            }

            var positions = Lay(font, kerning, text);
            lock (gate)
            {
                if (cache.Count >= limit)
                {
                    cache.Clear();
                }

                cache[key] = positions;
            }

            return positions;
        }

        public static void Clear()
        {
            lock (gate)
            {
                cache.Clear();
            }
        }

        static float[] Lay(Font font, KerningMode kerning, string text)
        {
            var positions = new float[text.Length];
            Array.Fill(positions, float.NaN);
            var options = new TextOptions(font)
            {
                Dpi = 72,
                KerningMode = kerning
            };
            foreach (var glyph in TextMeasurer.GetGlyphMetrics(text, options).Span)
            {
                var index = glyph.StringIndex;
                if (index >= 0 &&
                    index < positions.Length &&
                    float.IsNaN(positions[index]))
                {
                    positions[index] = glyph.Advance.X;
                }
            }

            // A character no glyph starts at. A surrogate pair's second half stands where its first does. The
            // tail of a ligature SixLabors.Fonts made, in a font the layout does not know the glyphs of
            // (ImageSharpPainter.DrawnGlyphs), stands after the character before it, at that character's
            // own advance: the page's style turns ligatures off, so the browser draws each character of the
            // ligature apart, and the tail at the head's x would be drawn over it and leave a gap after.
            for (var index = 0; index < positions.Length; index++)
            {
                if (!float.IsNaN(positions[index]))
                {
                    continue;
                }

                if (index == 0)
                {
                    positions[index] = 0;
                    continue;
                }

                var previous = positions[index - 1];
                if (char.IsLowSurrogate(text[index]))
                {
                    positions[index] = previous;
                    continue;
                }

                var head = char.IsLowSurrogate(text[index - 1]) && index >= 2
                    ? text.AsSpan(index - 2, 2)
                    : text.AsSpan(index - 1, 1);
                positions[index] = previous + TextMeasurer.MeasureAdvance(head, options).Width;
            }

            return positions;
        }
    }
}
