using P = DocumentFormat.OpenXml.Presentation;

/// <summary>
/// Parses a PPTX package into the shared <see cref="ParsedDocument"/> model, so slides reach every
/// output — PNG, PDF, HTML and Markdown — through the same layout engine and painters as DOCX.
///
/// The mapping is deliberately thin, because a slide already IS what the engine calls a page of body
/// floats:
/// <list type="bullet">
/// <item><c>p:sldSz</c> becomes the <see cref="PageSettings"/> page box, with zero margins — a slide
/// has no margin concept, and zero margins also pin the flow cursor at the page top, which the float
/// anchoring in <see cref="SlideShapeParser"/> depends on.</item>
/// <item>Slides are separated by a <see cref="PageBreakElement"/>. It is not decoration: a slide
/// contributes no flow items, so <c>Fragmenter.FinishPage</c> would discard the page as a natural
/// overflow blank unless an explicit break marks it deliberate. One break BETWEEN each pair of
/// slides — a trailing one would add a blank page.</item>
/// <item>Shape order in <c>p:spTree</c> is z-order, and is preserved as emission order.</item>
/// </list>
/// Slide size is a presentation-level property, so no section breaks are needed: every page in a deck
/// shares one geometry.
/// </summary>
sealed class PresentationParser(string defaultFont, CultureInfo? culture = null, Cancel cancel = default)
{
    /// <summary>Default 4:3 slide, used when a package declares no <c>p:sldSz</c>.</summary>
    const long defaultSlideWidthEmu = 9144000;

    const long defaultSlideHeightEmu = 6858000;

    readonly Dictionary<OpenXmlPart, byte[]> partBytes = [];

    public PresentationParser()
        : this(DefaultFontSettings.DefaultFont)
    {
    }

    public ParsedDocument Parse(string filePath)
    {
        using var stream = File.OpenRead(filePath);
        return Parse(stream);
    }

    public ParsedDocument Parse(Stream stream)
    {
        cancel.ThrowIfCancellationRequested();
        var normalized = StrictToTransitional.Normalize(stream);
        try
        {
            using var document = PresentationDocument.Open(normalized, false);

            // A part that is missing is missed here, not in the SDK's own loop
            _ = NamedParts.Find(document);
            return ParsePresentation(document);
        }
        finally
        {
            if (!ReferenceEquals(normalized, stream))
            {
                normalized.Dispose();
            }
        }
    }

    // The parse checks its cancellation before it starts and before each slide, whose XML the SDK
    // loads as the slide is read. Internal so tests can parse a package they hold open.
    internal ParsedDocument ParsePresentation(PresentationDocument document)
    {
        var presentationPart = document.PresentationPart ??
                               throw new InvalidOperationException("The package has no presentation part.");
        var presentation = presentationPart.Presentation ??
                           throw new InvalidOperationException("The presentation part has no presentation element.");

        partBytes.Clear();

        var size = presentation.SlideSize;
        var pageSettings = new PageSettings
        {
            WidthPoints = (size?.Cx?.Value ?? defaultSlideWidthEmu) / OoxmlUnits.EmusPerPoint,
            HeightPoints = (size?.Cy?.Value ?? defaultSlideHeightEmu) / OoxmlUnits.EmusPerPoint,
            MarginTop = 0,
            MarginBottom = 0,
            MarginLeft = 0,
            MarginRight = 0,
            HeaderDistance = 0,
            FooterDistance = 0
        };

        // The theme hangs off the slide master, not the presentation part. A deck merged from several
        // templates holds a master for each, so a slide's colours and fonts are those of the master it
        // stands on; the document's own are the first master's.
        var themes = new Dictionary<ThemePart, (ThemeColors? Colors, ThemeFonts? Fonts)>();
        var documentThemePart = presentationPart.SlideMasterParts.FirstOrDefault()?.ThemePart;
        var documentTheme = ThemeFor(documentThemePart);

        (ThemeColors? Colors, ThemeFonts? Fonts) ThemeFor(ThemePart? part)
        {
            if (part == null)
            {
                return (null, null);
            }

            if (!themes.TryGetValue(part, out var theme))
            {
                theme = (ThemeParser.ExtractThemeColors(part), ThemeParser.ExtractThemeFonts(part));
                themes[part] = theme;
            }

            return theme;
        }

        // One shape parser per theme and colour map, since every colour a slide names is read through
        // the map in force on it (ColorMapFor). Most decks have the one.
        var shapeParsers = new Dictionary<(ThemePart? Theme, string Map), SlideShapeParser>();

        SlideShapeParser ShapeParserFor(SlidePart slidePart)
        {
            var themePart = slidePart.SlideLayoutPart?.SlideMasterPart?.ThemePart ?? documentThemePart;
            var map = ColorMapFor(slidePart);
            var key = (themePart, map == null ? string.Empty : string.Join(";", map.Select(_ => $"{_.Key}={_.Value}")));
            if (!shapeParsers.TryGetValue(key, out var parser))
            {
                var (themeColors, themeFonts) = ThemeFor(themePart);
                parser = new(
                    map == null ? themeColors : (themeColors ?? new()).WithColorMap(map),
                    themeFonts,
                    defaultFont,
                    GetPartBytes,
                    pageSettings.WidthPoints,
                    pageSettings.HeightPoints,
                    presentationPart.TableStylesPart,
                    themePart,
                    culture);
                shapeParsers[key] = parser;
            }

            return parser;
        }

        var elements = new List<DocumentElement>();
        var placeholders = new SlidePlaceholders.Chains();
        var slideParts = OrderedSlideParts(presentationPart).ToArray();
        for (var index = 0; index < slideParts.Length; index++)
        {
            cancel.ThrowIfCancellationRequested();
            if (index > 0)
            {
                elements.Add(new PageBreakElement());
            }

            var slidePart = slideParts[index];
            elements.AddRange(
                ShapeParserFor(slidePart).ParseSlide(
                    slidePart,
                    placeholders.For(slidePart),
                    presentation.DefaultTextStyle));
        }

        return new()
        {
            PageSettings = pageSettings,
            Elements = elements,
            ThemeColors = documentTheme.Colors,
            ThemeFonts = documentTheme.Fonts,

            // Each slide's a:fld caches that slide's own number, so the text exporters keep the
            // cached values — a DOCX header's single cached value repeated per page is the case
            // the single-page evaluation exists for, and it does not apply here.
            PageFieldsPreEvaluated = true,
            IsSlideDeck = true,
            Compatibility = new()
            {
                UsesSlideLinePitch = true
            }
        };
    }

    /// <summary>
    /// The colour map in force on a slide: its own <c>a:overrideClrMapping</c>, else its layout's,
    /// else its master's <c>p:clrMap</c>. Null when that is the identity mapping. A dark deck's
    /// master maps <c>bg1</c> to <c>dk1</c> and <c>tx1</c> to <c>lt1</c> (leaf, pebble,
    /// fashion-infographics-poster), and a light deck's dark layout does the same over a light
    /// master (savon, memo).
    /// </summary>
    static Dictionary<string, string>? ColorMapFor(SlidePart slidePart)
    {
        var layoutPart = slidePart.SlideLayoutPart;
        var map =
            (OpenXmlElement?) slidePart.Slide?.ColorMapOverride?.OverrideColorMapping ??
            (OpenXmlElement?) layoutPart?.SlideLayout?.ColorMapOverride?.OverrideColorMapping ??
            layoutPart?.SlideMasterPart?.SlideMaster?.ColorMap;
        if (map == null)
        {
            return null;
        }

        var entries = map.GetAttributes()
            .Where(_ => _.NamespaceUri.Length == 0 && _.Value is {Length: > 0})
            .ToDictionary(_ => _.LocalName.ToLowerInvariant(), _ => _.Value!.ToLowerInvariant());
        if (entries.All(_ => _.Key == _.Value || identity.TryGetValue(_.Key, out var raw) && raw == _.Value))
        {
            return null;
        }

        return entries;
    }

    static readonly Dictionary<string, string> identity = new()
    {
        ["bg1"] = "lt1",
        ["tx1"] = "dk1",
        ["bg2"] = "lt2",
        ["tx2"] = "dk2"
    };

    /// <summary>
    /// Slides in presentation order. <c>p:sldIdLst</c> is authoritative — the part names
    /// (<c>slide13.xml</c>, <c>slide22.xml</c>) do not sort into display order, and
    /// <c>PresentationPart.SlideParts</c> is relationship order rather than deck order.
    /// </summary>
    static IEnumerable<SlidePart> OrderedSlideParts(PresentationPart presentationPart)
    {
        var list = presentationPart.Presentation?.SlideIdList;
        if (list == null)
        {
            yield break;
        }

        foreach (var slideId in list.Elements<P.SlideId>())
        {
            var relationshipId = slideId.RelationshipId?.Value;
            if (relationshipId == null)
            {
                continue;
            }

            if (presentationPart.TryGetPartById(relationshipId, out var part) &&
                part is SlidePart slidePart)
            {
                yield return slidePart;
            }
        }
    }

    // One buffer per image part per parse, so a logo repeated across slides shares a single array —
    // the render-side image caches key on byte-array reference identity.
    byte[] GetPartBytes(OpenXmlPart part)
    {
        if (partBytes.TryGetValue(part, out var cached))
        {
            return cached;
        }

        using var stream = part.GetStream();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        var bytes = buffer.ToArray();
        partBytes[part] = bytes;
        if (part.ContentType == SvgDrawing.ContentType)
        {
            SvgDrawing.ReadAsSlidePicture(bytes);
        }

        return bytes;
    }
}
