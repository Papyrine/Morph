using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Converts a DrawingML text body (<c>p:txBody</c>, <c>a:txBody</c> or <c>dsp:txBody</c>) into the
/// shared paragraph model.
///
/// Every property resolves through a <see cref="TextStyleChain"/> rather than off the run alone,
/// because slide text is overwhelmingly inherited: a corpus run typically declares only
/// <c>lang</c> and <c>dirty</c>, taking its size, font and colour from the layout or master.
/// </summary>
sealed class DrawingTextParser(ThemeColors? themeColors, ThemeFonts? themeFonts, string defaultFont)
{
    /// <summary>DrawingML font sizes are hundredths of a point.</summary>
    const double hundredthsPerPoint = 100.0;

    /// <summary>DrawingML percentages (line spacing, autofit scale) are thousandths of a percent.</summary>
    const double thousandthsPerPercent = 100000.0;

    /// <summary>PowerPoint's single line, in ems of the text's size.</summary>
    const double lineEm = 1.2;

    // The colour of the body being parsed when its runs name none: its shape style's fontRef
    string? fallbackColor;

    // The part the body being parsed is in, whose relationships its links name
    OpenXmlPart? hostPart;

    /// <summary>
    /// Parses every <c>a:p</c> in the body. <paramref name="fontScale"/> is the
    /// <c>a:normAutofit/@fontScale</c> shrink PowerPoint bakes in when text overflows its box,
    /// applied to every resolved size (1.0 when the body does not autofit).
    /// <paramref name="styleId"/> names what the text is, for the exporters: a title placeholder's
    /// paragraphs are a heading (<see cref="DocumentExportHelpers.TryGetHeadingLevel"/>). Layout
    /// reads nothing from it. <paramref name="fontReferenceColor"/> is the colour the shape's style
    /// names for its text (<c>xdr:style/a:fontRef</c>), which a run takes when nothing in the chain
    /// colours it. <paramref name="host"/> is the part the body is in, for the addresses of its links.
    /// </summary>
    public List<DocumentElement> Parse(OpenXmlElement body, TextStyleChain chain, double fontScale = 1, string? styleId = null, string? fontReferenceColor = null, OpenXmlPart? host = null)
    {
        fallbackColor = fontReferenceColor;
        hostPart = host;
        var elements = new List<DocumentElement>();
        var counters = new AutoNumberCounters();

        // a:normAutofit/@lnSpcReduction is the other half of the shrink: percentage points taken off
        // every paragraph's line spacing. luminous's agenda (110% less 10000) sets its topics on 100%
        // lines, 43.3pt apart in PowerPoint's export with 10pt before each, as 28pt at 1.2 em gives.
        var reduction = (body.GetFirstChild<A.BodyProperties>()?.GetFirstChild<A.NormalAutoFit>()?.LineSpaceReduction?.Value ?? 0) / thousandthsPerPercent;
        foreach (var paragraph in body.Elements<A.Paragraph>())
        {
            var parsed = ParseParagraph(paragraph, chain, fontScale, reduction, styleId, counters, first: elements.Count == 0);

            // PowerPoint leaves a paragraph's space-after AND the next one's space-before between
            // them, where the layout engine keeps Word's larger of the two (ParagraphGap): shoji's
            // agenda steps 60px, a 30pt line with the master's 9.3pt before and the layout's 6pt
            // after, and stepped 53. The before carries the after it follows, so the larger is the sum.
            if (elements.LastOrDefault() is ParagraphElement {Properties.SpacingAfterPoints: > 0} previous)
            {
                parsed = new()
                {
                    Runs = parsed.Runs,
                    Properties = parsed.Properties with
                    {
                        SpacingBeforePoints = parsed.Properties.SpacingBeforePoints + previous.Properties.SpacingAfterPoints
                    }
                };
            }

            elements.Add(parsed);
        }

        // Nor does the last paragraph keep the space after it: text standing at a box's foot, or in its
        // middle, stands there without. Probed in PowerPoint 16 for a percentage and for points
        // (2026-12-24); a SmartArt drawing's text gives every paragraph 35%.
        if (elements.LastOrDefault() is ParagraphElement {Properties.SpacingAfterPoints: > 0} last)
        {
            elements[^1] = new ParagraphElement
            {
                Runs = last.Runs,
                Properties = last.Properties with
                {
                    SpacingAfterPoints = 0
                }
            };
        }

        return elements;
    }

    ParagraphElement ParseParagraph(A.Paragraph paragraph, TextStyleChain chain, double fontScale, double lineReduction, string? styleId, AutoNumberCounters counters, bool first)
    {
        var properties = paragraph.ParagraphProperties;
        var level = properties?.Level?.Value ?? 0;

        // The marker is modelled the way the DOCX path models a list marker — as numbering on the
        // paragraph — so the exporters reconstruct list nesting and the measurer hangs text off it.
        var numbering = ResolveBullet(properties, chain, level, out var autoNumber);
        var empty = !paragraph.Descendants<A.Text>().Any(_ => _.Text.Length > 0);
        if (autoNumber == null)
        {
            counters.Break(level);

            // Nor a bullet: gradient's agenda ends on an empty paragraph, bulleted by its style,
            // which PowerPoint leaves blank.
            if (empty)
            {
                numbering = null;
            }
        }
        else if (empty)
        {
            // PowerPoint draws no marker on an empty paragraph, and the number passes it by.
            numbering = null;
            counters.Pass(level, autoNumber);
        }
        else
        {
            numbering = AutoNumber(numbering!, autoNumber, counters.Next(level, autoNumber));
        }

        var runs = new List<Run>();

        foreach (var child in paragraph.ChildElements)
        {
            switch (child)
            {
                case A.Run run:
                    AddRuns(runs, ParseRun(run, chain, level, fontScale));
                    break;

                // a:br is a hard line break inside the paragraph.
                case A.Break:
                    runs.Add(new()
                    {
                        Text = "\n",
                        Properties = ResolveRunProperties(null, chain, level, fontScale)
                    });
                    break;

                // A field (slide number, date) carries its last-computed value as a:t. Slide numbers
                // are re-evaluated at layout through Run.PageField; anything else keeps the cached text.
                case A.Field field:
                    runs.Add(ParseField(field, chain, level, fontScale));
                    break;
            }
        }

        // A marker's size (a:buSzPct of its text's, or a:buSzPts outright), through the cascade as the
        // marker itself is: archive's master bullets at 80%, which drew at the text's full size
        if (numbering != null &&
            BulletSize(properties, chain, level, runs.FirstOrDefault()?.Properties.FontSizePoints, fontScale) is { } markerSize)
        {
            numbering = numbering with
            {
                FontSizePoints = markerSize
            };
        }

        return new()
        {
            Runs = runs,
            Properties = ParseParagraphProperties(paragraph, chain, level, numbering, fontScale, lineReduction, styleId, first, runs)
        };
    }

    // The nearest a:buSzPct / a:buSzPts in the cascade, or null where it says a:buSzTx (the text's)
    static double? BulletSize(A.ParagraphProperties? properties, TextStyleChain chain, int level, double? textSize, double fontScale)
    {
        var sources = new List<OpenXmlElement>();
        if (properties != null)
        {
            sources.Add(properties);
        }

        sources.AddRange(chain.LevelProperties(level));
        foreach (var source in sources)
        {
            if (source.GetFirstChild<A.BulletSizeText>() != null)
            {
                return null;
            }

            if (source.GetFirstChild<A.BulletSizePercentage>()?.Val?.Value is { } percent &&
                textSize is { } size)
            {
                return size * percent / 100000.0;
            }

            if (source.GetFirstChild<A.BulletSizePoints>()?.Val?.Value is { } points)
            {
                return points / 100.0 * fontScale;
            }
        }

        return null;
    }

    /// <summary>
    /// Adds a run, as a tab run for each tab character in its text: DrawingML writes a tab into
    /// <c>a:t</c> itself, where WordprocessingML has <c>w:tab</c>. Laid out as text, pebble's
    /// "Topic one" followed by a tab drew the tab as a missing glyph's box.
    /// </summary>
    static void AddRuns(List<Run> runs, Run run)
    {
        if (!run.Text.Contains('\t'))
        {
            runs.Add(run);
            return;
        }

        var pieces = run.Text.Split('\t');
        for (var i = 0; i < pieces.Length; i++)
        {
            if (i > 0)
            {
                runs.Add(new()
                {
                    Text = "\t",
                    IsTab = true,
                    Properties = run.Properties
                });
            }

            if (pieces[i].Length > 0)
            {
                runs.Add(run.WithText(pieces[i]));
            }
        }
    }

    Run ParseRun(A.Run run, TextStyleChain chain, int level, double fontScale) =>
        new()
        {
            Text = run.Text?.Text ?? string.Empty,
            Properties = ResolveRunProperties(run.RunProperties, chain, level, fontScale),
            HyperlinkUrl = LinkAddress(run.RunProperties)
        };

    // Where a run's a:hlinkClick goes, when it is an address outside the deck: a jump to another slide
    // names its part or only an action, and the exports have nowhere to take it.
    string? LinkAddress(A.TextCharacterPropertiesType? properties)
    {
        if (hostPart == null ||
            properties?.GetFirstChild<A.HyperlinkOnClick>()?.Id?.Value is not {Length: > 0} id ||
            hostPart.HyperlinkRelationships.FirstOrDefault(_ => _.Id == id) is not { } relationship)
        {
            return null;
        }

        return relationship.Uri.IsAbsoluteUri ? relationship.Uri.AbsoluteUri : relationship.Uri.OriginalString;
    }

    // A field is on the one slide it was computed for, so what it was saved reading is what it reads: a
    // slide number (a:fld/@type "slidenum") is no page field for the layout to work out. The layout would
    // number the slides from 1, where a deck can start anywhere (p:presentation/@firstSlideNum).
    Run ParseField(A.Field field, TextStyleChain chain, int level, double fontScale) =>
        new()
        {
            Text = field.Text?.Text ?? string.Empty,
            Properties = ResolveRunProperties(field.RunProperties, chain, level, fontScale),
            HyperlinkUrl = LinkAddress(field.RunProperties)
        };

    /// <summary>
    /// Resolves a run's effective properties: its own <c>a:rPr</c> first, then each cascade source's
    /// <c>a:defRPr</c> for the paragraph's level.
    /// </summary>
    RunProperties ResolveRunProperties(A.TextCharacterPropertiesType? own, TextStyleChain chain, int level, double fontScale)
    {
        // Own properties first, then the inherited defaults in priority order. Treating them as one
        // ordered list keeps every property on the same "first declaration wins" rule.
        var sources = new List<A.TextCharacterPropertiesType>();
        if (own != null)
        {
            sources.Add(own);
        }

        sources.AddRange(chain.DefaultRunProperties(level));

        var sizeHundredths = First(sources, _ => _.FontSize?.Value);
        var fontSize = sizeHundredths is { } hundredths
            ? hundredths / hundredthsPerPoint * fontScale
            : 18 * fontScale;

        // A linked run is drawn in the theme's link colour over its own, and underlined whatever its own
        // u says, whether the link is an address or an action, on a click or on the pointer passing over
        // it. An extension keeps the run's own colour (ahyp:hlinkClr val="tx"), never the lack of a line.
        var link = own == null
            ? null
            : own.GetFirstChild<A.HyperlinkOnClick>() ?? (OpenXmlElement?) own.GetFirstChild<A.HyperlinkOnMouseOver>();
        var linkColor = link == null || link.Descendants().Any(_ => _.LocalName == "hlinkClr" && _.AttributeValue("val") == "tx")
            ? null
            : themeColors?.ResolveColor("hlink");

        var baseline = (First(sources, _ => _.Baseline?.Value) ?? 0) / thousandthsPerPercent;
        var highlight = sources.Select(_ => _.GetFirstChild<A.Highlight>()).FirstOrDefault(_ => _ != null);

        return new()
        {
            FontFamily = ResolveFontFamily(sources),
            FontSizePoints = fontSize,
            Bold = First(sources, _ => _.Bold?.Value) ?? false,
            Italic = First(sources, _ => _.Italic?.Value) ?? false,
            Underline = link != null ||
                        (First(sources, _ => _.Underline?.Value) is { } underline &&
                         underline != A.TextUnderlineValues.None),
            Strikethrough = First(sources, _ => _.Strike?.Value) is { } strike &&
                            strike != A.TextStrikeValues.NoStrike,
            AllCaps = First(sources, _ => _.Capital?.Value) == A.TextCapsValues.All,
            SmallCaps = First(sources, _ => _.Capital?.Value) == A.TextCapsValues.Small,
            VerticalAlignment = baseline switch
            {
                > 0 => VerticalRunAlignment.Superscript,
                < 0 => VerticalRunAlignment.Subscript,
                _ => VerticalRunAlignment.Baseline
            },
            BaselineOffset = baseline == 0 ? null : baseline,
            BackgroundColorHex = highlight == null ? null : ShapeParser.ExtractSolidFillColor(highlight, themeColors),
            ColorHex = linkColor ?? ResolveColor(sources) ?? fallbackColor,
            // a:rPr/@spc is hundredths of a point, like the size.
            CharacterSpacingPoints = First(sources, _ => _.Spacing?.Value) / hundredthsPerPoint ?? 0
        };
    }

    /// <summary>
    /// The latin typeface, resolving the theme references PowerPoint writes for almost every run:
    /// <c>+mn-lt</c> is the theme's minor (body) font and <c>+mj-lt</c> the major (heading) one.
    /// </summary>
    string ResolveFontFamily(List<A.TextCharacterPropertiesType> sources)
    {
        var typeface = First(sources, _ => _.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
        return typeface switch
        {
            null or "" => themeFonts?.MinorFont ?? defaultFont,
            "+mn-lt" => themeFonts?.MinorFont ?? defaultFont,
            "+mj-lt" => themeFonts?.MajorFont ?? defaultFont,
            _ => typeface
        };
    }

    // A bullet's own typeface, its theme references resolved as a run's are; null leaves the
    // marker in the text's face
    string? BulletTypeface(string? typeface) =>
        typeface switch
        {
            null or "" => null,
            "+mn-lt" => themeFonts?.MinorFont ?? defaultFont,
            "+mj-lt" => themeFonts?.MajorFont ?? defaultFont,
            _ => typeface
        };

    string? ResolveColor(List<A.TextCharacterPropertiesType> sources)
    {
        foreach (var source in sources)
        {
            if (source.GetFirstChild<A.SolidFill>() is { } solidFill)
            {
                // Translucent text carries its opacity in its colour (AARRGGBB), which every painter
                // composites over what is under it: pebble's master sets body text in tx1 at 70%, a
                // pale tint of its terracotta slide, and lines' presenter name at 70% stands over a
                // photo, where blending with the slide's background drew it white
                return ShapeParser.ExtractSolidFillColor(solidFill, themeColors)?
                    .WithOpacity(ShapeParser.ExtractSolidFillAlpha(solidFill));
            }

            // A run is drawn in one colour, so text filled with a gradient is drawn in the colour
            // halfway along it, rather than in the default black: luminous's titles run violet to
            // pink, and stood black on its white panels.
            if (source.GetFirstChild<A.GradientFill>() is { } gradientFill &&
                ShapeParser.ExtractGradientFill(gradientFill, themeColors) is { } gradient)
            {
                return GradientBlend.Midpoint(gradient.StartColorHex, gradient.EndColorHex);
            }
        }

        return null;
    }

    static ParagraphProperties ParseParagraphProperties(
        A.Paragraph paragraph,
        TextStyleChain chain,
        int level,
        NumberingInfo? numbering,
        double fontScale,
        double lineReduction,
        string? styleId,
        bool first,
        List<Run> runs)
    {
        var properties = paragraph.ParagraphProperties;
        var alignment = properties?.Alignment?.Value
                        ?? chain.ResolveValue(level, _ => _.Alignment?.Value);

        // marL/indent are EMU-free: DrawingML indents are already in EMU-like 1/12700 pt units.
        var leftIndent = properties?.LeftMargin?.Value
                         ?? chain.ResolveValue(level, _ => _.LeftMargin?.Value);
        var firstLine = properties?.Indent?.Value
                        ?? chain.ResolveValue(level, _ => _.Indent?.Value);

        var lineSpacing = ResolveSpacing(properties?.LineSpacing, chain, level, _ => _.LineSpacing);
        var before = ResolveSpacing(properties?.SpaceBefore, chain, level, _ => _.SpaceBefore);
        var after = ResolveSpacing(properties?.SpaceAfter, chain, level, _ => _.SpaceAfter);
        var markSize = ResolveMarkSize(paragraph, chain, level, fontScale);

        // A hanging indent in DrawingML is a NEGATIVE a:indent against a positive marL — the marker
        // sits at marL+indent and the text at marL. Morph models the outdent as HangingIndentPoints.
        var leftPoints = EmuToPoints(leftIndent ?? 0);
        var firstLinePoints = EmuToPoints(firstLine ?? 0);

        return new()
        {
            Alignment = MapAlignment(alignment),
            LeftIndentPoints = leftPoints,
            FirstLineIndentPoints = firstLinePoints > 0 ? firstLinePoints : 0,
            HangingIndentPoints = firstLinePoints < 0 ? -firstLinePoints : 0,
            // PowerPoint sets a text box's first line at the top of the box, whatever space before its
            // paragraph asks for: Basic.pptx's delivery slide, whose layout gives every paragraph 10pt
            // before, has both body boxes start 14px (10pt at 96 dpi) higher in PowerPoint's own
            // export than with the space laid in.
            SpacingBeforePoints = first ? 0 : before.Points ?? before.Percent * LineOf(runs.TakeWhile(_ => _.Text != "\n")) ?? 0,
            SpacingAfterPoints = after.Points ?? after.Percent * LineOf(runs.AsEnumerable().Reverse().TakeWhile(_ => _.Text != "\n")) ?? 0,
            LineSpacingMultiplier = Math.Max(0.1, (lineSpacing.Percent ?? 1.0) - lineReduction),
            LineSpacingPoints = lineSpacing.Points ?? 0,
            LineSpacingRule = lineSpacing.Points is > 0 ? LineSpacingRule.Exactly : LineSpacingRule.Auto,
            Numbering = numbering,
            StyleId = styleId,
            // Slides never reflow, so paragraph-level pagination controls are meaningless here.
            WidowControl = false,
            ParagraphMarkFontSizePoints = markSize
        };

        // What a percentage of spacing is of: a single line of the largest text on the paragraph's first
        // line (before it) or last (after it), or of its mark when that has none. Measured in PowerPoint
        // 16 (2026-12-24): 100% before a 20pt paragraph is 24pt and a 40pt one 48, on a face whose own
        // line is 1.22 em, with double line spacing or without, and a first line of 20pt over a second of
        // 40 counts as 20. Lines the text wraps into are not known here, so its hard breaks tell them.
        double LineOf(IEnumerable<Run> line) =>
            line.Select(_ => _.Properties.FontSizePoints).DefaultIfEmpty(markSize ?? 18 * fontScale).Max() * lineEm;
    }

    // An empty a:p still occupies a line, and its height comes from a:endParaRPr — the only place a
    // runless paragraph declares a size.
    static double? ResolveMarkSize(A.Paragraph paragraph, TextStyleChain chain, int level, double fontScale)
    {
        var endProperties = paragraph.GetFirstChild<A.EndParagraphRunProperties>();
        var sources = new List<A.TextCharacterPropertiesType>();
        if (endProperties != null)
        {
            sources.Add(endProperties);
        }

        sources.AddRange(chain.DefaultRunProperties(level));
        return First(sources, _ => _.FontSize?.Value) / hundredthsPerPoint * fontScale;
    }

    /// <summary>
    /// A DrawingML spacing slot carries EITHER a percentage (<c>a:spcPct</c>) or an absolute value
    /// (<c>a:spcPts</c>), both in thousandths. Line spacing uses the percentage as a multiplier;
    /// before/after spacing uses points.
    /// </summary>
    static (double? Percent, double? Points) ResolveSpacing(
        OpenXmlElement? own,
        TextStyleChain chain,
        int level,
        Func<A.TextParagraphPropertiesType, OpenXmlElement?> pick)
    {
        var element = own ?? chain.Resolve(level, pick);
        if (element == null)
        {
            return (null, null);
        }

        if (element.GetFirstChild<A.SpacingPercent>()?.Val?.Value is { } percent)
        {
            return (percent / thousandthsPerPercent, null);
        }

        if (element.GetFirstChild<A.SpacingPoints>()?.Val?.Value is { } points)
        {
            return (null, points / hundredthsPerPoint);
        }

        return (null, null);
    }

    /// <summary>
    /// The paragraph's bullet, resolved through the same cascade. <c>a:buNone</c> anywhere in the
    /// chain suppresses inheritance, which is how a title placeholder stays unbulleted under a
    /// master whose body style bullets every level.
    /// </summary>
    NumberingInfo? ResolveBullet(A.ParagraphProperties? properties, TextStyleChain chain, int level, out A.AutoNumberedBullet? autoNumber)
    {
        autoNumber = null;
        var sources = new List<OpenXmlElement>();
        if (properties != null)
        {
            sources.Add(properties);
        }

        sources.AddRange(chain.LevelProperties(level));

        foreach (var source in sources)
        {
            if (source.GetFirstChild<A.NoBullet>() != null)
            {
                return null;
            }

            if (source.GetFirstChild<A.CharacterBullet>()?.Char?.Value is { } character)
            {
                // A symbol font's bullet is a code in its private-use block, which no face here
                // draws: leaf's master bullets in Wingdings F09F, its small bullet, and drew none
                var font = source.GetFirstChild<A.BulletFont>()?.Typeface?.Value;
                if (character.Length == 1 &&
                    font != null &&
                    SymbolFonts.IsSymbolFont(font))
                {
                    character = SymbolFonts.ToUnicode(font, character[0])?.ToString() ?? NumberingParser.MapBulletPuaToUnicode(character, font);
                }

                return new()
                {
                    Text = character,
                    Level = level,
                    FontFamily = BulletTypeface(source.GetFirstChild<A.BulletFont>()?.Typeface?.Value),
                    DrawsInOwnFont = BulletTypeface(source.GetFirstChild<A.BulletFont>()?.Typeface?.Value) is { } own && !SymbolFonts.IsSymbolFont(own),
                    ColorHex = BulletColor(sources)
                };
            }

            if (source.GetFirstChild<A.AutoNumberedBullet>() is { } numbered)
            {
                // The marker's text is its number, which only the paragraphs before it know: the
                // caller counts it (AutoNumber).
                autoNumber = numbered;
                return new()
                {
                    Text = "1.",
                    Level = level,
                    FontFamily = BulletTypeface(source.GetFirstChild<A.BulletFont>()?.Typeface?.Value)
                };
            }
        }

        return null;
    }

    /// <summary>
    /// A bullet's colour: the nearest <c>a:buClr</c> in the cascade, which holds its colour directly
    /// (leaf's master: accent1 lightened, an orange dot the text's pink would hide), or none where the
    /// nearest says <c>a:buClrTx</c> and the bullet follows the text.
    /// </summary>
    string? BulletColor(List<OpenXmlElement> sources)
    {
        foreach (var source in sources)
        {
            if (source.GetFirstChild<A.BulletColorText>() != null)
            {
                return null;
            }

            if (source.GetFirstChild<A.BulletColor>() is { } color)
            {
                return ShapeParser.ExtractSolidFillColor(color, themeColors) ??
                       (color.GetFirstChild<A.SolidFill>() is { } fill ? ShapeParser.ExtractSolidFillColor(fill, themeColors) : null);
            }
        }

        return null;
    }

    /// <summary>
    /// An autonumbered paragraph's marker: its number in the <c>a:buAutoNum/@type</c> scheme, which
    /// names the counter (<c>arabic</c>, <c>alphaLc</c>/<c>alphaUc</c>, <c>romanLc</c>/<c>romanUc</c>)
    /// and what surrounds it (<c>Period</c> "1.", <c>ParenR</c> "1)", <c>ParenBoth</c> "(1)",
    /// <c>Plain</c> "1"). A scheme outside those (the East Asian and circled numerals) counts in
    /// arabic.
    /// </summary>
    static NumberingInfo AutoNumber(NumberingInfo numbering, A.AutoNumberedBullet autoNumber, int number)
    {
        var scheme = Scheme(autoNumber);
        var (format, counter) = scheme switch
        {
            _ when scheme.StartsWith("alphaLc", StringComparison.Ordinal) => (ListNumberFormat.LowerLetter, PageNumberFormatting.Format(number, "alphabetic")),
            _ when scheme.StartsWith("alphaUc", StringComparison.Ordinal) => (ListNumberFormat.UpperLetter, PageNumberFormatting.Format(number, "Alphabetic")),
            _ when scheme.StartsWith("romanLc", StringComparison.Ordinal) => (ListNumberFormat.LowerRoman, PageNumberFormatting.Format(number, "roman")),
            _ when scheme.StartsWith("romanUc", StringComparison.Ordinal) => (ListNumberFormat.UpperRoman, PageNumberFormatting.Format(number, "Roman")),
            _ => (ListNumberFormat.Decimal, number.ToString(CultureInfo.InvariantCulture))
        };

        string text;
        if (scheme.EndsWith("ParenBoth", StringComparison.Ordinal))
        {
            text = $"({counter})";
        }
        else if (scheme.EndsWith("ParenR", StringComparison.Ordinal))
        {
            text = $"{counter})";
        }
        else if (scheme.EndsWith("Plain", StringComparison.Ordinal))
        {
            text = counter;
        }
        else
        {
            text = $"{counter}.";
        }

        return numbering with
        {
            Text = text,
            LevelNumber = counter,
            Number = number,
            Format = format
        };
    }

    // The a:buAutoNum/@type token as the file spells it ("arabicPeriod"); the generated enum's
    // ToString is the .NET member name, so the token comes through IEnumValue.
    static string Scheme(A.AutoNumberedBullet autoNumber)
    {
        if (autoNumber.Type?.Value is { } type)
        {
            return ((IEnumValue) type).Value;
        }

        return "arabicPeriod";
    }

    /// <summary>
    /// PowerPoint's autonumber counters through one text body, one per level. A numbered paragraph
    /// takes the next number of its level, or its own <c>startAt</c> when the level's run is new or was
    /// of another scheme or another start; any paragraph ends the runs of the levels below it, and one
    /// that is not numbered ends its own level's run too, so a list broken by a plain paragraph starts
    /// again. (PowerPoint over COM, 2026-12-24, <c>Bullet.Number</c>.)
    /// </summary>
    sealed class AutoNumberCounters
    {
        readonly Dictionary<int, (string Scheme, int Start, int Number)> levels = [];

        public int Next(int level, A.AutoNumberedBullet autoNumber)
        {
            Clear(level + 1);
            Pass(level, autoNumber);
            var start = Start(autoNumber);
            var number = levels.TryGetValue(level, out var running) ? running.Number + 1 : start;
            levels[level] = (Scheme(autoNumber), start, number);
            return number;
        }

        /// <summary>A paragraph that is not counted ends its level's run all the same where it is of another.</summary>
        public void Pass(int level, A.AutoNumberedBullet autoNumber)
        {
            if (levels.TryGetValue(level, out var running) &&
                (running.Scheme != Scheme(autoNumber) ||
                 running.Start != Start(autoNumber)))
            {
                levels.Remove(level);
            }
        }

        static int Start(A.AutoNumberedBullet autoNumber) =>
            autoNumber.StartAt?.Value ?? 1;

        public void Break(int level) => Clear(level);

        void Clear(int fromLevel)
        {
            foreach (var key in levels.Keys.Where(_ => _ >= fromLevel).ToArray())
            {
                levels.Remove(key);
            }
        }
    }

    static TextAlignment MapAlignment(A.TextAlignmentTypeValues? alignment)
    {
        if (alignment == null)
        {
            return TextAlignment.Left;
        }

        if (alignment == A.TextAlignmentTypeValues.Center)
        {
            return TextAlignment.Center;
        }

        if (alignment == A.TextAlignmentTypeValues.Right)
        {
            return TextAlignment.Right;
        }

        if (alignment == A.TextAlignmentTypeValues.Justified ||
            alignment == A.TextAlignmentTypeValues.JustifiedLow ||
            alignment == A.TextAlignmentTypeValues.Distributed)
        {
            return TextAlignment.Justify;
        }

        return TextAlignment.Left;
    }

    static double EmuToPoints(int emu) => emu / 12700.0;

    static T? First<T>(List<A.TextCharacterPropertiesType> sources, Func<A.TextCharacterPropertiesType, T?> pick)
        where T : struct
    {
        foreach (var source in sources)
        {
            if (pick(source) is { } value)
            {
                return value;
            }
        }

        return null;
    }

    static string? First(List<A.TextCharacterPropertiesType> sources, Func<A.TextCharacterPropertiesType, string?> pick)
    {
        foreach (var source in sources)
        {
            if (pick(source) is {Length: > 0} value)
            {
                return value;
            }
        }

        return null;
    }
}
