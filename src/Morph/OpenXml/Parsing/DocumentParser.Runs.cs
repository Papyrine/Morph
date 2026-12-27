using OoxmlRun = OfficeOpenXml.Wordprocessing.Run;
using OoxmlEmbeddedObject = OfficeOpenXml.Wordprocessing.EmbeddedObject;
using W14 = OfficeOpenXml.Office2010.Word;

/// <summary>
/// A run: its properties, revisions, hints, text effects and content controls.
/// </summary>
sealed partial class DocumentParser
{
    /// <summary>
    /// Reads a <c>w:themeShade</c>-style hex byte, or null when absent or malformed.
    /// </summary>
    static byte? ThemeByte(StringValue? value)
    {
        if (value?.HasValue == true &&
            byte.TryParse(value.Value, NumberStyles.HexNumber, null, out var parsed))
        {
            return parsed;
        }

        return null;
    }

    /// <summary>
    /// Resolves a <c>w:shd</c>'s <c>w:themeFill</c> against the document theme, honouring the
    /// <c>w:themeFillShade</c> / <c>w:themeFillTint</c> bytes that go with it.
    /// </summary>
    /// <remarks>
    /// Run shading, paragraph shading and both inline-background paths read it, so a tint of an
    /// accent never paints as the flat accent (<c>_probe_themeshade</c>, twelve shaded bands). It is
    /// <c>w:color</c>'s reading of its shade and tint bytes, for the fill.
    /// </remarks>
    string? ResolveThemeFill(Shading shadingElement)
    {
        var themeFill = shadingElement.ThemeFill?.Value;
        if (themeFill == null || currentThemeColors == null)
        {
            return null;
        }

        return currentThemeColors.ResolveColor(
            ((IEnumValue) themeFill).Value,
            ThemeByte(shadingElement.ThemeFillShade),
            ThemeByte(shadingElement.ThemeFillTint));
    }

    // Resolves a w:color element to a 6-hex string: a theme colour (w:themeColor with optional
    // w:themeShade/w:themeTint) via the document's colour scheme, else the direct w:val. Returns
    // null for "auto" or an unresolved/absent value.
    string? ResolveRunColor(Color colorElement)
    {
        var themeColor = colorElement.ThemeColor?.Value;
        if (themeColor != null &&
            currentThemeColors != null)
        {
            var shade = ThemeByte(colorElement.ThemeShade);
            var tint = ThemeByte(colorElement.ThemeTint);

            var resolved = currentThemeColors.ResolveColor(((IEnumValue) themeColor).Value, shade, tint);
            if (resolved != null)
            {
                return resolved;
            }
        }

        if (colorElement.Val?.HasValue == true &&
            colorElement.Val.Value != "auto")
        {
            return colorElement.Val.Value;
        }

        return null;
    }

    // Maps the named-colour palette of <w:highlight w:val="..."/> to RGB hex strings.
    // Word's highlight pen uses a fixed palette (not arbitrary RGB), so mapping is
    // deterministic and fixed by the spec — the colours match the highlighter swatches
    // in Word's Home → Text Highlight Color picker.
    static string? HighlightToHex(HighlightColorValues value)
    {
        if (value == HighlightColorValues.Yellow) return "FFFF00";
        if (value == HighlightColorValues.Green) return "00FF00";
        if (value == HighlightColorValues.Cyan) return "00FFFF";
        if (value == HighlightColorValues.Magenta) return "FF00FF";
        if (value == HighlightColorValues.Blue) return "0000FF";
        if (value == HighlightColorValues.Red) return "FF0000";
        if (value == HighlightColorValues.DarkBlue) return "000080";
        if (value == HighlightColorValues.DarkCyan) return "008080";
        if (value == HighlightColorValues.DarkGreen) return "008000";
        if (value == HighlightColorValues.DarkMagenta) return "800080";
        if (value == HighlightColorValues.DarkRed) return "800000";
        if (value == HighlightColorValues.DarkYellow) return "808000";
        if (value == HighlightColorValues.DarkGray) return "808080";
        if (value == HighlightColorValues.LightGray) return "C0C0C0";
        if (value == HighlightColorValues.Black) return "000000";
        if (value == HighlightColorValues.White) return "FFFFFF";
        return null;
    }

    // w:w as a percent, within the 1-600 the schema allows; null when absent or unreadable. Read as text:
    // it may carry its percent sign (ECMA-376 Part 1 §17.18.95), which the SDK's integer has no value for.
    static double? CharacterScaleOf(CharacterScale? scale)
    {
        if (!double.TryParse(scale?.Val?.InnerText?.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out var percent) ||
            percent <= 0)
        {
            return null;
        }

        return Math.Clamp(percent, 1, 600);
    }

    // w:u/@w:val as the style it draws in (TextDecorations); a value Word has and Morph does not, or
    // none at all, draws single.
    static UnderlineStyle UnderlineStyleOf(Underline underline)
    {
        if (underline.Val?.Value is { } value &&
            underlineStyles.TryGetValue(value, out var style))
        {
            return style;
        }

        return UnderlineStyle.Single;
    }

    // w:u/@w:color, which Word resolves apart from w:val. False when the element declares no colour;
    // true with a null for "auto", the text colour, which overrides a colour a style declared.
    static bool TryUnderlineColor(Underline? underline, out string? hex)
    {
        hex = null;
        var color = underline?.Color?.Value;
        if (string.IsNullOrEmpty(color))
        {
            return false;
        }

        if (!color.Equals("auto", StringComparison.OrdinalIgnoreCase))
        {
            hex = color;
        }

        return true;
    }

    static readonly Dictionary<UnderlineValues, UnderlineStyle> underlineStyles = new()
    {
        [UnderlineValues.Words] = UnderlineStyle.Words,
        [UnderlineValues.Double] = UnderlineStyle.Double,
        [UnderlineValues.Thick] = UnderlineStyle.Thick,
        [UnderlineValues.Dotted] = UnderlineStyle.Dotted,
        [UnderlineValues.DottedHeavy] = UnderlineStyle.DottedHeavy,
        [UnderlineValues.Dash] = UnderlineStyle.Dash,
        [UnderlineValues.DashedHeavy] = UnderlineStyle.DashedHeavy,
        [UnderlineValues.DashLong] = UnderlineStyle.DashLong,
        [UnderlineValues.DashLongHeavy] = UnderlineStyle.DashLongHeavy,
        [UnderlineValues.DotDash] = UnderlineStyle.DotDash,
        [UnderlineValues.DashDotHeavy] = UnderlineStyle.DashDotHeavy,
        [UnderlineValues.DotDotDash] = UnderlineStyle.DotDotDash,
        [UnderlineValues.DashDotDotHeavy] = UnderlineStyle.DashDotDotHeavy,
        [UnderlineValues.Wave] = UnderlineStyle.Wave,
        [UnderlineValues.WavyHeavy] = UnderlineStyle.WavyHeavy,
        [UnderlineValues.WavyDouble] = UnderlineStyle.WavyDouble
    };

    // w:textAlignment as the vertical placement of a line's smaller runs; null when absent. Auto is the
    // baseline for horizontal text.
    static FontAlignment? FontAlignmentOf(OfficeOpenXml.Wordprocessing.TextAlignment? alignment)
    {
        var value = alignment?.Val?.Value;
        if (value == null)
        {
            return null;
        }

        if (value == VerticalTextAlignmentValues.Top)
        {
            return FontAlignment.Top;
        }

        if (value == VerticalTextAlignmentValues.Center)
        {
            return FontAlignment.Center;
        }

        if (value == VerticalTextAlignmentValues.Bottom)
        {
            return FontAlignment.Bottom;
        }

        return FontAlignment.Baseline;
    }

    /// <summary>
    /// Checks if an SdtRun is a specific content control type that should be rendered as a ContentControlElement.
    /// Returns true for checkboxes, combo boxes, dropdowns, date pickers, and plain text controls.
    /// Returns false for generic rich text containers that should just have their runs extracted.
    /// </summary>
    static bool IsContentControlType(SdtRun sdtRun)
    {
        var props = sdtRun.SdtProperties;
        if (props == null)
        {
            return false;
        }

        // A picture control's picture stands in the line like any other (Word 16, 2026-12-25). One that holds
        // none has nothing to stand there.
        if (props.GetFirstChild<SdtContentPicture>() != null)
        {
            return sdtRun.SdtContentRun?.Descendants().Any(_ => _ is Drawing or Picture) != true;
        }

        // Every other inline control — checkbox (w14:checkbox), combo box, dropdown, date, plain
        // text — prints as its cached content, laid out inline with the rest of the paragraph:
        // Word's print output for content_control_inline is plain "☒ Yes", "Medium", "2025-06-15"
        // with no box chrome, on the label's own line. So once the control HOLDS runs, those runs
        // are the value and flow inline. Only an EMPTY control takes the block-control path, which
        // can render what the cached content genuinely cannot supply — the checkbox glyph from its
        // checked state, a date formatted from w:fullDate, or the grayed placeholder.
        if (props.GetFirstChild<W14.SdtContentCheckBox>() != null ||
            props.GetFirstChild<SdtContentComboBox>() != null ||
            props.GetFirstChild<SdtContentDropDownList>() != null ||
            props.GetFirstChild<SdtContentDate>() != null ||
            props.GetFirstChild<SdtContentText>() != null)
        {
            return sdtRun.SdtContentRun?.InnerText.Length is null or 0;
        }

        return false;
    }

    /// <summary>
    /// The form control an inline content control is, for the runs that show its value, or null for
    /// one that is not a checkbox, drop-down, combo box or date.
    /// </summary>
    static FormControl? FormControlOf(SdtProperties? properties, string value)
    {
        if (properties == null)
        {
            return null;
        }

        var title = properties.GetFirstChild<SdtAlias>()?.Val?.Value;
        if (properties.GetFirstChild<W14.SdtContentCheckBox>() is { } checkBox)
        {
            return new()
            {
                Kind = FormControlKind.CheckBox,
                Checked = checkBox.IsChecked(),
                Value = value,
                Title = title
            };
        }

        static List<string> Items(OpenXmlElement? list) =>
            list?.Elements<ListItem>().Select(_ => _.DisplayText?.Value ?? _.Value?.Value ?? "").ToList() ?? [];

        if (properties.GetFirstChild<SdtContentDropDownList>() is { } dropDown)
        {
            return new()
            {
                Kind = FormControlKind.DropDown,
                Items = Items(dropDown),
                Value = value,
                Title = title
            };
        }

        if (properties.GetFirstChild<SdtContentComboBox>() is { } comboBox)
        {
            return new()
            {
                Kind = FormControlKind.ComboBox,
                Items = Items(comboBox),
                Value = value,
                Title = title
            };
        }

        if (properties.GetFirstChild<SdtContentDate>() is { } date)
        {
            return new()
            {
                Kind = FormControlKind.Date,
                Date = date.FullDate?.Value,
                Value = value,
                Title = title
            };
        }

        return null;
    }

    /// <summary>
    /// Parses a content control (SdtRun) to extract form control information.
    /// </summary>
    ContentControlElement? ParseSdtRun(SdtRun sdtRun, MainDocumentPart mainPart, string? paragraphStyleId = null)
    {
        var props = sdtRun.SdtProperties;
        if (props == null)
        {
            return null;
        }

        // Determine control type
        var controlType = ContentControlType.RichText;
        string? tag = null;
        string? title = null;
        string? placeholder = null;
        bool? isChecked = null;
        List<string>? listItems = null;
        DateTime? dateValue = null;
        string? dateFormat = null;

        // Get tag and title
        var tagElement = props.GetFirstChild<Tag>();
        if (tagElement?.Val?.HasValue == true)
        {
            tag = tagElement.Val.Value;
        }

        var aliasElement = props.GetFirstChild<SdtAlias>();
        if (aliasElement?.Val?.HasValue == true)
        {
            title = aliasElement.Val.Value;
        }

        // Check for specific control types using Office 2010 Word namespace
        if (props.GetFirstChild<W14.SdtContentCheckBox>() is { } checkbox14)
        {
            controlType = ContentControlType.CheckBox;
            isChecked = checkbox14.IsChecked();
        }
        else if (props.GetFirstChild<SdtContentComboBox>() != null)
        {
            controlType = ContentControlType.ComboBox;
            var combo = props.GetFirstChild<SdtContentComboBox>();
            listItems = combo?.Elements<ListItem>()
                .Select(li => li.DisplayText?.Value ?? li.Value?.Value ?? "")
                .ToList();
        }
        else if (props.GetFirstChild<SdtContentDropDownList>() != null)
        {
            controlType = ContentControlType.DropDownList;
            var dropdown = props.GetFirstChild<SdtContentDropDownList>();
            listItems = dropdown?.Elements<ListItem>()
                .Select(li => li.DisplayText?.Value ?? li.Value?.Value ?? "")
                .ToList();
        }
        else if (props.GetFirstChild<SdtContentDate>() != null)
        {
            controlType = ContentControlType.Date;
            var dateControl = props.GetFirstChild<SdtContentDate>();
            var fullDateVal = dateControl?.FullDate?.Value;
            if (fullDateVal.HasValue)
            {
                dateValue = fullDateVal.Value;
            }

            // Capture w:dateFormat for the empty-run-text fallback. Word displays the run text
            // verbatim, so this is only used when the control carries a fullDate but no content.
            dateFormat = dateControl?.GetFirstChild<DateFormat>()?.Val?.Value;
        }
        else if (props.GetFirstChild<SdtContentText>() != null)
        {
            controlType = ContentControlType.PlainText;
        }
        else if (props.GetFirstChild<SdtContentPicture>() != null)
        {
            controlType = ContentControlType.Picture;
        }

        // Get placeholder text
        var placeholderElement = props.GetFirstChild<SdtPlaceholder>();
        if (placeholderElement != null)
        {
            var docPartElement = placeholderElement.GetFirstChild<DocPartGallery>();
            placeholder = docPartElement?.Val?.Value;
        }

        // Get content - extract styled runs to preserve formatting
        var content = "";
        var styledRuns = new List<Run>();
        var sdtContent = sdtRun.SdtContentRun;
        if (sdtContent != null)
        {
            // Parse each run with full styling, inheriting from paragraph style
            foreach (var run in sdtContent.Descendants<OoxmlRun>())
            {
                // Check for line breaks within the run. The run may also contain text after
                // the break (e.g. <w:r><w:br/><w:t>Sharma</w:t></w:r>) — emit a newline run
                // for the break, then fall through to also parse the text content so neither
                // half of the run is dropped.
                var breakElement = run.GetFirstChild<Break>();
                if (breakElement != null &&
                    breakElement.Type?.Value != BreakValues.Page &&
                    breakElement.Type?.Value != BreakValues.Column)
                {
                    var runProps = ParseRunProperties(run.RunProperties, mainPart);
                    styledRuns.Add(
                        new()
                        {
                            Text = "\n",
                            Properties = runProps
                        });
                }

                styledRuns.AddRange(ParseRun(run, mainPart, paragraphStyleId));
            }

            // Also build plain text content for backward compatibility
            content = string.Concat(styledRuns.Select(_ => _.Text));
        }

        return new()
        {
            ControlType = controlType,
            Tag = tag,
            Title = title,
            PlaceholderText = placeholder,
            Content = content,
            Runs = styledRuns.Count > 0 ? styledRuns : null,
            Checked = isChecked,
            ListItems = listItems,
            DateValue = dateValue,
            DateFormat = dateFormat,
            // Default width
            WidthPoints = 100
        };
    }

    // Unicode characters for hyphenation
    // Soft hyphen (optional break point)
    const string softHyphen = "\u00AD";

    // Non-breaking hyphen
    const string nonBreakingHyphen = "\u2011";

    string? ResolveHyperlinkUrl(Hyperlink hyperlink, MainDocumentPart mainPart)
    {
        // External links carry an r:id pointing at a HyperlinkRelationship; internal links to a
        // bookmark carry a w:anchor. Combine both: an external target may also include a sub-anchor.
        string? target = null;
        if (hyperlink.Id?.Value is { } relationshipId)
        {
            HyperlinkUrls(ResolveHostPart(hyperlink, mainPart)).TryGetValue(relationshipId, out target);
        }

        if (hyperlink.Anchor?.Value is {Length: > 0} anchor)
        {
            if (target == null)
            {
                return $"#{anchor}";
            }

            return $"{target}#{anchor}";
        }

        return target;
    }

    // The addresses a part's links go to, by relationship id. The ids are the part's own: a header's rId1
    // is not the document's.
    Dictionary<string, string> HyperlinkUrls(OpenXmlPart part)
    {
        if (!hyperlinkUrls.TryGetValue(part, out var urls))
        {
            urls = new(StringComparer.Ordinal);
            foreach (var relationship in part.HyperlinkRelationships)
            {
                urls.TryAdd(
                    relationship.Id,
                    relationship.Uri.IsAbsoluteUri ? relationship.Uri.AbsoluteUri : relationship.Uri.OriginalString);
            }

            hyperlinkUrls[part] = urls;
        }

        return urls;
    }

    // Word's revision colour for a single author, sampled from its own render of
    // tracked_changes/01 at 150 DPI: (209, 52, 56). Word cycles a palette per author; only the
    // first is modelled, which covers every corpus document (one carries tracked changes at all).
    const string revisionColorHex = "D13438";

    // Which tracked-change mark a run carries, if any.
    enum RevisionMark
    {
        None,
        Inserted,
        Deleted
    }

    // The mark a run takes is read off the markup around it, not off how the parser came to it: runs are
    // reached through a content control, a hyperlink or a field as often as through the paragraph, and
    // a revision wraps them just the same inside any of those. The nearest revision is the one that
    // counts — text one reviewer inserted and another deleted is drawn deleted. A text box's runs stop
    // at their own paragraph, so a box anchored in revised text is not itself revised.
    static RevisionMark RevisionOf(OoxmlRun run)
    {
        for (var parent = run.Parent; parent != null && parent is not Paragraph; parent = parent.Parent)
        {
            switch (parent)
            {
                case DeletedRun or MoveFromRun:
                    return RevisionMark.Deleted;
                case InsertedRun or MoveToRun:
                    return RevisionMark.Inserted;
            }
        }

        return RevisionMark.None;
    }

    // A paragraph's children, with what a tracked insertion, deletion or move holds standing among them as
    // its own children do, so that each is read as any is: a run's pictures, breaks and fields included, a
    // link, a content control and an equation. So does what the other wrappers hold that a sentence can
    // have in the middle of it: custom XML markup, text set in a direction of its own (w:dir, w:bdo) and an
    // mc:AlternateContent. (Smart tags are gone by here: see SmartTags.)
    //
    // Tracked changes render as Word PRINTS them, which is the All Markup view: an insertion underlined
    // and a deletion struck through, both in the revision colour (tracked_changes/01). The revision
    // metadata stays on ParsedDocument.TrackedChanges.
    //
    // A move is a deletion where the text was and an insertion where it went, and is drawn as the two.
    // (Word's own markup sets a move apart in green with doubled rules; that distinction is not
    // modelled.) Which mark a run takes is read off the markup around it — see RevisionOf.
    static IEnumerable<OpenXmlElement> ParagraphChildren(OpenXmlElement container)
    {
        foreach (var child in container.ChildElements)
        {
            var content = child switch
            {
                InsertedRun or DeletedRun or MoveToRun or MoveFromRun => child,
                CustomXmlRun or BidirectionalEmbedding or BidirectionalOverride => child,
                AlternateContent alternate => alternate.SelectedBranch(),
                _ => null
            };

            if (content == null)
            {
                yield return child;
                continue;
            }

            foreach (var nested in ParagraphChildren(content))
            {
                yield return nested;
            }
        }
    }

    // A run's children, each with whether it is the run's own. Text can stand in an mc:AlternateContent of
    // the run instead, as Word writes an emoji its older versions had no way to name (w16se:symEx, with the
    // character itself as the fallback). It takes no position in the run (SourceRuns), so it is marked as
    // not the run's own. A picture or a shape in one, which is what most hold, is the caller's of ParseRun.
    static IEnumerable<(OpenXmlElement Child, bool Own)> RunChildren(OoxmlRun run)
    {
        foreach (var child in run.ChildElements)
        {
            yield return (child, true);
            if (child is not AlternateContent alternate)
            {
                continue;
            }

            foreach (var chosen in alternate.SelectedBranch()?.ChildElements ?? [])
            {
                if (chosen is not (Drawing or Picture or OfficeOpenXml.Wordprocessing.EmbeddedObject))
                {
                    yield return (chosen, false);
                }
            }
        }
    }

    RunProperties ApplyComment(RunProperties properties, OoxmlRun run)
    {
        if (commentedRuns != null &&
            commentedRuns.TryGetValue(run, out var id))
        {
            return properties with
            {
                CommentId = id
            };
        }

        return properties;
    }

    // A run whose formatting a tracked change altered (w:rPrChange) keeps its new look, uncoloured,
    // and takes Word's change bar beside its line as an inserted or deleted run does.
    static RunProperties ApplyFormatRevision(RunProperties properties, OoxmlRun run)
    {
        if (!properties.IsRevisionMark &&
            run.RunProperties?.GetFirstChild<RunPropertiesChange>() != null)
        {
            return properties with
            {
                IsRevisionMark = true
            };
        }

        return properties;
    }

    // What a list's marker is drawn in: the look of its paragraph's mark, with what its level states over it. The
    // paragraph's runs have no part in it. Word 16's XPS (2026-12-27, a list item for each property on the level,
    // the mark, the paragraph's style and the run, in modes 12 and 15):
    // * the mark's and its style's font, size, colour, bold, italic, strikes, capitals, highlight, vertical
    //   alignment, position, spacing, scale, outline and character style are the number's; their underline and
    //   shading are not, though the level's own are, and small capitals never are;
    // * it is not kerned, whatever asks for it (_probe_numkern: "AVAVA1." in four fonts, w:kern on the level, the
    //   mark and the style);
    // * a level's w:b w:val="0" takes a bold mark's weight off, its w:color w:val="auto" a red one's colour; its
    //   w:rStyle does nothing, nor does a w:rFonts with no w:ascii (a symbol face is the marker's to swap);
    // * a hidden mark's number is shown, and a hidden level's is not;
    // * the number of an inserted or deleted mark is marked as inserted or deleted text is.
    RunProperties MarkerLook(NumberingSymbolRunProperties? level, ParagraphMarkRunProperties? mark, MainDocumentPart mainPart, string? styleId)
    {
        var plainKey = (level, styleId, tableStyleRunDefaults);
        var isPlain = mark is not {HasChildren: true};
        if (isPlain &&
            plainMarkers.TryGetValue(plainKey, out var plain))
        {
            return plain;
        }

        var merged = new OfficeOpenXml.Wordprocessing.RunProperties();
        foreach (var child in (IEnumerable<OpenXmlElement>?) mark?.ChildElements ?? [])
        {
            if (child is not (Underline or Shading or SmallCaps or Vanish or Inserted or Deleted or MoveFrom or MoveTo or ParagraphMarkRunPropertiesChange))
            {
                merged.AppendChild(child.CloneNode(true));
            }
        }

        // The SDK knows no highlight in a level's w:rPr, and it is the run's of that name read again as one
        OpenXmlElement? levelLook = level;
        if (level?.Elements<OpenXmlUnknownElement>().Any() == true)
        {
            levelLook = new OfficeOpenXml.Wordprocessing.RunProperties(level.OuterXml);
        }

        foreach (var child in (IEnumerable<OpenXmlElement>?) levelLook?.ChildElements ?? [])
        {
            if (child is RunStyle or SmallCaps ||
                (child is RunFonts fonts && (!DeclaresAsciiFont(fonts) || FontHelpers.IsProprietaryBulletFont(fonts.Ascii?.Value))))
            {
                continue;
            }

            merged.ChildElements.FirstOrDefault(_ => _.LocalName == child.LocalName && _.NamespaceUri == child.NamespaceUri)?.Remove();
            merged.AppendChild(child.CloneNode(true));
        }

        var look = ParseRunProperties(merged.HasChildren ? merged : null, mainPart, styleId);
        var underlined = look.Underline && merged.GetFirstChild<Underline>() != null;
        var filled = merged.GetFirstChild<Shading>() != null || merged.GetFirstChild<Highlight>() != null;
        if (look.Underline != underlined ||
            look.SmallCaps ||
            look.KerningMinFontSizePoints > 0 ||
            look.Border != null ||
            (look.BackgroundColorHex != null && !filled))
        {
            look = look with
            {
                Underline = underlined,
                UnderlineColorHex = underlined ? look.UnderlineColorHex : null,
                SmallCaps = false,
                KerningMinFontSizePoints = 0,
                Border = null,
                BackgroundColorHex = filled ? look.BackgroundColorHex : null
            };
        }

        if (isPlain)
        {
            return plainMarkers[plainKey] = shared.Share(look);
        }

        var revision = RevisionMark.None;
        foreach (var child in mark!.ChildElements)
        {
            revision = child switch
            {
                Deleted or MoveFrom => RevisionMark.Deleted,
                Inserted or MoveTo when revision == RevisionMark.None => RevisionMark.Inserted,
                _ => revision
            };
        }

        return ApplyRevisionMark(look, revision);
    }

    // An insertion is underlined and a deletion struck through, both recoloured. Layered over the
    // run's own properties so its font, size and weight survive.
    static RunProperties ApplyRevisionMark(RunProperties properties, RevisionMark mark) =>
        mark switch
        {
            RevisionMark.Inserted => properties with
            {
                ColorHex = revisionColorHex,
                Underline = true,
                IsRevisionMark = true,
                Revision = TrackedRevision.Inserted,
                Unmarked = properties
            },
            RevisionMark.Deleted => properties with
            {
                ColorHex = revisionColorHex,
                Strikethrough = true,
                IsRevisionMark = true,
                Revision = TrackedRevision.Deleted,
                Unmarked = properties
            },
            _ => properties
        };

    /// <summary>
    /// The complex-script face a <c>w:rFonts</c> names outright (<c>w:cs</c>). Null when it names none:
    /// a <c>w:cstheme</c> points at the theme's complex-script typeface, which the Office themes leave
    /// empty, and the run then takes the document default's (<see cref="effectiveDefaultComplexScriptFont"/>).
    /// </summary>
    // Whether a w:rFonts names the face the run's family is read from (w:ascii or w:asciiTheme,
    // as the direct formatting sweep reads it), rather than only its complex script or east Asian
    // faces.
    static bool DeclaresAsciiFont(RunFonts? fonts) =>
        fonts != null &&
        (fonts.Ascii?.HasValue == true || fonts.AsciiTheme?.HasValue == true);

    // The fonts a run's own properties name. Word names those of an emoji it writes in an
    // mc:AlternateContent (RunChildren) in another, in the run's properties.
    static RunFonts? DeclaredFonts(OpenXmlElement? properties) =>
        properties?.GetFirstChild<RunFonts>() ??
        properties?.GetFirstChild<AlternateContent>()?.SelectedBranch()?.GetFirstChild<RunFonts>();

    static string? ComplexScriptFontFamily(RunFonts? fonts)
    {
        if (fonts?.ComplexScript?.Value is {Length: > 0} family)
        {
            return family;
        }

        return null;
    }

    /// <summary>
    /// The East Asian face a <c>w:rFonts</c> names — <c>w:eastAsia</c> directly, or the theme slot
    /// <c>w:eastAsiaTheme</c> points at. Null when it names neither.
    /// </summary>
    string? EastAsiaFontFamily(RunFonts? fonts)
    {
        if (fonts == null)
        {
            return null;
        }

        if (fonts.EastAsiaTheme?.HasValue == true &&
            currentThemeFonts != null)
        {
            var themeValue = ((IEnumValue) fonts.EastAsiaTheme.Value).Value;
            if (currentThemeFonts.ResolveFont(themeValue) is { } themed)
            {
                return themed;
            }
        }

        if (fonts.EastAsia?.HasValue == true)
        {
            return fonts.EastAsia.Value;
        }

        return null;
    }

    // The East Asian face of a run: what its own w:rFonts names, else its character style, its paragraph's
    // style, and the document's defaults.
    string? EastAsiaFontOf(OpenXmlElement? runProperties, MainDocumentPart mainPart, string? paragraphStyleId) =>
        EastAsiaFontFamily(DeclaredFonts(runProperties)) ??
        StyleEastAsiaFont(mainPart, runProperties?.GetFirstChild<RunStyle>()?.Val?.Value) ??
        StyleEastAsiaFont(mainPart, paragraphStyleId ?? defaultParagraphStyleId ?? "Normal") ??
        defaultEastAsiaFontFamily;

    string? StyleEastAsiaFont(MainDocumentPart mainPart, string? styleId)
    {
        if (styleId == null)
        {
            return null;
        }

        if (styleEastAsiaFonts.TryGetValue(styleId, out var known))
        {
            return known;
        }

        string? family = null;
        var style = LookupStyle(mainPart, styleId);
        // Bounded, so a chain that loops back on itself ends.
        for (var depth = 0; style != null && family == null && depth < 16; depth++)
        {
            family = EastAsiaFontFamily(DeclaredFonts(style.StyleRunProperties));
            style = style.BasedOn?.Val?.Value is { } basedOn ? LookupStyle(mainPart, basedOn) : null;
        }

        styleEastAsiaFonts[styleId] = family;
        return family;
    }

    /// <summary>
    /// The properties of a run whose text is <paramref name="text"/>, with its East Asian font where the
    /// text has characters Word sets in it whatever the run's font has
    /// (<see cref="GlyphLenders.IsEastAsian"/>, <see cref="RunProperties.EastAsiaFontFamily"/>). Any other
    /// run is left without, so that it stays one stretch with those formatted like it.
    /// </summary>
    RunProperties ApplyEastAsiaFont(RunProperties properties, OoxmlRun run, string text, MainDocumentPart mainPart, string? paragraphStyleId)
    {
        properties = ApplyEastAsiaHint(properties, run, text, mainPart, paragraphStyleId);
        if (!text.EnumerateRunes().Any(_ => GlyphLenders.IsEastAsian(_.Value)))
        {
            return properties;
        }

        return shared.Share(
            properties with
            {
                EastAsiaFontFamily = EastAsiaFontOf(run.RunProperties, mainPart, paragraphStyleId) ?? unnamedEastAsiaFontFamily
            });
    }

    /// <summary>
    /// <c>w:rFonts/@w:hint="eastAsia"</c> (ECMA-376 §17.3.2.26): characters whose script is
    /// ambiguous — the general punctuation, symbol, arrow, box-drawing, geometric-shape and dingbat
    /// blocks from U+2010 to U+2FFF, the CJK blocks above U+3000, and a handful of Latin-1
    /// punctuation — draw in the run's East Asian face rather than its ASCII/high-ANSI one. A run
    /// made only of such characters is switched here; a run mixing them with Latin text keeps its
    /// Latin face, since the model carries one face per run.
    ///
    /// Word-read on wedding/10, whose two checkbox runs carry <c>hint="eastAsia"</c> with an
    /// <c>eastAsia="MS Gothic"</c> and no ASCII face and render Word's MS Gothic ☐ (U+2610) like
    /// the 134 rows that name MS Gothic outright; and on wedding/04, whose checkbox cells carry the
    /// bare hint and take the docDefaults <c>eastAsia="MS Mincho"</c>.
    /// </summary>
    RunProperties ApplyEastAsiaHint(RunProperties properties, OoxmlRun run, string text, MainDocumentPart mainPart, string? paragraphStyleId)
    {
        if (DeclaredFonts(run.RunProperties)?.Hint?.Value != FontTypeHintValues.EastAsia || text.Length == 0)
        {
            return properties;
        }

        var hinted = false;
        foreach (var ch in text)
        {
            if (ch == ' ')
            {
                continue;
            }

            if (!IsEastAsiaHinted(ch))
            {
                return properties;
            }

            hinted = true;
        }

        if (!hinted)
        {
            return properties;
        }

        var family = EastAsiaFontOf(run.RunProperties, mainPart, paragraphStyleId);
        if (family == null || string.Equals(family, properties.FontFamily, StringComparison.OrdinalIgnoreCase))
        {
            return properties;
        }

        return shared.Share(
            properties with
            {
                FontFamily = family
            });
    }

    static bool IsEastAsiaHinted(char ch) =>
        ch is >= '\u3000' or >= '\u2010' and <= '\u2FFF' or '\u00A1' or '\u00A4' or '\u00A7' or '\u00A8' or '\u00AA' or '\u00AD' or '\u00AF'
            or >= '\u00B0' and <= '\u00B4' or >= '\u00B6' and <= '\u00BA' or >= '\u00BC' and <= '\u00BF'
            or '\u00D7' or '\u00F7';

    // The guide of a w:ruby, null for one with no text to show. Without a size of its own (w:hps) it is as
    // large as its run says, and without an alignment centred, as Word has them. What Word leaves off a guide
    // is left off here (probed 2026-12-24, Word 16): its weight and slant, its rules, its highlight, its
    // tracking, its raise and its emphasis marks.
    RubyGuide? ParseRubyGuide(Ruby ruby, MainDocumentPart mainPart, string? paragraphStyleId)
    {
        var content = ruby.GetFirstChild<RubyContent>();
        var text = string.Concat(content?.Descendants<Text>().Select(_ => _.Text) ?? []).ReplaceSeparatorsWithSpace();
        if (text.Length == 0 ||
            content!.Descendants<OoxmlRun>().FirstOrDefault(_ => _.GetFirstChild<Text>() != null) is not { } run)
        {
            return null;
        }

        var properties = ApplyRevisionMark(ParseRunProperties(run.RunProperties, mainPart, paragraphStyleId), RevisionOf(run));
        if (properties.Hidden)
        {
            return null;
        }

        var declared = ruby.GetFirstChild<RubyProperties>();
        var size = declared?.GetFirstChild<PhoneticGuideTextFontSize>()?.Val.HalfPointsToPoints() ?? properties.FontSizePoints;
        var raise = declared?.GetFirstChild<PhoneticGuideRaise>()?.Val.HalfPointsToPoints() ?? RubyGuide.DefaultRaisePoints;
        return new()
        {
            Text = text,
            Alignment = declared?.GetFirstChild<RubyAlign>()?.Val?.InnerText switch
            {
                "distributeLetter" => RubyAlignment.DistributeLetter,
                "distributeSpace" => RubyAlignment.DistributeSpace,
                "left" => RubyAlignment.Left,
                "right" => RubyAlignment.Right,
                "rightVertical" => RubyAlignment.RightVertical,
                _ => RubyAlignment.Center
            },
            RaisePoints = Math.Clamp(raise, -OoxmlUnits.MaxFontSizePoints, OoxmlUnits.MaxFontSizePoints),
            Properties = ApplyEastAsiaFont(
                properties with
                {
                    // One of no size at all is drawn a point tall
                    FontSizePoints = Math.Clamp(size, 1, OoxmlUnits.MaxFontSizePoints),
                    Bold = false,
                    Italic = false,
                    Underline = false,
                    Strikethrough = false,
                    DoubleStrikethrough = false,
                    BackgroundColorHex = null,
                    Border = null,
                    CharacterSpacingPoints = 0,
                    BaselineShiftPoints = 0,
                    EmphasisMark = EmphasisMark.None
                },
                run,
                text,
                mainPart,
                paragraphStyleId)
        };
    }

    // The look of a phonetic guide's base: its own runs' in all but the rules, the highlight and the border
    // about it, which are the run's that holds the w:ruby (its own underline is not drawn at all), and the
    // raise and the emphasis marks, which are that run's alone. Probed 2026-12-24 (Word 16).
    static RunProperties RubyBase(RunProperties own, RunProperties holder) =>
        own with
        {
            Underline = holder.Underline,
            UnderlineStyle = holder.UnderlineStyle,
            UnderlineColorHex = holder.UnderlineColorHex,
            Strikethrough = own.Strikethrough || holder.Strikethrough,
            DoubleStrikethrough = own.DoubleStrikethrough || holder.DoubleStrikethrough,
            BackgroundColorHex = own.BackgroundColorHex ?? holder.BackgroundColorHex,
            Border = own.Border ?? holder.Border,
            BaselineShiftPoints = holder.BaselineShiftPoints,
            EmphasisMark = holder.EmphasisMark,
            Unmarked = own.Unmarked == null ? null : RubyBase(own.Unmarked, holder.Unmarked ?? holder)
        };

    // placesAt, when given, is told of each page or column break among the run's children, of each field
    // character, and of each that is or can hold a drawing, how many of the model runs come before it, for
    // the caller to break the paragraph, follow the field or draw there.
    List<Run> ParseRun(OoxmlRun run, MainDocumentPart mainPart, string? paragraphStyleId = null, string? hyperlinkUrl = null, bool emitLineBreaks = false, Dictionary<OpenXmlElement, int>? placesAt = null)
    {
        var result = new List<Run>();
        RunProperties? properties = null;

        RunProperties GetProperties() =>
            properties ??= shared.Share(
                ApplyComment(
                    ApplyFormatRevision(
                        ApplyRevisionMark(
                            ParseRunProperties(run.RunProperties, mainPart, paragraphStyleId),
                            RevisionOf(run)),
                        run),
                    run));

        // w:vanish — drop hidden runs at parse time so they don't enter
        // measurement or rendering. Cheaper than filtering at every render call site.
        if (GetProperties().Hidden)
        {
            return result;
        }

        // Walk children in order so w:tab splits the run into separate model Runs (text, tab, text, ...)
        var textBuilder = new StringBuilder();

        // Where each model run's text sits in this w:r, for Run.Source. position counts what the
        // children walked so far took (SourceRuns.Length, the count the review code splits a run by),
        // and textStart is where the text being gathered began. Everything that takes a position
        // either joins the gathered text or flushes it first, so a model run's characters are always
        // consecutive positions.
        var sourceRun = 0;
        var stamped = runOrdinals?.TryGetValue(run, out sourceRun) == true;
        var position = 0;
        var textStart = 0;

        // Whether the child being read is the run's own, and takes positions in it (RunChildren).
        var inPosition = true;

        RunSource? SourceAt(int start, bool atomic = false)
        {
            if (!stamped ||
                !inPosition)
            {
                return null;
            }

            return new RunSource(sourceRun, start, atomic);
        }

        void GatherText(string text)
        {
            if (textBuilder.Length == 0)
            {
                textStart = position;
            }

            textBuilder.Append(text);
        }

        void FlushText()
        {
            if (textBuilder.Length == 0)
            {
                return;
            }

            var text = textBuilder.ToString();
            result.Add(
                new()
                {
                    Text = text,
                    Properties = ApplyEastAsiaFont(GetProperties(), run, text, mainPart, paragraphStyleId),
                    HyperlinkUrl = hyperlinkUrl,
                    Source = SourceAt(textStart)
                });
            textBuilder.Clear();
        }

        foreach (var (child, own) in RunChildren(run))
        {
            if (own != inPosition)
            {
                FlushText();
                inPosition = own;
            }

            switch (child)
            {
                case Text textElement:
                    GatherText(SourceRuns.EffectiveText(textElement.Text, textElement.Space?.Value).ReplaceSeparatorsWithSpace());
                    break;
                // w:delText carries the text of a tracked deletion: a sibling type of w:t, not a subclass.
                case DeletedText deletedText:
                    GatherText(SourceRuns.EffectiveText(deletedText.Text, deletedText.Space?.Value).ReplaceSeparatorsWithSpace());
                    break;
                case SoftHyphen:
                    GatherText(softHyphen);
                    break;
                case NoBreakHyphen:
                    GatherText(nonBreakingHyphen);
                    break;
                // A w:sym — Word's Insert Symbol, and how a generated checkbox is often written
                // (Wingdings F0FE ☑, F06F ☐). A run of its own in the named font, which layout draws
                // from that font or, where it is missing, from the character's Unicode equivalent.
                case SymbolChar symbolChar when ParseSymbol(symbolChar, GetProperties().FontFamily) is { } symbol:
                    FlushText();
                    result.Add(
                        new()
                        {
                            Text = SymbolFonts.Text(symbol.Font, symbol.Code),
                            Properties = GetProperties() with
                            {
                                FontFamily = symbol.Font
                            },
                            Symbol = symbol,
                            HyperlinkUrl = hyperlinkUrl
                        });
                    break;
                // A w:ruby — a phonetic guide (furigana, pinyin) over its base text. The base runs
                // join into one run in the first one's formatting, carrying the guide; without a guide
                // the base runs stand as they are.
                case Ruby ruby:
                    FlushText();
                    var baseRuns = new List<Run>();
                    foreach (var baseRun in ruby.GetFirstChild<RubyBase>()?.Elements<OoxmlRun>() ?? [])
                    {
                        baseRuns.AddRange(ParseRun(baseRun, mainPart, paragraphStyleId, hyperlinkUrl));
                    }

                    if (ParseRubyGuide(ruby, mainPart, paragraphStyleId) is not { } guide ||
                        baseRuns.Count == 0 ||
                        baseRuns.Any(_ => _.IsTab || _.Symbol != null || _.FootnoteReferenceId != null || _.EndnoteReferenceId != null))
                    {
                        result.AddRange(baseRuns);
                        break;
                    }

                    result.Add(
                        new()
                        {
                            Text = string.Concat(baseRuns.Select(_ => _.Text)),
                            Properties = shared.Share(RubyBase(baseRuns[0].Properties, GetProperties())),
                            Ruby = guide,
                            HyperlinkUrl = hyperlinkUrl
                        });
                    break;
                case TabChar:
                    FlushText();
                    result.Add(
                        new()
                        {
                            Text = "\t",
                            Properties = GetProperties(),
                            IsTab = true,
                            HyperlinkUrl = hyperlinkUrl,
                            Source = SourceAt(position)
                        });
                    break;
                // w:ptab — an absolute position tab. Carried through as a tab run with the position
                // attached, since where it lands depends on the measure the paragraph ends up in.
                case OfficeOpenXml.Wordprocessing.PositionalTab positionalTab:
                    FlushText();
                    result.Add(
                        new()
                        {
                            Text = "\t",
                            Properties = GetProperties(),
                            IsTab = true,
                            PositionalTab = new()
                            {
                                Alignment = MapPositionalTabAlignment(positionalTab.Alignment?.InnerText),
                                Leader = MapTabLeader(positionalTab.Leader?.InnerText),
                                RelativeTo = MapPositionalTabBase(positionalTab.RelativeTo?.InnerText)
                            },
                            HyperlinkUrl = hyperlinkUrl,
                            Source = SourceAt(position)
                        });
                    break;
                // A w:footnoteReference / w:endnoteReference marks where a note is cited. The note
                // body lives in footnotes.xml / endnotes.xml (ExtractFootnotes / ExtractEndnotes);
                // here we only record the citation position as an empty marker run so the text
                // exporters can emit a reference and a trailing notes section.
                case FootnoteReference {Id.Value: var footnoteId, CustomMarkFollows.Value: true}:
                    FlushText();
                    customMarkFootnotes.Add(NoteId(footnoteId));
                    result.Add(
                        new()
                        {
                            Text = "",
                            Properties = GetProperties(),
                            HyperlinkUrl = hyperlinkUrl,
                            FootnoteReferenceId = NoteId(footnoteId),
                            Source = SourceAt(position, atomic: true)
                        });
                    break;
                case FootnoteReference {Id.Value: var footnoteId}:
                    FlushText();
                    var footnoteKey = NoteId(footnoteId);
                    if (!footnoteCitationNumbers.TryGetValue(footnoteKey, out var footnoteNumber))
                    {
                        footnoteNumber = ++footnotesInSection;
                        footnoteCitationNumbers[footnoteKey] = footnoteNumber;
                    }

                    result.Add(
                        new()
                        {
                            // The visible reference mark: the citation ordinal in the document's
                            // footnote number format, superscripted - the raster/PDF backends draw
                            // the run as-is. The exporters branch on FootnoteReferenceId before
                            // Text, so they keep their own markers.
                            Text = NumberingParser.FormatNumber(footnoteNumber, footnoteNumberFormat),
                            Properties = GetProperties() with
                            {
                                VerticalAlignment = VerticalRunAlignment.Superscript
                            },
                            HyperlinkUrl = hyperlinkUrl,
                            FootnoteReferenceId = footnoteKey,
                            Source = SourceAt(position, atomic: true)
                        });
                    break;
                case EndnoteReference {Id.Value: var endnoteId, CustomMarkFollows.Value: true}:
                    FlushText();
                    customMarkEndnotes.Add(NoteId(endnoteId));
                    result.Add(
                        new()
                        {
                            Text = "",
                            Properties = GetProperties(),
                            HyperlinkUrl = hyperlinkUrl,
                            EndnoteReferenceId = NoteId(endnoteId),
                            Source = SourceAt(position, atomic: true)
                        });
                    break;
                case EndnoteReference {Id.Value: var endnoteId}:
                    FlushText();
                    var endnoteKey = NoteId(endnoteId);
                    if (!endnoteCitationNumbers.TryGetValue(endnoteKey, out var endnoteNumber))
                    {
                        endnoteNumber = ++endnotesInSection;
                        endnoteCitationNumbers[endnoteKey] = endnoteNumber;
                    }

                    result.Add(
                        new()
                        {
                            Text = NumberingParser.FormatNumber(endnoteNumber, endnoteNumberFormat),
                            Properties = GetProperties() with
                            {
                                VerticalAlignment = VerticalRunAlignment.Superscript
                            },
                            HyperlinkUrl = hyperlinkUrl,
                            EndnoteReferenceId = endnoteKey,
                            Source = SourceAt(position, atomic: true)
                        });
                    break;
                // A w:footnoteRef / w:endnoteRef inside a note's own body draws the note's number — the
                // citation ordinal in the document's format — in the run's formatting (Word's
                // FootnoteReference style makes it superscript; nothing is forced here, and a note
                // authored without the run shows no number, as document_capture/01's reference does).
                case FootnoteReferenceMark when noteReferenceText != null:
                case EndnoteReferenceMark when noteReferenceText != null:
                    FlushText();
                    result.Add(
                        new()
                        {
                            Text = noteReferenceText,
                            Properties = GetProperties(),
                            HyperlinkUrl = hyperlinkUrl
                        });
                    break;
                // A <w:br/> inside a run becomes a newline at its document position, so text on
                // either side of it (e.g. <w:r><w:br/><w:t>An</w:t></w:r>) survives in order.
                // Opt-in: callers that emit their own break runs (the SDT paths) leave this off.
                // Page/column breaks are structural and stay with the caller's paragraph splitting.
                case Break structural when placesAt != null &&
                                           (structural.Type?.Value == BreakValues.Page || structural.Type?.Value == BreakValues.Column):
                    FlushText();
                    placesAt[structural] = result.Count;
                    break;
                // The run's drawings are the caller's to draw, and its fields the caller's to follow, each at
                // its place in the text.
                case Drawing or AlternateContent or Picture or OoxmlEmbeddedObject or FieldChar when placesAt != null:
                    FlushText();
                    placesAt[child] = result.Count;
                    break;
                case Break breakChild when emitLineBreaks &&
                                           breakChild.Type?.Value != BreakValues.Page &&
                                           breakChild.Type?.Value != BreakValues.Column:
                    FlushText();
                    result.Add(
                        new()
                        {
                            Text = "\n",
                            Properties = GetProperties(),
                            HyperlinkUrl = hyperlinkUrl,
                            Source = SourceAt(position)
                        });
                    break;
            }

            if (own)
            {
                position += SourceRuns.Length(child);
            }
        }

        FlushText();
        return result;
    }

    // w:char is a hex code (F0FE, or its low byte FE); w:font falls back to the run's own face. A code
    // that is not hex, or is no single UTF-16 character, names nothing a run can carry and is left out.
    static RunSymbol? ParseSymbol(SymbolChar symbolChar, string runFont)
    {
        if (!int.TryParse(symbolChar.Char?.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var code) ||
            code is <= 0 or > 0xFFFF or >= 0xD800 and <= 0xDFFF)
        {
            return null;
        }

        var font = symbolChar.Font?.Value;
        if (string.IsNullOrWhiteSpace(font))
        {
            font = runFont;
        }

        return new(font, (char) code);
    }

    // props is any rPr-shaped element: a run's w:rPr (OoxmlRunProperties) or a paragraph
    // mark's w:pPr/w:rPr (ParagraphMarkRunProperties) — both carry the same children.
    RunProperties ParseRunProperties(OpenXmlElement? props, MainDocumentPart mainPart, string? paragraphStyleId = null)
    {
        // Start with defaults from paragraph style if available
        // With no explicit style it is the one marked w:default, whose id is its name in the language of the
        // Word that made it ("Standard" in German)
        RunProperties? styleDefaults = null;
        if (styleRunProperties != null)
        {
            var styleId = paragraphStyleId ?? defaultParagraphStyleId ?? "Normal";
            styleRunProperties.TryGetValue(styleId, out styleDefaults);
        }

        var documentRun = documentDeclaredRunProperties;

        // If no inline properties, return style defaults or empty properties.
        // When neither is present, anchor the font to the document default rather than the
        // RunProperties record's static default (which is Georgia, the cross-platform fallback).
        //
        // A run inside a styled table skips this shortcut even with no rPr of its own: the table style's
        // rung still has to be layered in below, and taking the style defaults verbatim here would drop it.
        if (props == null &&
            tableStyleRunDefaults == null)
        {
            if (styleDefaults != null)
            {
                // The style-chain sentinel for w:color w:val="auto" must not escape into the model,
                // and a colourless chain still resolves to the contextual automatic colour (white on
                // a dark w:background). Styles absorb defaultRunColorHex when they are built, so a
                // null here means the whole chain is colourless.
                var styleColor = styleDefaults.ColorHex == automaticColorSentinel
                    ? automaticRunColorHex
                    : styleDefaults.ColorHex ?? automaticRunColorHex;
                if (styleColor == styleDefaults.ColorHex)
                {
                    return styleDefaults;
                }

                if (!recolouredStyleRuns.TryGetValue(styleDefaults, out var recoloured))
                {
                    recoloured = shared.Share(
                        styleDefaults with
                        {
                            ColorHex = styleColor
                        });
                    recolouredStyleRuns[styleDefaults] = recoloured;
                }

                return recoloured;
            }

            if (plainRun != null)
            {
                return plainRun;
            }

            var (plainColor, plainGradient) = Filled(defaultRunColorHex ?? automaticRunColorHex, documentRun?.TextFill);
            return plainRun = shared.Share(
                new RunProperties
                {
                    FontFamily = effectiveDefaultFont,
                    FontSizePoints = effectiveDefaultFontSizePoints,
                    KerningMinFontSizePoints = effectiveDefaultKerningMinPoints,
                    Ligatures = LigaturesOf(default),
                    Typography = TypographyOf(default),
                    ColorHex = plainColor,
                    Gradient = plainGradient,
                    Bold = documentRun?.Bold ?? false,
                    Italic = documentRun?.Italic ?? false,
                    Strikethrough = documentRun?.Strikethrough ?? false,
                    DoubleStrikethrough = documentRun?.DoubleStrikethrough ?? false,
                    EmphasisMark = documentRun?.EmphasisMark ?? EmphasisMark.None,
                    AllCaps = documentRun?.AllCaps ?? false,
                    SmallCaps = documentRun?.SmallCaps ?? false,
                    Emboss = documentRun?.Emboss ?? false,
                    Imprint = documentRun?.Imprint ?? false,
                    OutlineOnly = documentRun?.OutlineOnly ?? false,
                    Hidden = documentRun?.Hidden ?? false,
                    Languages = documentLanguages
                });
        }

        // Start with style defaults or built-in defaults
        var fontFamily = styleDefaults?.FontFamily ?? effectiveDefaultFont;
        var fontSize = styleDefaults?.FontSizePoints ?? effectiveDefaultFontSizePoints;
        var bold = styleDefaults?.Bold ?? documentRun?.Bold ?? false;
        var italic = styleDefaults?.Italic ?? documentRun?.Italic ?? false;
        var underline = styleDefaults?.Underline ?? false;
        var underlineStyle = styleDefaults?.UnderlineStyle ?? UnderlineStyle.Single;
        var strikethrough = styleDefaults?.Strikethrough ?? documentRun?.Strikethrough ?? false;
        var doubleStrikethrough = styleDefaults?.DoubleStrikethrough ?? documentRun?.DoubleStrikethrough ?? false;
        var allCaps = styleDefaults?.AllCaps ?? documentRun?.AllCaps ?? false;
        var smallCaps = styleDefaults?.SmallCaps ?? documentRun?.SmallCaps ?? false;
        var emboss = styleDefaults?.Emboss ?? documentRun?.Emboss ?? false;
        var imprint = styleDefaults?.Imprint ?? documentRun?.Imprint ?? false;
        var outlineOnly = styleDefaults?.OutlineOnly ?? documentRun?.OutlineOnly ?? false;
        var hidden = styleDefaults?.Hidden ?? documentRun?.Hidden ?? false;
        var languages = styleDefaults?.Languages ?? documentLanguages;
        var color = styleDefaults?.ColorHex ?? defaultRunColorHex ?? automaticRunColorHex;
        var kerningMinFontSize = styleDefaults?.KerningMinFontSizePoints ?? effectiveDefaultKerningMinPoints;

        // Inside a styled table the ladder has an extra rung: document defaults, then the table style
        // (whole-table rPr with the cell's conditional region over it), then the paragraph style, then
        // the direct formatting applied below (ECMA-376 §17.7.2). Because styleDefaults has already
        // folded the document defaults in, a value is only the table style's to take when the paragraph
        // chain did not declare it — which is what styleDeclaredRunProperties records.
        //
        // Toggles do not layer, they XOR across the two style rungs (§17.7.3) — Word-probed: a firstRow
        // region declaring w:b renders NOT bold under a paragraph style that also declares w:b, and bold
        // under one declaring w:b w:val="0". Direct formatting still overrides outright, further down.
        if (tableStyleRunDefaults is { } tableRun)
        {
            DeclaredRunProperties? paragraphDeclared = null;
            styleDeclaredRunProperties?.TryGetValue(paragraphStyleId ?? defaultParagraphStyleId ?? "Normal", out paragraphDeclared);

            fontFamily = paragraphDeclared?.FontFamily ?? tableRun.FontFamily ?? fontFamily;
            fontSize = paragraphDeclared?.FontSizePoints ?? tableRun.FontSizePoints ?? fontSize;
            color = paragraphDeclared?.ColorHex ?? tableRun.ColorHex ?? color;
            bold = DeclaredRunProperties.ToggleAcross(bold, tableRun.Bold, documentRun?.Bold);
            italic = DeclaredRunProperties.ToggleAcross(italic, tableRun.Italic, documentRun?.Italic);
            strikethrough = DeclaredRunProperties.ToggleAcross(strikethrough, tableRun.Strikethrough, documentRun?.Strikethrough);
            allCaps = DeclaredRunProperties.ToggleAcross(allCaps, tableRun.AllCaps, documentRun?.AllCaps);
            smallCaps = DeclaredRunProperties.ToggleAcross(smallCaps, tableRun.SmallCaps, documentRun?.SmallCaps);
            emboss = DeclaredRunProperties.ToggleAcross(emboss, tableRun.Emboss, documentRun?.Emboss);
            imprint = DeclaredRunProperties.ToggleAcross(imprint, tableRun.Imprint, documentRun?.Imprint);
            outlineOnly = DeclaredRunProperties.ToggleAcross(outlineOnly, tableRun.OutlineOnly, documentRun?.OutlineOnly);
            hidden = DeclaredRunProperties.ToggleAcross(hidden, tableRun.Hidden, documentRun?.Hidden);
            doubleStrikethrough = paragraphDeclared?.DoubleStrikethrough ?? tableRun.DoubleStrikethrough ?? doubleStrikethrough;
            underline = paragraphDeclared?.Underline ?? tableRun.Underline ?? underline;
            kerningMinFontSize = paragraphDeclared?.KerningMinFontSizePoints ?? tableRun.KerningMinFontSizePoints ?? kerningMinFontSize;
        }

        if (color == automaticColorSentinel)
        {
            color = automaticRunColorHex;
        }

        var backgroundColor = styleDefaults?.BackgroundColorHex;
        var verticalAlignment = styleDefaults?.VerticalAlignment ?? VerticalRunAlignment.Baseline;
        var characterSpacing = styleDefaults?.CharacterSpacingPoints ?? 0.0;
        var characterScale = styleDefaults?.CharacterScalePercent ?? 100;

        // Override with inline properties, read in one pass over the children; ??= keeps
        // GetFirstChild's first-in-document-order semantics on duplicate children.
        var runFonts = DeclaredFonts(props);
        FontSize? fontSizeElement = null;
        Bold? boldElement = null;
        Italic? italicElement = null;
        Underline? underlineElement = null;
        Strike? strikeElement = null;
        DoubleStrike? doubleStrikeElement = null;
        Caps? capsElement = null;
        SmallCaps? smallCapsElement = null;
        Languages? languagesElement = null;
        Spacing? spacingElement = null;
        CharacterScale? characterScaleElement = null;
        Kern? kernElement = null;
        RightToLeftText? rtlElement = null;
        W14.TextOutlineEffect? outlineEffectElement = null;
        W14.Shadow? shadowElement = null;
        W14.Glow? glowElement = null;
        W14.Reflection? reflectionElement = null;
        VerticalTextAlignment? vertAlignElement = null;
        Color? colorElement = null;
        Shading? shadingElement = null;
        Highlight? highlightElement = null;
        RunStyle? runStyleElement = null;
        Vanish? vanishElement = null;
        Position? positionElement = null;
        Border? bdrElement = null;
        Emboss? embossElement = null;
        Imprint? imprintElement = null;
        Outline? outlineElement = null;

        // props is null for a run inside a styled table that carries no rPr of its own — it still has to
        // reach the layering above, so the direct-formatting sweep simply finds nothing.
        foreach (var child in (IEnumerable<OpenXmlElement>?) props?.ChildElements ?? [])
        {
            switch (child)
            {
                case FontSize element:
                    fontSizeElement ??= element;
                    break;
                case Bold element:
                    boldElement ??= element;
                    break;
                case Italic element:
                    italicElement ??= element;
                    break;
                case Underline element:
                    underlineElement ??= element;
                    break;
                case Strike element:
                    strikeElement ??= element;
                    break;
                case DoubleStrike element:
                    doubleStrikeElement ??= element;
                    break;
                case Caps element:
                    capsElement ??= element;
                    break;
                case SmallCaps element:
                    smallCapsElement ??= element;
                    break;
                case Languages element:
                    languagesElement ??= element;
                    break;
                case Spacing element:
                    spacingElement ??= element;
                    break;
                case CharacterScale element:
                    characterScaleElement ??= element;
                    break;
                case Kern element:
                    kernElement ??= element;
                    break;
                case RightToLeftText element:
                    rtlElement ??= element;
                    break;
                case W14.TextOutlineEffect element:
                    outlineEffectElement ??= element;
                    break;
                case W14.Shadow element:
                    shadowElement ??= element;
                    break;
                case W14.Glow element:
                    glowElement ??= element;
                    break;
                case W14.Reflection element:
                    reflectionElement ??= element;
                    break;
                case VerticalTextAlignment element:
                    vertAlignElement ??= element;
                    break;
                case Color element:
                    colorElement ??= element;
                    break;
                case Shading element:
                    shadingElement ??= element;
                    break;
                case Highlight element:
                    highlightElement ??= element;
                    break;
                case RunStyle element:
                    runStyleElement ??= element;
                    break;
                case Vanish element:
                    vanishElement ??= element;
                    break;
                case SpecVanish:
                    // Only meaningful on a paragraph mark (style separator); see below.
                    break;
                case Position element:
                    positionElement ??= element;
                    break;
                case Border element:
                    bdrElement ??= element;
                    break;
                case Emboss element:
                    embossElement ??= element;
                    break;
                case Imprint element:
                    imprintElement ??= element;
                    break;
                case Outline element:
                    outlineElement ??= element;
                    break;
            }
        }

        if (runFonts != null)
        {
            if (runFonts.AsciiTheme?.HasValue == true &&
                currentThemeFonts != null)
            {
                var themeValue = ((IEnumValue) runFonts.AsciiTheme.Value).Value;
                var resolvedFont = currentThemeFonts.ResolveFont(themeValue);
                if (resolvedFont != null)
                {
                    fontFamily = resolvedFont;
                }
            }
            else if (runFonts.Ascii?.HasValue == true)
            {
                fontFamily = runFonts.Ascii.Value!;
            }
        }

        if (OoxmlUnits.FontSizeHalfPointsToPoints(fontSizeElement?.Val?.Value) is { } declaredSize)
        {
            fontSize = declaredSize;
        }

        if (boldElement != null)
        {
            bold = boldElement.IsOn();
        }

        if (italicElement != null)
        {
            italic = italicElement.IsOn();
        }

        // Word resolves w:u's w:val and w:color apart, each from the nearest rung that declares it.
        // A w:u without w:val (only a colour, as in w:u w:color="000000") draws no line of its own,
        // in Word or LibreOffice, but recolours a line a style draws; w:val="none" takes an inherited
        // line off. Probed over COM (Word 16, 2026-12-02): an underlined paragraph style under a run's
        // <w:u w:color="FF0000"/> reads Underline=single in red, and under <w:u w:val="none"/> none.
        var underlineColorHex = styleDefaults?.UnderlineColorHex;
        if (underlineElement is {Val.HasValue: true})
        {
            underline = underlineElement.Val.Value != UnderlineValues.None;
            underlineStyle = UnderlineStyleOf(underlineElement);
        }

        if (TryUnderlineColor(underlineElement, out var directUnderlineColor))
        {
            underlineColorHex = directUnderlineColor;
        }

        if (strikeElement != null)
        {
            strikethrough = strikeElement.IsOn();
        }

        if (doubleStrikeElement != null)
        {
            doubleStrikethrough = doubleStrikeElement.IsOn();
        }

        if (capsElement != null)
        {
            allCaps = capsElement.IsOn();
        }

        if (smallCapsElement != null)
        {
            smallCaps = smallCapsElement.IsOn();
        }

        // Character spacing (w:spacing in rPr — extra space between characters, in twips)
        characterSpacing = spacingElement?.Val.TwipsToPoints() ?? characterSpacing;

        if (CharacterScaleOf(characterScaleElement) is { } directScale)
        {
            characterScale = directScale;
        }

        // Kerning threshold (w:kern in rPr — half-points; 0 disables). An absent inline kern leaves
        // what the style ladder resolved above: the paragraph style's chain, the table style, or
        // the document default (ResolveDocDefaultKerningMinPoints).
        kerningMinFontSize = kernElement?.Val.HalfPointsToPoints() ?? kerningMinFontSize;

        // Word 2010's typographic features (w14:ligatures, w14:numForm and the rest), each down the ladder by
        // itself. Ligatures are set only where some rung asks for the standard ones: twenty 24pt Calibri f's
        // are 139.8pt long as ten ligatures and 146.4 as letters, and the letters are what a run gets that
        // nothing says anything about (Word 16, 2026-12-24: 26 runs under document defaults that say
        // nothing, standardContextual and none; in mode 14 the letters every time).
        var typography = (tableStyleRunDefaults?.Typography ?? default)
            .Layer(DeclaredTypographyOf(paragraphStyleId ?? defaultParagraphStyleId ?? "Normal"))
            .Layer(DeclaredTypographyOf(runStyleElement?.Val?.Value))
            .Layer(DeclaredTypography.Read(props));

        var runRtl = false;
        if (rtlElement != null)
        {
            runRtl = rtlElement.IsOn();
        }

        // w14 text effects (parameters captured for outline/shadow/glow; reflection is presence-only)
        // A run's own effect replaces its style's, an inert one included; one it does not declare
        // is its style's.
        var outline = outlineEffectElement != null ? ParseTextOutline(outlineEffectElement, color) : styleDefaults?.Outline;
        var shadow = shadowElement != null ? ParseTextShadow(shadowElement) : styleDefaults?.Shadow;
        var glow = glowElement != null ? ParseTextGlow(glowElement) : styleDefaults?.Glow;
        var hasReflection = !IsInertEffect(reflectionElement);

        // Vertical alignment (subscript/superscript)
        if (vertAlignElement?.Val?.HasValue == true)
        {
            var vertAlignVal = vertAlignElement.Val.Value;
            if (vertAlignVal == VerticalPositionValues.Superscript)
            {
                verticalAlignment = VerticalRunAlignment.Superscript;
            }
            else if (vertAlignVal == VerticalPositionValues.Subscript)
            {
                verticalAlignment = VerticalRunAlignment.Subscript;
            }
            else
            {
                verticalAlignment = VerticalRunAlignment.Baseline;
            }
        }

        // An explicit w:color on the run overrides any inherited (style / docDefaults) colour,
        // w:val="auto" included: "automatic" opts back out to Word's contrast colour (black on a
        // light page, white on a dark w:background), so it RESETS the inherited colour — a card
        // template's white docDefaults must not leak onto it. ResolveRunColor returns null for
        // auto / unresolved.
        if (colorElement != null)
        {
            color = ResolveRunColor(colorElement) ?? automaticRunColorHex;
        }

        if (shadingElement != null)
        {
            string? inlineBgColor;
            inlineBgColor = ResolveThemeFill(shadingElement);

            if (inlineBgColor == null &&
                shadingElement.Fill?.HasValue == true &&
                shadingElement.Fill.Value != "auto" &&
                shadingElement.Fill.Value != "none")
            {
                inlineBgColor = shadingElement.Fill.Value;
            }

            if (inlineBgColor != null)
            {
                backgroundColor = inlineBgColor;
            }
        }

        // w:highlight — Word's highlighter pen, distinct from w:shd. Values are a fixed
        // palette of named colors (yellow, green, cyan, ...). Mapped to BackgroundColorHex
        // so the same renderer path that handles shading paints the highlight.
        var highlightHex = highlightElement?.Val?.HasValue == true ? HighlightToHex(highlightElement.Val.Value) : null;
        if (highlightHex != null)
        {
            backgroundColor = highlightHex;
        }

        // w:vanish — hidden text, skipped during layout.
        // w:webHidden is intentionally not consumed: it hides only in web view, and Morph
        // renders for print/image so the runs stay visible (parsed-and-discarded).
        // w:specVanish does not hide a run either: ECMA-376 (specVanish) reserves it for the
        // paragraph mark of a style separator ("If this element is applied to any other run,
        // it may be ignored"), and Word and LibreOffice show text runs that carry it.
        if (vanishElement != null)
        {
            hidden = vanishElement.IsOn();
        }

        // w:position — baseline shift in half-points (positive = up, negative = down).
        // Distinct from w:vertAlign which also resizes the glyph.
        var baselineShift = positionElement?.Val.HalfPointsToPoints() ?? styleDefaults?.BaselineShiftPoints ?? 0.0;

        // w:bdr — per-run border, modelled as a single BorderEdge applied around the run's
        // measured box. Reuses ParseBorderEdge so dotted/dashed/single all flow through.
        var runBorder = styleDefaults?.Border;
        if (bdrElement != null)
        {
            var parsed = ParseBorderEdge(bdrElement);
            runBorder = parsed.IsVisible ? parsed : null;
        }

        // w:emboss / w:imprint / w:outline — three glyph-fill modifiers. Each is a presence
        // toggle (val="0" / val="false" turns it back off).
        if (embossElement != null)
        {
            emboss = embossElement.IsOn();
        }

        if (imprintElement != null)
        {
            imprint = imprintElement.IsOn();
        }

        if (outlineElement != null)
        {
            outlineOnly = outlineElement.IsOn();
        }

        // A character style (w:rStyle) applies only the properties it EXPLICITLY defines, not
        // inherited defaults: "Shade" (background colour only) must not override Heading1's size.
        var runStyleId = runStyleElement?.Val?.Value;

        // Word's print layout suppresses the Hyperlink character style inside TOC entries: a TOC
        // built with \h stamps rStyle=Hyperlink on every entry run, but Word renders them in the
        // TOC N paragraph style's formatting — no underline, no hyperlink colour
        // (business-plans/12/13/15, verified against Word's own renders). The links stay
        // functional; only the character style's visuals are dropped.
        if (runStyleId == "Hyperlink" &&
            paragraphStyleId != null &&
            paragraphStyleId.StartsWith("TOC", StringComparison.OrdinalIgnoreCase))
        {
            runStyleId = null;
        }

        if (runStyleId != null &&
            styleRunProperties != null && styleRunProperties.TryGetValue(runStyleId, out var runStyleProps))
        {
            // What the style declares, or a style it is based on: anything else in runStyleProps is the
            // document's default, and not the style's to apply.
            DeclaredRunProperties? runStyle = null;
            styleDeclaredRunProperties?.TryGetValue(runStyleId, out runStyle);

            bool Applies(DeclaredAspects aspect, bool direct) =>
                !direct && runStyle != null && (runStyle.Aspects & aspect) != 0;

            bool Toggled(bool below, OnOffType? direct, bool? declared, bool? documentDefault) =>
                direct == null ? DeclaredRunProperties.ToggleAcross(below, declared, documentDefault) : below;

            // w:rFonts applies by attribute: a run declaring only its complex script face
            // (w:cs) keeps the character style's w:ascii, as Word shows it. A form's value runs
            // carry w:rFonts w:cs="Times New Roman" under a Times New Roman character style and
            // were drawn in the theme's Calibri.
            if (Applies(DeclaredAspects.Font, DeclaresAsciiFont(runFonts)))
            {
                fontFamily = runStyleProps.FontFamily;
            }

            if (Applies(DeclaredAspects.FontSize, fontSizeElement != null))
            {
                fontSize = runStyleProps.FontSizePoints;
            }

            languages = LanguageTags.Over(languages, runStyleProps.Languages);

            // A bare w:b in a character style turns a bold paragraph's text back: resumes/18's "NotBold"
            // style is one, applied inside bold Heading2 rows, and Word renders those runs regular.
            bold = Toggled(bold, boldElement, runStyle?.Bold, documentRun?.Bold);
            italic = Toggled(italic, italicElement, runStyle?.Italic, documentRun?.Italic);
            strikethrough = Toggled(strikethrough, strikeElement, runStyle?.Strikethrough, documentRun?.Strikethrough);
            allCaps = Toggled(allCaps, capsElement, runStyle?.AllCaps, documentRun?.AllCaps);
            smallCaps = Toggled(smallCaps, smallCapsElement, runStyle?.SmallCaps, documentRun?.SmallCaps);
            emboss = Toggled(emboss, embossElement, runStyle?.Emboss, documentRun?.Emboss);
            imprint = Toggled(imprint, imprintElement, runStyle?.Imprint, documentRun?.Imprint);
            outlineOnly = Toggled(outlineOnly, outlineElement, runStyle?.OutlineOnly, documentRun?.OutlineOnly);
            hidden = Toggled(hidden, vanishElement, runStyle?.Hidden, documentRun?.Hidden);
            if (doubleStrikeElement == null)
            {
                doubleStrikethrough = runStyle?.DoubleStrikethrough ?? doubleStrikethrough;
            }

            // The character style's w:u applies by attribute, as the run's does: its w:val unless the
            // run declares one, its w:color unless the run declares one. Probed: a colour-only run
            // keeps the double line of its character style, and a colour-only character style keeps
            // the paragraph style's single line and recolours it.
            if (Applies(DeclaredAspects.UnderlineLine, underlineElement is {Val.HasValue: true}))
            {
                underline = runStyleProps.Underline;
                underlineStyle = runStyleProps.UnderlineStyle;
            }

            if (Applies(DeclaredAspects.UnderlineColor, TryUnderlineColor(underlineElement, out _)))
            {
                underlineColorHex = runStyleProps.UnderlineColorHex;
            }

            if (Applies(DeclaredAspects.CharacterSpacing, spacingElement != null))
            {
                characterSpacing = runStyleProps.CharacterSpacingPoints;
            }

            if (Applies(DeclaredAspects.CharacterScale, characterScaleElement != null))
            {
                characterScale = runStyleProps.CharacterScalePercent;
            }

            // A character style's w:kern outranks the paragraph style's and yields to the run's own.
            if (Applies(DeclaredAspects.Kerning, kernElement != null))
            {
                kerningMinFontSize = runStyleProps.KerningMinFontSizePoints;
            }

            if (Applies(DeclaredAspects.Color, colorElement != null))
            {
                color = runStyleProps.ColorHex == automaticColorSentinel
                    ? automaticRunColorHex
                    : runStyleProps.ColorHex;
            }

            if (Applies(DeclaredAspects.Shading, shadingElement != null || highlightHex != null))
            {
                backgroundColor = runStyleProps.BackgroundColorHex;
            }

            if (Applies(DeclaredAspects.VerticalAlignment, vertAlignElement != null))
            {
                verticalAlignment = runStyleProps.VerticalAlignment;
            }

            if (Applies(DeclaredAspects.Position, positionElement != null))
            {
                baselineShift = runStyleProps.BaselineShiftPoints;
            }

            if (Applies(DeclaredAspects.Border, bdrElement != null))
            {
                runBorder = runStyleProps.Border;
            }
        }

        // w:effect — animated text (blinkBackground, sparkle, etc.). Pure animation, so we
        // render the underlying text plain (parsed-and-discarded).

        // Automatic text turns white over a dark RUN shading (w:rPr/w:shd or a w:highlight), the same
        // contrast rule cell and paragraph shading get. Resolved here rather than in a post-pass because
        // the run's own fill is only in hand at this point; a null colour is what "automatic" leaves
        // behind, so an explicit w:color is never flipped.
        if (color == null &&
            backgroundColor != null &&
            IsDarkForAutomaticText(backgroundColor))
        {
            color = "FFFFFF";
        }

        (color, var gradient) = Filled(
            color,
            DeclaredRunProperties.TextFillOf(props),
            DeclaredOf(runStyleElement?.Val?.Value)?.TextFill,
            DeclaredOf(paragraphStyleId ?? defaultParagraphStyleId ?? "Normal")?.TextFill,
            tableStyleRunDefaults?.TextFill,
            documentRun?.TextFill);

        // A right-to-left run (w:rtl) or one marked complex script (w:cs) is set in the complex-script
        // slot: rFonts/@cs (or @cstheme), w:szCs, w:bCs and w:iCs rather than the Latin ones.
        // _probe_rtlfont (2026-11-29, feature_capture/01's "All features", a w:rtl run in a package
        // with no styles part) draws in Times New Roman at 12pt where its Latin text is Aptos. Only
        // the run's own and the document defaults' complex-script values are read; a style that
        // declares them is not.
        if (runRtl ||
            props?.GetFirstChild<ComplexScript>().IsOn() == true)
        {
            fontFamily = ComplexScriptFontFamily(runFonts) ?? effectiveDefaultComplexScriptFont;
            if (OoxmlUnits.FontSizeHalfPointsToPoints(props?.GetFirstChild<FontSizeComplexScript>()?.Val?.Value) is { } complexSize)
            {
                fontSize = complexSize;
            }

            if (props?.GetFirstChild<BoldComplexScript>() is { } complexBold)
            {
                bold = complexBold.IsOn();
            }

            if (props?.GetFirstChild<ItalicComplexScript>() is { } complexItalic)
            {
                italic = complexItalic.IsOn();
            }
        }

        return new()
        {
            FontFamily = fontFamily,
            FontSizePoints = fontSize,
            Bold = bold,
            Italic = italic,
            Underline = underline,
            // A colour with no line to draw is carried nowhere, so runs that differ only in it
            // still read as alike.
            UnderlineColorHex = underline ? underlineColorHex : null,
            UnderlineStyle = underlineStyle,
            DoubleStrikethrough = doubleStrikethrough,
            EmphasisMark = DeclaredRunProperties.EmphasisMarkOf(props) ??
                           DeclaredOf(runStyleElement?.Val?.Value)?.EmphasisMark ??
                           DeclaredOf(paragraphStyleId ?? defaultParagraphStyleId ?? "Normal")?.EmphasisMark ??
                           tableStyleRunDefaults?.EmphasisMark ??
                           documentRun?.EmphasisMark ??
                           EmphasisMark.None,
            DirectUnderline = underlineElement?.Val?.InnerText,
            DirectDoubleStrikethrough = doubleStrikeElement?.IsOn() == true ? true : null,
            Strikethrough = strikethrough,
            AllCaps = allCaps,
            SmallCaps = smallCaps,
            Languages = LanguageTags.Over(languages, languagesElement),
            ColorHex = color,
            Gradient = gradient,
            BackgroundColorHex = backgroundColor,
            CharacterSpacingPoints = characterSpacing,
            CharacterScalePercent = characterScale,
            VerticalAlignment = verticalAlignment,
            KerningMinFontSizePoints = kerningMinFontSize,
            Ligatures = LigaturesOf(typography),
            Typography = TypographyOf(typography),
            IsRightToLeft = runRtl,
            Outline = outline,
            Shadow = shadow,
            Glow = glow,
            HasReflection = hasReflection,
            Hidden = hidden,
            BaselineShiftPoints = baselineShift,
            Border = runBorder,
            Emboss = emboss,
            Imprint = imprint,
            OutlineOnly = outlineOnly
        };
    }

    // A w14 text effect declared with neither attributes nor children carries no effect, and Word
    // renders the run plain. feature_capture/01 is the case: its heading declares
    // <w14:shadow/> <w14:textOutline/> <w14:glow/> <w14:reflection/> all empty, and Word draws
    // "All features" as plain small caps.
    static bool IsInertEffect([NotNullWhen(false)] OpenXmlElement? element) =>
        element is null or
        {
            HasAttributes: false,
            HasChildren: false
        };

    TextOutline? ParseTextOutline(
        W14.TextOutlineEffect? element,
        string? fillColor)
    {
        // An outline strokes only with a fill: w14:noFill, or no fill at all, draws nothing
        // (agendas-minutes/08's Title declares a noFill outline).
        if (IsInertEffect(element) ||
            !element.ChildElements.Any(_ => _.LocalName is "solidFill" or "gradFill"))
        {
            return null;
        }

        // LineWidth is in EMU; default to a thin stroke when absent.
        var widthEmu = element.LineWidth?.Value ?? (long) (0.75 * OoxmlUnits.EmusPerPoint);
        var widthPoints = widthEmu / OoxmlUnits.EmusPerPoint;

        var color = ReadW14SolidFillColor(element) ?? fillColor ?? "000000";
        return new()
        {
            ColorHex = color,
            WidthPoints = widthPoints,
            Join = StrokeJoinReader.Of(element) ?? StrokeJoin.Bevel
        };
    }

    TextShadow? ParseTextShadow(W14.Shadow? element)
    {
        if (IsInertEffect(element))
        {
            return null;
        }

        // Word's defaults when attributes absent: 4pt distance, 45deg, 4pt blur, and with no colour a
        // half-transparent black. A colour declared without w14:alpha is opaque, as any OOXML colour is:
        // menus/07's Title shadow draws solid mint in Word.
        var blurPoints = (element.BlurRadius?.Value ?? (long) (4 * OoxmlUnits.EmusPerPoint)) / OoxmlUnits.EmusPerPoint;
        var distancePoints = (element.DistanceFromText?.Value ?? (long) (4 * OoxmlUnits.EmusPerPoint)) / OoxmlUnits.EmusPerPoint;
        // DirectionAngle is in 60000ths of a degree; OOXML 0deg = right, 90deg = down.
        var directionDegrees = (element.DirectionAngle?.Value ?? 2700000) / 60000.0;

        var (color, alpha) = ReadW14ColorWithAlpha(element.RgbColorModelHex, element.SchemeColor);
        return new()
        {
            ColorHex = color ?? "000000",
            BlurPoints = blurPoints,
            DistancePoints = distancePoints,
            DirectionDegrees = directionDegrees,
            AlphaPercent = alpha ?? (color == null ? 50 : 100)
        };
    }

    TextGlow? ParseTextGlow(W14.Glow? element)
    {
        if (IsInertEffect(element))
        {
            return null;
        }

        var radiusPoints = (element.GlowRadius?.Value ?? (long) (4 * OoxmlUnits.EmusPerPoint)) / OoxmlUnits.EmusPerPoint;
        var (color, alpha) = ReadW14ColorWithAlpha(element.RgbColorModelHex, element.SchemeColor);
        return new()
        {
            ColorHex = color ?? "FFFF00",
            RadiusPoints = radiusPoints,
            AlphaPercent = alpha ?? 60
        };
    }

    // A w14 effect a style's rPr declares. The SDK types them in a run's rPr but leaves them unknown
    // elements under a style's, so the typed element is built again from the markup.
    static T? W14Effect<T>(OpenXmlElement runProperties, string localName, Func<string, T> fromXml)
        where T : OpenXmlElement
    {
        foreach (var child in runProperties.ChildElements)
        {
            if (child is T typed)
            {
                return typed;
            }

            if (child.LocalName == localName &&
                child.NamespaceUri == "http://schemas.microsoft.com/office/word/2010/wordml")
            {
                return fromXml(child.OuterXml);
            }
        }

        return null;
    }

    // The colour of a w14 effect's solidFill: its srgbClr, or its schemeClr resolved against the theme.
    // Null when it has neither.
    string? ReadW14SolidFillColor(OpenXmlElement element)
    {
        foreach (var child in element.Descendants())
        {
            if (child is W14.RgbColorModelHex {Val.HasValue: true} rgb)
            {
                return rgb.Val.Value;
            }

            if (child is W14.SchemeColor scheme &&
                ResolveW14Scheme(scheme) is { } resolved)
            {
                return resolved;
            }
        }

        return null;
    }

    // A w14:schemeClr against the document theme, with its luminance and saturation transforms, which
    // are DrawingML's under the w14 namespace. menus/07's Title outline is accent4 at lumMod 25% and its
    // shadow accent4 at lumMod 90%.
    string? ResolveW14Scheme(W14.SchemeColor scheme)
    {
        if (currentThemeColors == null ||
            scheme.GetAttributes().AttributeValue("val") is not { } name)
        {
            return null;
        }

        List<ColorTransform>? operations = null;
        foreach (var child in scheme.ChildElements)
        {
            ColorTransformKind? kind = child.LocalName switch
            {
                "shade" => ColorTransformKind.Shade,
                "tint" => ColorTransformKind.Tint,
                "lumMod" => ColorTransformKind.LumMod,
                "lumOff" => ColorTransformKind.LumOff,
                "satMod" => ColorTransformKind.SatMod,
                "satOff" => ColorTransformKind.SatOff,
                _ => null
            };
            if (kind is not { } known ||
                child.GetAttributes().AttributeValue("val") is not { } raw ||
                !int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value))
            {
                continue;
            }

            operations ??= [];
            operations.Add(ColorTransform.FromOoxml(known, value));
        }

        return currentThemeColors.ResolveColor(
            name,
            new()
            {
                Operations = operations ?? []
            });
    }

    (string? Color, int? AlphaPercent) ReadW14ColorWithAlpha(
        W14.RgbColorModelHex? rgb,
        W14.SchemeColor? scheme)
    {
        if (rgb?.Val?.HasValue == true)
        {
            return (rgb.Val.Value, ReadW14Alpha(rgb));
        }

        if (scheme != null)
        {
            return (ResolveW14Scheme(scheme), ReadW14Alpha(scheme));
        }

        return (null, null);
    }

    // How opaque a colour is, 0-100. w14:alpha says how clear, in 1000ths of a percent, where DrawingML's
    // a:alpha says how opaque: Word 16 draws no shadow at 100000 (2026-12-24).
    static int? ReadW14Alpha(OpenXmlElement parent)
    {
        var alpha = parent.GetFirstChild<W14.Alpha>();
        if (alpha?.Val?.HasValue == true)
        {
            return 100 - (int) Math.Round(Math.Clamp(alpha.Val.Value, 0, 100000) / 1000.0);
        }

        return null;
    }
}
