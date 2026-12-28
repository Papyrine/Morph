using A = OfficeOpenXml.Drawing;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using W14 = OfficeOpenXml.Office2010.Word;

static class OpenXmlExtensions
{
    /// <summary>
    /// Materialises the builder's content with leading and trailing whitespace removed,
    /// trimming in place so only the final string is allocated (unlike
    /// <c>builder.ToString().Trim()</c>, which also allocates the untrimmed intermediate).
    /// </summary>
    public static string TrimmedToString(this StringBuilder builder)
    {
        while (builder.Length > 0 &&
               char.IsWhiteSpace(builder[^1]))
        {
            builder.Length--;
        }

        var start = 0;
        while (start < builder.Length &&
               char.IsWhiteSpace(builder[start]))
        {
            start++;
        }

        return builder.ToString(start, builder.Length - start);
    }

    /// <summary>
    /// The part a relationship id names, or null when the host has no such relationship. A package whose
    /// relationships part is missing or stale names ids that resolve to nothing, and
    /// <see cref="OpenXmlPartContainer.GetPartById"/> throws for each; Word opens such a file with the
    /// pictures, charts and chunks left out, and so does Morph.
    /// </summary>
    public static OpenXmlPart? PartOrNull(this OpenXmlPartContainer host, string? id)
    {
        if (string.IsNullOrEmpty(id) ||
            !host.TryGetPartById(id, out var part))
        {
            return null;
        }

        return part;
    }

    /// <summary>
    /// What a drawing or a run holds, in document order, less what stands in the text of its shapes
    /// (<c>w:txbxContent</c>): a picture there is of that text, which is read with the shape.
    /// </summary>
    public static IEnumerable<OpenXmlElement> OutsideText(this OpenXmlElement root)
    {
        var element = root.FirstChild;
        while (element != null)
        {
            yield return element;

            var next = element is TextBoxContent ? null : element.FirstChild;
            while (next == null)
            {
                next = element.NextSibling();
                if (next != null)
                {
                    break;
                }

                element = element.Parent;
                if (element == null || ReferenceEquals(element, root))
                {
                    yield break;
                }
            }

            element = next;
        }
    }

    /// <summary>
    /// The children of a body, a cell, a row or a table (or of a header, a note or a text box), in document
    /// order, each element that only wraps others giving way to what it wraps (<see cref="Unwrapped"/>).
    /// </summary>
    public static IEnumerable<OpenXmlElement> UnwrappedChildren(this OpenXmlElement container) =>
        container.ChildElements.SelectMany(_ => _.Unwrapped());

    /// <summary>
    /// The blocks, rows or cells an element stands for: itself, or what it holds when it only wraps them, as
    /// a content control does, custom XML markup (<c>w:customXml</c>) and an <c>mc:AlternateContent</c>.
    /// Word nests them (a form wraps a template's control in one of its own, a repeating section wraps each
    /// of its rows in a control in the section's) and what is in them prints like any other content, so they
    /// are unwrapped all the way in: whatever reads only its own kind of child would drop the rest.
    /// </summary>
    public static IEnumerable<OpenXmlElement> Unwrapped(this OpenXmlElement element)
    {
        var content = element switch
        {
            SdtBlock control => control.SdtContentBlock,
            SdtRow control => control.SdtContentRow,
            SdtCell control => control.SdtContentCell,
            CustomXmlBlock or CustomXmlRow or CustomXmlCell => element,
            AlternateContent alternate => alternate.SelectedBranch(),
            _ => null
        };

        if (content == null)
        {
            return [element];
        }

        return content.UnwrappedChildren();
    }

    /// <summary>
    /// Whether an element stands among a story's blocks: a paragraph, a table, or what wraps them.
    /// </summary>
    public static bool IsBlock(this OpenXmlElement element) =>
        element is Paragraph or Table or SdtBlock or CustomXmlBlock or AlternateContent;

    /// <summary>
    /// The branch of an <c>mc:AlternateContent</c> to read: the first <c>mc:Choice</c> whose
    /// <c>Requires</c> namespaces are all recognised, else the <c>mc:Fallback</c>, if there is one.
    /// </summary>
    public static OpenXmlElement? SelectedBranch(this OpenXmlElement alternate)
    {
        OpenXmlElement? fallback = null;
        foreach (var branch in alternate.ChildElements)
        {
            if (branch.LocalName == "Choice" &&
                IsChoiceUnderstood(branch))
            {
                return branch;
            }

            if (branch.LocalName == "Fallback")
            {
                fallback ??= branch;
            }
        }

        return fallback;
    }

    /// <summary>
    /// Returns true when an OnOff-style element is present and not explicitly set to false.
    /// OOXML semantics: a bare element (no w:val) is "on", w:val="false"/"0" is "off".
    /// </summary>
    public static bool IsOn(this OnOffType? element) =>
        element != null &&
        element.Val?.Value != false;

    /// <summary>
    /// The same of an element whose w:val is an ST_OnOffOnly (w:cantSplit, w:tblHeader, w:noWrap,
    /// w:hideMark): off is "off" — or the "0" and "false" writers put there though the schema allows only
    /// on and off. The SDK's typed value throws on those rather than parsing them.
    /// </summary>
    public static bool IsOn(this OnOffOnlyType? element) =>
        element != null &&
        element.Val?.InnerText?.ToLowerInvariant() is not ("off" or "0" or "false");

    /// <summary>
    /// Whether a checkbox content control is checked. w14:checked/@w14:val is ST_OnOff; read as written,
    /// since a malformed value is unchecked rather than a parse failure, as reading it through the enum
    /// would make it.
    /// </summary>
    public static bool IsChecked(this W14.SdtContentCheckBox checkBox) =>
        checkBox.Checked?.Val?.InnerText is "1" or "true";

    /// <summary>
    /// The border of the side a line starts at, among a table's or a cell's: <c>w:left</c>, or
    /// <c>w:start</c>, the name a Strict file gives it. LibreOffice writes a table's by that name in a
    /// Transitional one as well. (A paragraph's and a page's keep <c>w:left</c> in both.)
    /// </summary>
    public static BorderType? LeftSide(this OpenXmlElement borders) =>
        borders.GetFirstChild<LeftBorder>() ?? (BorderType?) borders.GetFirstChild<StartBorder>();

    /// <summary>
    /// The border of the side a line ends at: <c>w:right</c>, or <c>w:end</c> (<see cref="LeftSide"/>).
    /// </summary>
    public static BorderType? RightSide(this OpenXmlElement borders) =>
        borders.GetFirstChild<RightBorder>() ?? (BorderType?) borders.GetFirstChild<EndBorder>();

    /// <summary>
    /// A <c>w:ind</c>'s indent of the side a line starts at, in points: <c>w:left</c>, or <c>w:start</c>, the
    /// name a Strict file gives it. Null when it states neither.
    /// </summary>
    public static double? LeftPoints(this Indentation indentation) =>
        indentation.Left.TwipsToPoints() ?? indentation.Start.TwipsToPoints();

    /// <summary>
    /// A <c>w:ind</c>'s indent of the side a line ends at: <c>w:right</c>, or <c>w:end</c>
    /// (<see cref="LeftPoints"/>).
    /// </summary>
    public static double? RightPoints(this Indentation indentation) =>
        indentation.Right.TwipsToPoints() ?? indentation.End.TwipsToPoints();

    /// <summary>
    /// Extracts dimensions from a Drawing element (works with both Inline and Anchor).
    /// </summary>
    public static (double widthPoints, double heightPoints)? GetDimensions(this Drawing drawing)
    {
        var inline = drawing.GetFirstChild<DW.Inline>();
        var anchor = drawing.GetFirstChild<DW.Anchor>();
        var extent = inline?.Extent ?? anchor?.Extent;

        if (extent == null)
        {
            return null;
        }

        long widthEmu = extent.Cx ?? 0;
        long heightEmu = extent.Cy ?? 0;

        if (widthEmu == 0 || heightEmu == 0)
        {
            return null;
        }

        return (widthEmu.EmuToPoints(), heightEmu.EmuToPoints());
    }

    public static (double widthPoints, double heightPoints)? GetDimensions(this DW.Extent? extent)
    {
        if (extent == null)
        {
            return null;
        }

        long widthEmu = extent.Cx ?? 0;
        long heightEmu = extent.Cy ?? 0;

        if (widthEmu == 0 || heightEmu == 0)
        {
            return null;
        }

        return (widthEmu.EmuToPoints(), heightEmu.EmuToPoints());
    }

    /// <summary>
    /// Parses positioning information from an Anchor element, adding <paramref name="offsetX"/> and
    /// <paramref name="offsetY"/> (points). Without <paramref name="page"/> there is no <c>wp:align</c>
    /// fold, and an alignment-positioned anchor keeps the reference-origin position.
    /// </summary>
    /// <remarks>
    /// With <paramref name="alignsAsSeen"/> a drawing turned nearer a quarter round than upright is aligned by the
    /// box it is seen in, as wide as it is tall, and otherwise by its box unturned. Word-probed 2026-12-28 with a
    /// picture, a shape, a text box and a group of 200 by 100pt aligned to the page's right and foot: turned 90
    /// degrees each ended at the page's edges in modes 14 and 15 and 50pt short of its right in mode 12, and
    /// turned 30 each stood by its box unturned.
    /// </remarks>
    public static AnchorPositioning ParsePositioning(this DW.Anchor anchor, double offsetX = 0, double offsetY = 0, PageSettings? page = null, bool alignsAsSeen = false)
    {
        var hPosPoints = offsetX;
        var hAnchor = HorizontalAnchor.Column;
        double? hPctOffset = null;
        double? alignedAcross = null;
        double? alignedDown = null;

        var posH = FindPositionElement(anchor, "positionH");
        if (posH != null)
        {
            hAnchor = ReadHorizontalAnchor(posH);
            var (emuOffset, pctOffset) = ReadPositionOffset(posH, "pctPosHOffset");
            if (emuOffset.HasValue)
            {
                hPosPoints += emuOffset.Value.EmuToPoints();
            }

            hPctOffset = pctOffset;

            // <wp:align> is the schema's alternative to posOffset: the object aligns within
            // its relativeFrom reference box. The offset needs the object's extent and the
            // section's page metrics, so it folds into the position here at parse — group
            // children then inherit the group's delta through the ordinary transform math
            // (inline_group_crop's 568pt board centres on a 468pt margin area, left edge
            // 50pt LEFT of the margin; unfolded it sat AT the margin, ~100px right of Word).
            if (emuOffset == null &&
                pctOffset == null && page != null &&
                ReadAlignValue(posH) is { } alignH &&
                anchor.Extent.GetDimensions() is { } sizeH &&
                !IsCellOrTextBoxAnchored(anchor))
            {
                var refWidth = posH.AttributeValue("relativeFrom") switch
                {
                    "page" => page.WidthPoints,
                    "margin" => page.WidthPoints - page.MarginLeft - page.MarginRight,
                    // The layout places a column-anchored offset from the left of its anchor's
                    // column, so the alignment is within one column's width (equal columns; with
                    // one column that is the margin box). Which column is the layout's to know, and
                    // the columns are the first section's, like the rest of this page.
                    "column" or null => page.ColumnWidth,
                    // leftMargin/rightMargin/inside/outside reference the margin STRIPS,
                    // and character the anchor run — no parse-time box for those.
                    _ => (double?) null
                };
                if (refWidth is { } rw)
                {
                    alignedAcross = alignH switch
                    {
                        "center" => 0.5,
                        // inside/outside are page-parity dependent; odd pages (the common
                        // single-sided render) put inside at left, outside at right.
                        "right" or "outside" => 1,
                        _ => 0
                    };
                    hPosPoints += (rw - sizeH.widthPoints) * alignedAcross.Value;
                }
            }
        }

        var vPosPoints = offsetY;
        var vAnchor = VerticalAnchor.Paragraph;
        double? vPctOffset = null;
        MarginStrip? verticalStrip = null;

        var posV = FindPositionElement(anchor, "positionV");
        if (posV != null)
        {
            vAnchor = ReadVerticalAnchor(posV);
            var (emuOffset, pctOffset) = ReadPositionOffset(posV, "pctPosVOffset");
            if (emuOffset.HasValue)
            {
                vPosPoints += emuOffset.Value.EmuToPoints();
            }

            vPctOffset = pctOffset;

            // The top or bottom margin strip runs to where the body or the footer starts, which only the
            // page's bands settle (MarginStrip), so its alignment is carried rather than folded here.
            if (pctOffset == null &&
                posV.AttributeValue("relativeFrom") is "topMargin" or "bottomMargin" &&
                !IsCellOrTextBoxAnchored(anchor))
            {
                var alignment = emuOffset == null
                    ? ReadAlignValue(posV) switch
                    {
                        "center" => StripAlignment.Center,
                        "bottom" or "outside" => StripAlignment.Bottom,
                        _ => StripAlignment.Top
                    }
                    : StripAlignment.Top;
                if (emuOffset == null)
                {
                    alignedDown = alignment switch
                    {
                        StripAlignment.Center => 0.5,
                        StripAlignment.Bottom => 1,
                        _ => 0
                    };
                }

                verticalStrip = new(
                    posV.AttributeValue("relativeFrom") == "bottomMargin",
                    alignment,
                    anchor.Extent.GetDimensions()?.heightPoints ?? 0);
            }

            // Vertical wp:align folds only against page/margin boxes — paragraph- and
            // line-relative alignment needs the flow position, which parse time doesn't have.
            if (emuOffset == null &&
                pctOffset == null && page != null &&
                ReadAlignValue(posV) is { } alignV &&
                anchor.Extent.GetDimensions() is { } sizeV &&
                !IsCellOrTextBoxAnchored(anchor))
            {
                var refHeight = posV.AttributeValue("relativeFrom") switch
                {
                    "page" => page.HeightPoints,
                    "margin" => page.HeightPoints - page.MarginTop - page.MarginBottom,
                    _ => (double?) null
                };
                if (refHeight is { } rh)
                {
                    alignedDown = alignV switch
                    {
                        "center" => 0.5,
                        "bottom" or "outside" => 1,
                        _ => 0
                    };
                    vPosPoints += (rh - sizeV.heightPoints) * alignedDown.Value;
                }
            }
        }

        // What is placed is the box unturned, about the same middle as the one seen
        if (alignsAsSeen &&
            anchor.Transform()?.AttributeValue("rot") is { } turn &&
            long.TryParse(turn, out var turned) &&
            WrapArea.IsQuarterTurned(turned / 60000d) &&
            anchor.Extent.GetDimensions() is var (width, height))
        {
            hPosPoints += (width - height) * (alignedAcross - 0.5) ?? 0;
            if (verticalStrip is { } strip &&
                alignedDown != null)
            {
                verticalStrip = strip with {AnchorHeightPoints = width};
                vPosPoints += (width - height) / 2;
            }
            else
            {
                vPosPoints += (height - width) * (alignedDown - 0.5) ?? 0;
            }
        }

        // wp14:sizeRelH / wp14:sizeRelV percentage sizing (Word 2010+).
        double? widthPct = null;
        var widthRel = SizeRelativeFrom.Margin;
        double? heightPct = null;
        var heightRel = SizeRelativeFrom.Margin;
        foreach (var child in anchor.ChildElements)
        {
            if (child.LocalName == "sizeRelH")
            {
                widthRel = ParseSizeRelativeFrom(child);
                widthPct = ParsePercentChild(child, "pctWidth");
            }
            else if (child.LocalName == "sizeRelV")
            {
                heightRel = ParseSizeRelativeFrom(child);
                heightPct = ParsePercentChild(child, "pctHeight");
            }
        }

        return new()
        {
            RelativeHeight = anchor.RelativeHeight?.Value ?? 0,
            LayoutInCell = anchor.LayoutInCell?.Value ?? true,
            HorizontalPositionPoints = hPosPoints,
            VerticalPositionPoints = vPosPoints,
            HorizontalAnchor = hAnchor,
            VerticalAnchor = vAnchor,
            BehindText = anchor.BehindDoc?.Value == true,
            WidthPercent = widthPct,
            WidthRelativeFrom = widthRel,
            HeightPercent = heightPct,
            HeightRelativeFrom = heightRel,
            HorizontalPositionPercent = hPctOffset,
            VerticalPositionPercent = vPctOffset,
            VerticalStrip = verticalStrip,
            AlignedAcross = alignedAcross,
            AlignedDown = alignedDown
        };
    }

    /// <summary>
    /// The <c>a:xfrm</c> of what an anchored drawing holds, the picture, the shape or the whole group.
    /// </summary>
    public static OpenXmlElement? Transform(this DW.Anchor anchor) =>
        anchor.GetFirstChild<A.Graphic>()?.GraphicData?.FirstChild?
            .Elements().FirstOrDefault(_ => _.LocalName is "spPr" or "grpSpPr")?
            .Elements().FirstOrDefault(_ => _.LocalName == "xfrm");

    /// <summary>
    /// Finds the <c>wp:positionH</c> or <c>wp:positionV</c> child of an anchor, descending into
    /// <c>mc:AlternateContent</c> when present. Prefers the <c>mc:Choice</c> branch when its
    /// <c>Requires</c> namespace is recognised (currently <c>wp14</c>) so that
    /// <c>wp14:pctPosHOffset</c> / <c>wp14:pctPosVOffset</c> values are picked up; otherwise
    /// falls back to <c>mc:Fallback</c>.
    /// </summary>
    static OpenXmlElement? FindPositionElement(DW.Anchor anchor, string localName)
    {
        foreach (var child in anchor.ChildElements)
        {
            if (child.LocalName == localName)
            {
                return child;
            }
        }

        foreach (var child in anchor.ChildElements)
        {
            if (child.LocalName != "AlternateContent")
            {
                continue;
            }

            foreach (var inner in child.SelectedBranch()?.ChildElements ?? [])
            {
                if (inner.LocalName == localName)
                {
                    return inner;
                }
            }
        }

        return null;
    }

    static bool IsChoiceUnderstood(OpenXmlElement choice)
    {
        var requires = choice.AttributeValue("Requires");
        if (requires == null)
        {
            return true;
        }

        // Recognised extension namespaces — wp14 brings pctPosH/VOffset, w14/w15 add
        // typography features Morph already consumes elsewhere in the tree.
        foreach (var token in requires.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (token is not ("wp14" or "w14" or "w15" or "wps" or "wpg"))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>Reads a <c>wp:align</c> child's value (center/right/bottom/…), or null.</summary>
    static string? ReadAlignValue(OpenXmlElement positionElement)
    {
        foreach (var child in positionElement.ChildElements)
        {
            if (child.LocalName == "align")
            {
                var value = child.InnerText;
                if (value.Length > 0)
                {
                    return value;
                }

                return null;
            }
        }

        return null;
    }

    /// <summary>
    /// True when the anchor lives inside a table cell or a text box. Cell floats re-base
    /// against the CELL box at render (their position points are cell-relative there), and a
    /// txbx-nested anchor positions against its box — the page-box alignment fold applies to
    /// neither.
    /// </summary>
    static bool IsCellOrTextBoxAnchored(DW.Anchor anchor)
    {
        foreach (var ancestor in anchor.Ancestors())
        {
            if (ancestor is OfficeOpenXml.Wordprocessing.TableCell
                or TextBoxContent)
            {
                return true;
            }
        }

        return false;
    }

    static HorizontalAnchor ReadHorizontalAnchor(OpenXmlElement positionH) =>
        positionH.AttributeValue("relativeFrom") switch
        {
            "page" => HorizontalAnchor.Page,
            "margin" or "leftMargin" or "rightMargin" or "insideMargin" or "outsideMargin" => HorizontalAnchor.Margin,
            "character" => HorizontalAnchor.Character,
            _ => HorizontalAnchor.Column
        };

    static VerticalAnchor ReadVerticalAnchor(OpenXmlElement positionV) =>
        positionV.AttributeValue("relativeFrom") switch
        {
            "page" => VerticalAnchor.Page,
            "margin" or "topMargin" or "bottomMargin" or "insideMargin" or "outsideMargin" => VerticalAnchor.Margin,
            "line" => VerticalAnchor.Line,
            _ => VerticalAnchor.Paragraph
        };

    /// <summary>
    /// Reads either a <c>wp:posOffset</c> (EMU) or a <c>wp14:pctPosHOffset</c> /
    /// <c>wp14:pctPosVOffset</c> (×1000 percent) from a <c>wp:positionH</c> / <c>wp:positionV</c>.
    /// The two are mutually exclusive in the schema; the percent overrides if both somehow appear.
    /// </summary>
    static (long? emuOffset, double? pctOffset) ReadPositionOffset(OpenXmlElement positionElement, string pctLocalName)
    {
        long? emuOffset = null;
        double? pctOffset = null;
        foreach (var child in positionElement.ChildElements)
        {
            if (child.LocalName == "posOffset")
            {
                if (long.TryParse(child.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var emu))
                {
                    emuOffset = emu;
                }
            }
            else if (child.LocalName == pctLocalName)
            {
                if (long.TryParse(child.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var thousandths))
                {
                    // Stored ×1000 of percent: 50000 = 50% = 0.5. Word emits 0 as a placeholder
                    // alongside an explicit posOffset — treat zero as "no percentage in effect".
                    if (thousandths != 0)
                    {
                        pctOffset = thousandths / 100_000.0;
                    }
                }
            }
        }

        return (emuOffset, pctOffset);
    }

    /// <summary>
    /// Folds <c>wp14:sizeRelH</c> / <c>wp14:sizeRelV</c> into the <c>wp:extent</c> of every anchor
    /// under <paramref name="root"/>. Word sizes such an object from the page it lands on; the extent
    /// beside it is only what that came to on the page the file was last saved for. Believing the
    /// extent leaves a letter-size sidebar declared 100% of the page's height 50pt short of an A4
    /// page's foot (cover-letters/09, resumes/04), and menus/09's 93%-wide chalkboard 9pt narrow.
    /// The percentage sizes the object together with its <c>wp:effectExtent</c>, so the extent is
    /// what is left once that is taken off: menus/08's full-page picture, with a 1.5pt effect on its
    /// right, is drawn 790.5pt wide on a 792pt page, as are the card edges of cards/06 and the panels
    /// of brochures/08. Every reader of an anchor's size goes through its extent, and a group's children scale by it,
    /// so the fold is made once, on the element, before it is parsed. Given
    /// <paramref name="restore"/>, how to put each extent back is added to it.
    /// </summary>
    public static void FoldRelativeSizes(this OpenXmlElement root, PageSettings page, List<Action>? restore = null)
    {
        foreach (var anchor in root.Descendants<DW.Anchor>())
        {
            var extent = anchor.Extent;
            if (extent == null)
            {
                continue;
            }

            var effect = anchor.EffectExtent;
            foreach (var child in anchor.ChildElements)
            {
                if (child.LocalName == "sizeRelH" &&
                    ParsePercentChild(child, "pctWidth") is { } widthFraction &&
                    RelativeSizeReference(child, page, horizontal: true) is { } widthReference)
                {
                    var width = extent.Cx;
                    restore?.Add(() => extent.Cx = width);
                    var effectWidth = (effect?.LeftEdge?.Value ?? 0) + (effect?.RightEdge?.Value ?? 0);
                    extent.Cx = Math.Max(0, (long) Math.Round(widthFraction * widthReference * OoxmlUnits.EmusPerPoint) - effectWidth);
                }
                else if (child.LocalName == "sizeRelV" &&
                         ParsePercentChild(child, "pctHeight") is { } heightFraction &&
                         RelativeSizeReference(child, page, horizontal: false) is { } heightReference)
                {
                    var height = extent.Cy;
                    restore?.Add(() => extent.Cy = height);
                    var effectHeight = (effect?.TopEdge?.Value ?? 0) + (effect?.BottomEdge?.Value ?? 0);
                    extent.Cy = Math.Max(0, (long) Math.Round(heightFraction * heightReference * OoxmlUnits.EmusPerPoint) - effectHeight);
                }
            }
        }
    }

    // The length a relative size is a fraction of, in points. Word-probed (_probe_pctsize2, a Letter
    // page with margins left 90, right 54, top 108, bottom 72, every rectangle declared 72x36pt):
    // 50% of the page came to 306pt wide, 50% of the margin to 234pt (the text area), the left and
    // right margins to 90 and 54, 10% of the margin to 61.2pt tall, half the top and bottom margins
    // to 54 and 36. On that first page the inside margin measured as the RIGHT one and the outside
    // as the left, and vertically both measured as the top margin.
    static double? RelativeSizeReference(OpenXmlElement sizeRel, PageSettings page, bool horizontal) =>
        (sizeRel.AttributeValue("relativeFrom"), horizontal) switch
        {
            ("page", true) => page.WidthPoints,
            ("page", false) => page.HeightPoints,
            ("margin", true) => page.WidthPoints - page.MarginLeft - page.MarginRight,
            ("margin", false) => page.HeightPoints - Math.Abs(page.MarginTop) - Math.Abs(page.MarginBottom),
            ("leftMargin" or "outsideMargin", true) => page.MarginLeft,
            ("rightMargin" or "insideMargin", true) => page.MarginRight,
            ("topMargin" or "insideMargin" or "outsideMargin", false) => Math.Abs(page.MarginTop),
            ("bottomMargin", false) => Math.Abs(page.MarginBottom),
            _ => null
        };

    static SizeRelativeFrom ParseSizeRelativeFrom(OpenXmlElement sizeRel)
    {
        if (sizeRel.AttributeValue("relativeFrom") == "page")
        {
            return SizeRelativeFrom.Page;
        }

        return SizeRelativeFrom.Margin;
    }

    /// <summary>
    /// Returns the value of the attribute matching <paramref name="localName"/>, or null if absent.
    /// </summary>
    public static string? AttributeValue(this OpenXmlElement element, string localName)
    {
        foreach (var attribute in element.GetAttributes())
        {
            if (attribute.LocalName == localName)
            {
                return attribute.Value;
            }
        }

        return null;
    }

    /// <summary>
    /// Returns the value of the attribute matching <paramref name="localName"/> within an
    /// already-materialised attribute list (used when several lookups share the same list).
    /// </summary>
    public static string? AttributeValue(this IList<OpenXmlAttribute> attributes, string localName)
    {
        foreach (var attribute in attributes)
        {
            if (attribute.LocalName == localName)
            {
                return attribute.Value;
            }
        }

        return null;
    }

    static double? ParsePercentChild(OpenXmlElement parent, string localName)
    {
        var pct = parent.ChildElements.FirstOrDefault(_ => _.LocalName == localName);
        if (pct?.InnerText is not { } text || string.IsNullOrEmpty(text))
        {
            return null;
        }

        // Stored ×1000 of percent: 50000 = 50% = 0.5. Zero placeholder means "no
        // percentage sizing" — Word writes <pctWidth>0</pctWidth> even when not used.
        if (!long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var thousandths) || thousandths <= 0)
        {
            return null;
        }

        return thousandths / 100_000.0;
    }
}
