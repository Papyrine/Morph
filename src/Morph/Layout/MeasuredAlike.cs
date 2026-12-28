/// <summary>
/// Whether two paragraphs, of two parses of a document, are measured alike: everything a measurer reads
/// of the one is the same in the other, so what was measured of the one can stand for the other
/// (<see cref="MeasureMemory"/>).
///
/// It errs one way only. Two paragraphs said to be alike that are not would be set in each other's
/// lines; two said to differ that are alike are measured twice. So whatever cannot be compared cheaply
/// and surely says they differ: a run holding a picture, shapes, a chart, a fraction or a metafile
/// (their content is not compared, only that there is none), and a paragraph rebuilt from another.
/// Where a paragraph came from in the file (<c>Source</c>) is not compared: it says where the text is
/// and nothing of how it is set, and every paragraph after one added or taken out has another.
///
/// Two tables are alike when they and their rows and cells are, and so is all they hold (<see cref="Tables"/>):
/// a table's geometry is worked out from nothing else, and what was worked out of the one stands for the
/// other. A cell holding anything but paragraphs and tables, or anything floating, says they differ.
///
/// Every property of <see cref="ParagraphElement"/>, <see cref="Run"/>, <see cref="TableElement"/>,
/// <see cref="TableRow"/> and <see cref="TableCell"/> is named in <see cref="Compared"/> or
/// <see cref="Ignored"/>, which a test holds to: a property added to one has to be put in one of them,
/// and compared below if it is in the first.
/// </summary>
static class MeasuredAlike
{
    /// <summary>The properties compared, as Type.Property. An object a run may hold is compared as being absent.</summary>
    public static IReadOnlySet<string> Compared { get; } = new HashSet<string>
    {
        "ParagraphElement.Runs",
        "ParagraphElement.Properties",
        "ParagraphElement.IsAnchorOnlyMark",
        "ParagraphElement.IsSectionBreakMark",
        "ParagraphElement.IsCollapsedCellMark",
        "ParagraphElement.RebuiltFrom",
        "ParagraphElement.PropertiesRevised",
        "ParagraphElement.MarkRevised",
        "Run.Text",
        "Run.Properties",
        "Run.InlineImageData",
        "Run.InlineImageRasterFallbackData",
        "Run.InlineImageClipSubpaths",
        "Run.IsTab",
        "Run.PositionalTab",
        "Run.Symbol",
        "Run.Ruby",
        "Run.FootnoteReferenceId",
        "Run.EndnoteReferenceId",
        "Run.HyperlinkUrl",
        "Run.InlineShapeGroup",
        "Run.InlineChart",
        "Run.InlineFraction",
        "Run.InlineMetafile",
        "Run.PageField",
        "Run.PageFieldNumberFormat",
        "Run.PageFieldBookmark",
        "TableElement.Rows",
        "TableElement.Properties",
        "TableRow.Cells",
        "TableRow.GridBefore",
        "TableRow.GridAfter",
        "TableRow.HeightPoints",
        "TableRow.IsExactHeight",
        "TableRow.IsHeader",
        "TableRow.StartsPage",
        "TableRow.CannotSplit",
        "TableRow.OverrideBorders",
        "TableRow.OverrideInsideHBorder",
        "TableRow.OverrideInsideVBorder",
        "TableRow.OverrideCellPadding",
        "TableCell.Content",
        "TableCell.Floats",
        "TableCell.FloatAnchorParagraphOrdinals",
        "TableCell.Properties"
    };

    /// <summary>
    /// The properties left out: where the text came from, what is worked out from the rest, what the
    /// exporters alone make of a form control, an equation (its runs carry the text layout draws) or a
    /// caption's row, what describes a picture, which no run compared here has, and the floats text goes
    /// round, whose lines are never kept (<see cref="ParagraphRows"/>).
    /// </summary>
    public static IReadOnlySet<string> Ignored { get; } = new HashSet<string>
    {
        "ParagraphElement.Source",
        "ParagraphElement.Parsed",
        "ParagraphElement.MarkRevision",
        "ParagraphElement.Wraps",
        "Run.Source",
        "Run.TextBoxes",
        "Run.FormControl",
        "Run.Math",
        "Run.InlineImageWidthPoints",
        "Run.InlineImageHeightPoints",
        "Run.InlineImageContentType",
        "Run.InlineImageDescription",
        "Run.InlineImageRasterFallbackContentType",
        "Run.InlineImageRotationDegrees",
        "Run.InlineImageFlipHorizontal",
        "Run.InlineImageFlipVertical",
        "Run.InlineImageCrop",
        "Run.InlineImageRecolor",
        "Run.InlineImageOpacity",
        "Run.InlineImageOutline",
        "Run.InlineImageSoftening",
        "Run.InlineImageShadow",
        "Run.InlineImageClipToEllipse",
        "Run.InlineImageClipLayers",
        "Run.InlineImageEffectExtent",
        "Run.InlineImageUncut",
        "TableRow.IsCaption"
    };

    public static bool Paragraphs(ParagraphElement before, ParagraphElement now)
    {
        if (before.RebuiltFrom != null ||
            now.RebuiltFrom != null ||
            before.IsAnchorOnlyMark != now.IsAnchorOnlyMark ||
            before.IsSectionBreakMark != now.IsSectionBreakMark ||
            before.IsCollapsedCellMark != now.IsCollapsedCellMark ||
            before.PropertiesRevised != now.PropertiesRevised ||
            before.MarkRevised != now.MarkRevised ||
            before.Runs.Count != now.Runs.Count ||
            !Properties(before.Properties, now.Properties))
        {
            return false;
        }

        for (var index = 0; index < before.Runs.Count; index++)
        {
            if (!Runs(before.Runs[index], now.Runs[index]))
            {
                return false;
            }
        }

        return true;
    }

    public static bool Tables(TableElement before, TableElement now)
    {
        if (before.NotPrinted != now.NotPrinted ||
            before.Rows.Count != now.Rows.Count ||
            !Properties(before.Properties, now.Properties))
        {
            return false;
        }

        for (var index = 0; index < before.Rows.Count; index++)
        {
            if (!Rows(before.Rows[index], now.Rows[index]))
            {
                return false;
            }
        }

        return true;
    }

    static bool Rows(TableRow before, TableRow now)
    {
        if (before.Cells.Count != now.Cells.Count ||
            before.GridBefore != now.GridBefore ||
            before.GridAfter != now.GridAfter ||
            before.HeightPoints != now.HeightPoints ||
            before.IsExactHeight != now.IsExactHeight ||
            before.IsHeader != now.IsHeader ||
            before.StartsPage != now.StartsPage ||
            before.CannotSplit != now.CannotSplit ||
            !Equals(before.OverrideBorders, now.OverrideBorders) ||
            !Equals(before.OverrideInsideHBorder, now.OverrideInsideHBorder) ||
            !Equals(before.OverrideInsideVBorder, now.OverrideInsideVBorder) ||
            !Equals(before.OverrideCellPadding, now.OverrideCellPadding))
        {
            return false;
        }

        for (var index = 0; index < before.Cells.Count; index++)
        {
            if (!Cells(before.Cells[index], now.Cells[index]))
            {
                return false;
            }
        }

        return true;
    }

    static bool Cells(TableCell before, TableCell now)
    {
        if (before.Floats.Count > 0 ||
            now.Floats.Count > 0 ||
            before.FloatAnchorParagraphOrdinals.Count > 0 ||
            now.FloatAnchorParagraphOrdinals.Count > 0 ||
            before.Content.Count != now.Content.Count ||
            !before.Properties.Equals(now.Properties))
        {
            return false;
        }

        for (var index = 0; index < before.Content.Count; index++)
        {
            var alike = (before.Content[index], now.Content[index]) switch
            {
                (ParagraphElement first, ParagraphElement second) => Paragraphs(first, second),
                (TableElement first, TableElement second) => Tables(first, second),
                _ => false
            };
            if (!alike)
            {
                return false;
            }
        }

        return true;
    }

    // A record compares its members, a list among them by which list it is: each parse makes a table's grid
    // afresh, so it is compared column by column.
    static bool Properties(TableProperties before, TableProperties now)
    {
        if (ReferenceEquals(before, now))
        {
            return true;
        }

        if (before.GridColumnWidths is { } first &&
            now.GridColumnWidths is { } second)
        {
            if (!first.SequenceEqual(second))
            {
                return false;
            }
        }
        else if (before.GridColumnWidths != null ||
                 now.GridColumnWidths != null)
        {
            return false;
        }

        var aligned = before with
        {
            GridColumnWidths = now.GridColumnWidths
        };
        return aligned.Equals(now);
    }

    // A record compares its members, and a list among them by which list it is: each parse makes a
    // paragraph's tab stops afresh, so they are compared one by one and the rest as the record has it.
    static bool Properties(ParagraphProperties before, ParagraphProperties now)
    {
        if (ReferenceEquals(before, now))
        {
            return true;
        }

        if (!before.TabStops.SequenceEqual(now.TabStops))
        {
            return false;
        }

        var aligned = before with
        {
            TabStops = now.TabStops
        };
        return aligned.Equals(now);
    }

    static bool Runs(Run before, Run now) =>
        Plain(before) &&
        Plain(now) &&
        before.Text == now.Text &&
        before.IsTab == now.IsTab &&
        before.PageField == now.PageField &&
        before.PageFieldNumberFormat == now.PageFieldNumberFormat &&
        before.PageFieldBookmark == now.PageFieldBookmark &&
        before.FootnoteReferenceId == now.FootnoteReferenceId &&
        before.EndnoteReferenceId == now.EndnoteReferenceId &&
        before.HyperlinkUrl == now.HyperlinkUrl &&
        Equals(before.PositionalTab, now.PositionalTab) &&
        Equals(before.Symbol, now.Symbol) &&
        Equals(before.Ruby, now.Ruby) &&
        before.Properties.Equals(now.Properties);

    // Text and nothing set in it.
    static bool Plain(Run run) =>
        run.InlineImageData == null &&
        run.InlineImageRasterFallbackData == null &&
        run.InlineImageClipSubpaths == null &&
        run.InlineShapeGroup == null &&
        run.InlineChart == null &&
        run.InlineFraction == null &&
        run.InlineMetafile == null;
}
