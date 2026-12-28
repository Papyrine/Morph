/// <summary>
/// The size of a text box that takes it from its text, and where that leaves it. A box that fits its text
/// (<c>a:spAutoFit</c>) is as deep as its text and what it keeps clear of it, and one whose text does not wrap
/// (<c>wps:bodyPr/@wrap="none"</c>) as wide as its longest line, whatever size the file gives them: what is saved
/// is what Word made of the text the last time it saw it, and any other writer's guess.
/// </summary>
/// <remarks>
/// <para>Word-probed (Word 16's XPS, 2026-12-24; two lines of 10pt Arial, 11.5pt each, in boxes 200pt wide
/// declared 14pt and 100pt high). The box was 30.2pt high from either: the lines with the space before the first
/// and after the last, the insets, and the whole of the line it states (42.2pt with one of 12pt), over an empty
/// paragraph too (18.7pt). A geometry's own room for text counts as it is at the declared size, once: an
/// ellipse declared 200 by 100pt came to 59.5pt. A box that does not wrap was as wide as its longest line, a
/// centred or indented one standing in that width.</para>
///
/// <para>Text up or down the box turns the two about: fitted, it is the box's width that follows its lines
/// (38pt), and unwrapped its height.</para>
///
/// <para>Placed by an offset, the box keeps its top left corner, wherever its text is anchored in it; aligned
/// to the page, its margins or a margin's strip, it is aligned at the size its text gives it: from 100pt to the
/// margin's foot, 689.8-720pt, and to its middle, 380.9-411.1pt. A box turned nearer a quarter round than upright
/// goes by the box as it is seen (<see cref="FloatingTextBoxElement.IsQuarterTurned"/>), fitted or not: 200 by
/// 100pt a quarter round stood at 520-720pt on the margin's foot, and fitted at 290.9-321.1pt across. One in a
/// group keeps the corner it has in the group, unturned, and moves nothing beside it but the whole of the group
/// (<see cref="Place"/>).</para>
///
/// <para>In a line of text the line keeps room for the box it comes to (<see cref="Room"/>).</para>
/// </remarks>
static class TextBoxSize
{
    /// <summary>
    /// The box at the size and in the place it is drawn, the same one for one that keeps its own. A box is
    /// measured once however often it is laid out: a band's on every page, one in another for each of the two.
    /// </summary>
    public static FloatingTextBoxElement Of(FloatingTextBoxElement textBox, CanonicalParagraphMeasurer measurer)
    {
        if (textBox is {FitsText: false, NoWrap: false})
        {
            return textBox;
        }

        return measurer.SizedTextBoxes.GetValue(textBox, _ => Sized(_, measurer));
    }

    static FloatingTextBoxElement Sized(FloatingTextBoxElement textBox, CanonicalParagraphMeasurer measurer)
    {
        // The box's two sides: the one along its lines, and the one they are counted down.
        var insets = textBox.Insets;
        var across = textBox.Direction == TextBoxDirection.Horizontal;
        var (along, down) = across
            ? (textBox.WidthPoints, textBox.HeightPoints)
            : (textBox.HeightPoints, textBox.WidthPoints);
        var (alongInsets, downInsets) = across
            ? (insets.Left + insets.Right, insets.Top + insets.Bottom)
            : (insets.Top + insets.Bottom, insets.Left + insets.Right);
        if (textBox.NoWrap &&
            textBox.Content.All(_ => _ is ParagraphElement))
        {
            along = LongestLine(textBox.Content.Cast<ParagraphElement>(), measurer) + alongInsets;
        }

        if (textBox.FitsText)
        {
            down = downInsets + TableHeightCalculator.MeasureCellHeight(
                new()
                {
                    Content = textBox.Content
                },
                (float) Math.Max(0, along - alongInsets),
                new(),
                measurer);
        }

        var (width, height) = across ? (along, down) : (down, along);
        var sized = Placed(textBox, width, height).Settled();
        return textBox.Geometry is { } geometry
            ? sized.Outlined(
                insets - geometry.Insets(textBox.WidthPoints, textBox.HeightPoints) + geometry.Insets(width, height),
                geometry.Outline(width, height),
                geometry.Layers(width, height))
            : sized;
    }

    /// <summary>
    /// The room a drawing in a line of text takes there, from the top left of the box the file gives it, where a
    /// text box of its own is sized to its text. Word-probed as above (2026-12-24): a box alone made its line as
    /// tall as it came to, 30.2pt declared 14 or 100, and one that does not wrap let the text after it start where
    /// its longest line ended. A group took the box about its members, each as it stood once sized: one 60pt tall
    /// whose only member came to 30.2pt took that, and one whose member grew past it 99.2pt; a member that does
    /// not wrap changed nothing.
    /// </summary>
    public static (float Left, float Top, float Width, float Height) Room(InlineShapeGroup drawing, CanonicalParagraphMeasurer measurer)
    {
        var (width, height) = drawing.Box;
        if (!drawing.TextBoxes.Any(_ => _.FitsText || (drawing.IsLone && _.NoWrap)))
        {
            return (0, 0, (float) width, (float) height);
        }

        var stated = drawing.Extent;
        var frames = new List<(double Left, double Top, double Width, double Height)>();
        foreach (var member in drawing.Members)
        {
            if (member.Element is FloatingShapeElement shape)
            {
                frames.Add((shape.HorizontalPositionPoints, shape.VerticalPositionPoints, shape.WidthPoints, shape.HeightPoints));
            }

            if (member.Element is FloatingImageElement picture)
            {
                frames.Add((picture.HorizontalPositionPoints, picture.VerticalPositionPoints, picture.WidthPoints, picture.HeightPoints));
            }

            if (member.Element is not FloatingTextBoxElement textBox)
            {
                continue;
            }

            if (drawing.IsLone)
            {
                stated = Seen(textBox);
            }

            frames.Add(Seen(Of(textBox, measurer)));
        }

        var scaleX = width / drawing.ChildExtentX;
        var scaleY = height / drawing.ChildExtentY;
        frames.AddRange(drawing.Shapes.Select(_ => (_.X * scaleX, _.Y * scaleY, _.Width * scaleX, _.Height * scaleY)));
        var left = frames.Min(_ => _.Left);
        var top = frames.Min(_ => _.Top);
        return (
            (float) (left - stated.Left),
            (float) (top - stated.Top),
            (float) (width + frames.Max(_ => _.Left + _.Width) - left - stated.Width),
            (float) (height + frames.Max(_ => _.Top + _.Height) - top - stated.Height));

        static (double Left, double Top, double Width, double Height) Seen(FloatingTextBoxElement textBox)
        {
            var frame = textBox.Frame;
            return (textBox.HorizontalPositionPoints + frame.Left, textBox.VerticalPositionPoints + frame.Top, frame.Width, frame.Height);
        }
    }

    /// <summary>
    /// Where a floating group stands whose text boxes take their size from their text, and by how much that moves
    /// its members, whose places are those the file gives them.
    /// </summary>
    /// <remarks>
    /// Word-probed (Word 16, 2026-12-28; a group of 300 by 200pt with a rectangle of 60 by 40pt at 40, 30, another
    /// at 60, 120, and a text box of 150 by 40pt at 120, 50). With the box at a size of its own the group stood by
    /// the 300 by 200pt it states. With one that fits its text, of one line or six, or that does not wrap, its box
    /// was the one about its members at the sizes they came to, a member outside what the group states with them:
    /// that box's corner was at the group's offset, 40pt left of and 30pt above where the file has each, that box
    /// was aligned to the page's right and foot, and text went round that box. Turned 30 and 90 degrees, it is the
    /// box in the group's own axes, turned about its own middle, and turned a quarter it is aligned as it is seen
    /// (<see cref="OpenXmlExtensions.ParsePositioning"/>).
    /// </remarks>
    public static GroupPlace Place(FloatingGroup group, CanonicalParagraphMeasurer measurer) =>
        measurer.GroupPlaces.GetValue(group, _ => PlaceGroup(_, measurer));

    static GroupPlace PlaceGroup(FloatingGroup group, CanonicalParagraphMeasurer measurer)
    {
        var (sine, cosine) = Math.SinCos(group.RotationDegrees * Math.PI / 180);
        var (left, top) = (double.MaxValue, double.MaxValue);
        var (right, bottom) = (double.MinValue, double.MinValue);
        foreach (var (x, y, width, height, degrees) in group.Frames)
        {
            Include(x, y, width, height, degrees);
        }

        foreach (var declared in group.TextBoxes)
        {
            var textBox = Of(declared, measurer);
            Include(textBox.HorizontalPositionPoints - group.Corner.X, textBox.VerticalPositionPoints - group.Corner.Y, textBox.WidthPoints, textBox.HeightPoints, textBox.RotationDegrees);
        }

        return Stand((left + right) / 2, (top + bottom) / 2, right - left, bottom - top);

        // The box of this size whose middle the file has so far across and down from the group's, in the group's
        // axes: its middle is put where the offset or the alignment has it.
        GroupPlace Stand(double across, double down, double width, double height)
        {
            var isQuarterTurned = !group.BoxStaysUnturned && WrapArea.IsQuarterTurned(group.RotationDegrees);
            var middleX = group.AlignedAcross is { } partLeft
                ? Aligned(group.WidthPoints, group.HeightPoints, isQuarterTurned ? height : width, partLeft)
                : width / 2;
            var middleY = group.AlignedDown is { } partAbove
                ? Aligned(group.HeightPoints, group.WidthPoints, isQuarterTurned ? width : height, partAbove)
                : height / 2;
            return new(
                (middleX - width / 2, middleY - height / 2, width, height),
                (float) (middleX - group.WidthPoints / 2 - across * cosine + down * sine),
                (float) (middleY - group.HeightPoints / 2 - across * sine - down * cosine));

            // From where the stated box starts, which was put where the one it is seen in is aligned
            double Aligned(double stated, double other, double seen, double part)
            {
                var statedSeen = isQuarterTurned ? other : stated;
                return (stated - statedSeen) / 2 + (statedSeen - seen) * part + seen / 2;
            }
        }

        // A member's box in the group's own axes, from the group's middle
        void Include(double x, double y, double width, double height, double degrees)
        {
            var fromMiddleX = x + width / 2 - group.WidthPoints / 2;
            var fromMiddleY = y + height / 2 - group.HeightPoints / 2;
            var middleX = fromMiddleX * cosine + fromMiddleY * sine;
            var middleY = fromMiddleY * cosine - fromMiddleX * sine;
            if (WrapArea.IsQuarterTurned(degrees - group.RotationDegrees))
            {
                (width, height) = (height, width);
            }

            left = Math.Min(left, middleX - width / 2);
            right = Math.Max(right, middleX + width / 2);
            top = Math.Min(top, middleY - height / 2);
            bottom = Math.Max(bottom, middleY + height / 2);
        }
    }

    static FloatingTextBoxElement Placed(FloatingTextBoxElement textBox, double width, double height)
    {
        // The side of the box that is kept or aligned, and back from there to the box's own.
        var turned = textBox is {IsQuarterTurned: true, InGroup: false};
        var (frameWidth, frameHeight) = turned ? (height, width) : (width, height);
        var left = Side(textBox.AlignedAcross, textBox.WidthPoints, textBox.HeightPoints, frameWidth);
        var top = Side(textBox.VerticalStrip == null ? textBox.AlignedDown : null, textBox.HeightPoints, textBox.WidthPoints, frameHeight);

        // A strip aligns the drawing by its height, a group's by the group's.
        var strip = textBox is {VerticalStrip: { } margin, InGroup: false}
            ? margin with {AnchorHeightPoints = frameHeight}
            : textBox.VerticalStrip;
        return textBox.Sized(
            (
                textBox.HorizontalPositionPoints + left - (width - frameWidth) / 2,
                textBox.VerticalPositionPoints + top - (height - frameHeight) / 2,
                width,
                height
            ),
            strip);

        // Where the box as it is seen starts, from where the declared one was placed unturned: where that one is
        // seen, and aligned, further by its part of what is left of that.
        double Side(double? aligned, double declared, double other, double seen)
        {
            var declaredSeen = turned ? other : declared;
            return (declared - declaredSeen) / 2 + (declaredSeen - seen) * (aligned ?? 0);
        }
    }

    // Wider than any line, and what keeps a line set in its own width from wrapping at a rounding.
    const float boundless = 100_000;
    const float spare = 0.1f;

    static double LongestLine(IEnumerable<ParagraphElement> paragraphs, CanonicalParagraphMeasurer measurer)
    {
        var longest = 0f;
        foreach (var paragraph in paragraphs)
        {
            var properties = paragraph.Properties;
            var indents = properties.LeftIndentPoints + properties.RightIndentPoints + Math.Max(0, properties.FirstLineIndentPoints);
            longest = Math.Max(longest, measurer.MeasureParagraphNaturalWidth(paragraph, boundless) + (float) indents);
        }

        return longest + spare;
    }
}
