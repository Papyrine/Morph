/// <summary>
/// Puts the framed paragraphs (<c>w:framePr</c>) of the body, or of a header or footer, into the frames
/// they stand in (<see cref="PositionedFrameElement"/>), each where its first paragraph was: a frame
/// anchored to the text stands by the paragraph after it.
///
/// Paragraphs one after another with the same frame stand in one, and any difference, or a paragraph
/// between them, makes two. Every paragraph is kept, an empty one with its line (Word-probed 2026-12-25).
///
/// Only the body's and a band's own paragraphs are read. Word makes no frame in a table's cell, a text
/// box or a note, and sets the paragraph there like any other: agendas-minutes/14's Location, Date and
/// Time block is a floating table nested in a cell, every one of its paragraphs framed, and Word reports
/// no frames in the document (over COM, 2026-12-15).
/// </summary>
static class FrameGrouper
{
    public static List<DocumentElement> Group(List<DocumentElement> elements)
    {
        if (!elements.Any(_ => FrameOf(_) != null))
        {
            return elements;
        }

        var result = new List<DocumentElement>(elements.Count);
        for (var index = 0; index < elements.Count;)
        {
            if (FrameOf(elements[index]) is not { } frame)
            {
                result.Add(elements[index]);
                index++;
                continue;
            }

            List<DocumentElement> content = [elements[index]];
            index++;

            // A drawing anchored in a framed paragraph stands beside it in the list, and parts it from
            // neither neighbour. It goes ahead of the frame and is placed from its paragraph all the same.
            for (var next = index; next < elements.Count && (FrameOf(elements[next]) == frame || IsFloat(elements[next])); next++)
            {
                if (FrameOf(elements[next]) == null)
                {
                    continue;
                }

                for (; index < next; index++)
                {
                    result.Add(elements[index]);
                }

                content.Add(elements[next]);
                index++;
            }

            result.Add(new PositionedFrameElement
            {
                Content = content,
                Frame = frame
            });
        }

        return result;
    }

    static ParagraphFrame? FrameOf(DocumentElement element) =>
        (element as ParagraphElement)?.Properties.Frame;

    static bool IsFloat(DocumentElement element) =>
        element is FloatingImageElement or
            FloatingShapeElement or
            FloatingTextBoxElement or
            FloatingWordArtElement or
            FloatingChartElement;
}
