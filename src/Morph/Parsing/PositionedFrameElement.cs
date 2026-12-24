/// <summary>
/// A text frame (<c>w:framePr</c>): paragraphs one after another that say they stand in the same one,
/// taken out of the flow together (<see cref="FrameGrouper"/>). It is placed from its anchor without
/// moving the text on, which wraps round it as <see cref="ParagraphFrame.Wrap"/> says.
/// </summary>
sealed class PositionedFrameElement : DocumentElement
{
    /// <summary>The paragraphs in the frame.</summary>
    public required IReadOnlyList<DocumentElement> Content { get; init; }

    /// <summary>Where the frame stands and how large it is.</summary>
    public required ParagraphFrame Frame { get; init; }

    /// <summary>This frame holding other content.</summary>
    public PositionedFrameElement WithContent(IReadOnlyList<DocumentElement> content) =>
        new()
        {
            Content = content,
            Frame = Frame
        };
}
