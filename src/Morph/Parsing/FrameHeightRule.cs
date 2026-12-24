/// <summary>
/// What a text frame's height is (<c>w:framePr/@w:hRule</c>). A height with no rule is the least one.
/// </summary>
enum FrameHeightRule
{
    /// <summary>The frame is that tall, or as tall as its content.</summary>
    AtLeast,

    /// <summary>The frame is that tall, whatever stands in it.</summary>
    Exact,

    /// <summary>The height counts for nothing.</summary>
    Auto
}
