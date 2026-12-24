/// <summary>
/// How the text beside a text frame is set (<c>w:framePr/@w:wrap</c>). Word sets it the same for
/// <see cref="Auto"/>, <see cref="Around"/>, <see cref="Tight"/> and <see cref="Through"/>, on both sides
/// of the frame.
/// </summary>
enum FrameWrap
{
    Auto,
    Around,

    /// <summary>Nothing stands beside the frame: the text goes on under it.</summary>
    NotBeside,

    /// <summary>The text runs on as though the frame were not there.</summary>
    None,
    Tight,
    Through
}
