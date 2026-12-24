/// <summary>
/// One of the <see cref="SideLabels"/>: its category, its text and the size of the lines that takes.
/// </summary>
readonly record struct SideLabel(int Category, string Text, float Width, float Height)
{
    /// <summary>The width its lines are broken in.</summary>
    public float Room { get; init; }

    /// <summary>The last line of one cut short, with its ellipsis: <see cref="Text"/> is what stands over it.</summary>
    public string? Ending { get; init; }

    public float EndingWidth { get; init; }

    /// <summary>How far to the right of the others' middle that line's is.</summary>
    public float Hang { get; init; }
}
