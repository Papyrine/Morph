namespace Morph;

/// <summary>A field that is being read.</summary>
sealed class RtfField
{
    /// <summary>Whether its beginning and its instruction are written.</summary>
    public bool Begun { get; set; }

    /// <summary>Whether what divides them from its result is.</summary>
    public bool Parted { get; set; }

    /// <summary>Whether the instruction said all there is to draw.</summary>
    public bool Drawn { get; set; }

    /// <summary>What its result links to, as <see cref="RtfState.Link"/> has it.</summary>
    public string? Link { get; set; }
}
