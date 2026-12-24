/// <summary>
/// How the narrower of a phonetic guide and its base stands within the wider (<c>w:rubyAlign</c>).
/// </summary>
enum RubyAlignment
{
    Center,

    /// <summary>Spread from end to end, the room between its characters.</summary>
    DistributeLetter,

    /// <summary>Spread with as much room about each of its characters, half of it at either end.</summary>
    DistributeSpace,
    Left,
    Right,

    /// <summary>The guide stands to the right of the base, one character under another, as bopomofo does.</summary>
    RightVertical
}
