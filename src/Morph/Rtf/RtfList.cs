namespace Morph;

/// <summary>A list of the list table, its levels in order.</summary>
sealed record RtfList(int Id, bool IsSimple, List<RtfLevel> Levels);
