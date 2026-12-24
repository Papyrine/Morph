namespace Morph;

/// <summary>A tab stop, its kind and its leader by their OOXML names.</summary>
readonly record struct RtfTab(int Position, string Kind, string? Leader);
