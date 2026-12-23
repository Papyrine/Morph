/// <summary>
/// The criteria of a SUMIFS and where its ranges start: what the ones that differ only in how far down
/// they go have in common, and so can go on from each other (<see cref="ConditionalRun"/>).
/// </summary>
sealed class ConditionalKey(ConditionalKey.Part[] parts) : IEquatable<ConditionalKey>
{
    /// <summary>A range and its criterion, or the range that is added up, which has none.</summary>
    public readonly record struct Part(RangeStart Start, CriterionKind Kind, CriterionTest Test, double Number, string Text);

    readonly Part[] parts = parts;

    public bool Equals(ConditionalKey? other) =>
        other != null &&
        parts.AsSpan().SequenceEqual(other.parts);

    public override bool Equals(object? obj) =>
        Equals(obj as ConditionalKey);

    public override int GetHashCode()
    {
        var hash = new HashCode();
        foreach (var part in parts)
        {
            hash.Add(part);
        }

        return hash.ToHashCode();
    }
}
