/// <summary>
/// What a formula asks of its ranges with one amount left out: what the formulas filled down a column have in
/// common where each compares a range with the amount in its own row (<see cref="OrderedRows"/>). It is the
/// conditions, and for a SUMPRODUCT what is added up, one part after the other, so that two are alike only
/// where they come to the same.
/// </summary>
sealed class OrderedKey(OrderedKey.Part[] parts) : IEquatable<OrderedKey>
{
    /// <summary>
    /// A range, a value or an operator between what comes before it. A value is its kind and its number or
    /// text, an error the number of the error.
    /// </summary>
    public readonly record struct Part(string Role, FormulaArea Area = default, int Kind = 0, double Number = 0, string Text = "")
    {
        public static Part Of(string role, FormulaValue value, FormulaArea area = default) =>
            new(role, area, (int) value.Kind, value.IsError ? (int) value.Error : value.Number, value.Text);

        /// <summary>What a range is that is looked in whole for each cell of others, as COUNTIF's is.</summary>
        public const string LookedIn = "looked in";

        /// <summary>
        /// The same of every range that starts where this does. One row is that and no more, and one that is looked in
        /// whole gives other answers when it goes further down.
        /// </summary>
        public Part Started() =>
            Area.Rows == 1 || Role == LookedIn ? this : this with {Area = Area with {LastRow = 0}};
    }

    readonly Part[] parts = parts;

    public bool Equals(OrderedKey? other) =>
        other != null &&
        parts.AsSpan().SequenceEqual(other.parts);

    public override bool Equals(object? obj) =>
        Equals(obj as OrderedKey);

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
