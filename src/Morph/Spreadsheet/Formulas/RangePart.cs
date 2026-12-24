/// <summary>
/// What of a <see cref="RangeTally"/> is wanted. How many values there are, the least, the largest and the
/// first error it always has: they come to the same in any order, and what is added up does not.
/// </summary>
enum RangePart
{
    /// <summary>Nothing that is added up.</summary>
    Counts,
    Sum,
    Squares,
    Product
}
