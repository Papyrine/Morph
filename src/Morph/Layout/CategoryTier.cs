/// <summary>
/// One of the <see cref="CategoryTiers"/>: how deep it is, its names, each with the middle of its categories, and
/// where the lines between them stand. Both are counted in categories from the axis's start.
/// </summary>
readonly record struct CategoryTier(float Depth, IReadOnlyList<(SideLabel Label, double Middle)> Labels, IReadOnlyList<int> Bounds);
