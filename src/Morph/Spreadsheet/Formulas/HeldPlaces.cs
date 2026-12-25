/// <summary>
/// The places of a range that some condition can hold in, from what an index knows of them: the numbers it gives, each
/// so many more than the place, which is counted along the rows from 0.
/// </summary>
readonly ref struct HeldPlaces(ReadOnlySpan<int> known, int first)
{
    readonly ReadOnlySpan<int> known = known;

    public int Count => known.Length;

    public int this[int index] => known[index] - first;

    public int[] ToArray()
    {
        var places = known.ToArray();
        foreach (ref var place in places.AsSpan())
        {
            place -= first;
        }

        return places;
    }
}
