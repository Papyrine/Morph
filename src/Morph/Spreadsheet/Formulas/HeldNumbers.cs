using System.Runtime.InteropServices;

/// <summary>
/// The numbers a SUMPRODUCT adds up in the rows where a value stands, for the formulas that multiply each of them
/// by a number of their own, <c>(B2:B9=B2)*C2:C9*D2</c>. They are found once, as far down the ranges as some formula
/// has read so far. A row has one value, so all that is kept for every value there is comes to one number a row.
/// </summary>
sealed class HeldNumbers
{
    readonly List<int> places = [];
    readonly List<double> numbers = [];
    int reached;

    /// <summary>Goes on to a place, counted from 0, from where it was left off.</summary>
    public void Reach(int until, Comparisons comparisons, ProductTerms terms)
    {
        if (until <= reached)
        {
            return;
        }

        foreach (var place in comparisons.Holding(reached, until))
        {
            places.Add(place);
            numbers.Add(terms[place]);
        }

        reached = until;
    }

    /// <summary>The numbers down to a place.</summary>
    public ReadOnlySpan<double> Until(int place)
    {
        var count = places.BinarySearch(place);
        return CollectionsMarshal.AsSpan(numbers)[..(count < 0 ? ~count : count)];
    }
}
