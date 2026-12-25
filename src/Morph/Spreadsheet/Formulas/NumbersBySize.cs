using System.Runtime.InteropServices;

/// <summary>
/// The numbers of a range or an array in order of size, however they are had: as a list, or by asking what is remembered
/// of the range for the one in a place (<see cref="SizedNumbers"/>).
/// </summary>
readonly ref struct NumbersBySize
{
    readonly ReadOnlySpan<double> numbers;
    readonly SizedNumbers? sized;
    readonly (int From, int To) within;

    public NumbersBySize(ReadOnlySpan<double> sorted) =>
        numbers = sorted;

    /// <summary>Of a list that is in order already.</summary>
    public NumbersBySize(List<double> sorted) =>
        numbers = CollectionsMarshal.AsSpan(sorted);

    public NumbersBySize(SizedNumbers sized, (int From, int To) within)
    {
        this.sized = sized;
        this.within = within;
    }

    public int Count => sized == null ? numbers.Length : within.To - within.From;

    /// <summary>The one in a place, counted from 0 for the smallest.</summary>
    public double At(int place) =>
        sized == null ? numbers[place] : sized.At(within, place);

    /// <summary>How many are smaller than a number.</summary>
    public int Below(double number)
    {
        if (sized != null)
        {
            return sized.Below(within, number);
        }

        var (low, high) = (0, Count);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (At(middle) < number)
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        return low;
    }
}
