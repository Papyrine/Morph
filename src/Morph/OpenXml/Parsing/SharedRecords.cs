using System.Runtime.InteropServices;

/// <summary>
/// One record of each value a parse makes, handed to everything that has that value. A document's
/// formatting is a handful of values over a great many runs, paragraphs and cells: large.docx's 4.6
/// million runs have 6 run properties between them and its 2.6 million paragraphs 4 paragraph
/// properties, which as a record apiece came to 2 GB of the 5.8 GB its parsed document held. The
/// records are immutable and compare by value, so which of two equal ones a run holds changes nothing
/// read from it.
/// </summary>
sealed class SharedRecords
{
    // Keyed by value: a record's Equals and GetHashCode are its members', and records of two types are
    // never equal, so one dictionary holds every type.
    readonly Dictionary<object, object> kept = [];

    /// <summary>The record kept for <paramref name="record"/>'s value: the first one equal to it, or itself.</summary>
    public T Share<T>(T record)
        where T : class
    {
        ref var slot = ref CollectionsMarshal.GetValueRefOrAddDefault(kept, record, out var exists);
        if (exists)
        {
            return (T) slot!;
        }

        slot = record;
        return record;
    }

    /// <summary>How many values are kept.</summary>
    public int Count => kept.Count;
}
