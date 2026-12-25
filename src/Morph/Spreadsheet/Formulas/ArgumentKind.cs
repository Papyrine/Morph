/// <summary>
/// What a function takes in the place of an argument: whether it is worked out for each value of an array, and
/// how far ranges are worked cell by cell in it (<see cref="ArrayWork"/>). Which argument is which was asked of
/// Excel over COM, function by function.
/// </summary>
enum ArgumentKind
{
    /// <summary>All of it, as SUM takes its own. In SUMPRODUCT operators work cell by cell in it, and functions do not.</summary>
    Whole,

    /// <summary>One value, and for an array the function is worked out for each of its values.</summary>
    Each,

    /// <summary>The same, but that a range of more than one cell is <c>#VALUE!</c>: EOMONTH and those that came with it.</summary>
    EachOfArray,

    /// <summary>
    /// One value, or an array that the function answers by itself, for it is looked up once: a lookup's columns. In an
    /// ordinary formula it is the first of one, and so where another argument is an array.
    /// </summary>
    EachWithin,

    /// <summary>All of it, with every range in it worked cell by cell in an ordinary formula too: INDEX's first.</summary>
    Array,

    /// <summary>Cells. The function is worked out for each of several ranges that OFFSET or INDIRECT made.</summary>
    Cells,

    /// <summary>What N and T take: a range's first cell, and each value of an array.</summary>
    FirstCell,

    /// <summary>One value, the first of an array, unless the formula is one that spills.</summary>
    One,

    /// <summary>What IF and the like choose by or from: SUMPRODUCT works nothing cell by cell in it.</summary>
    Chosen
}
