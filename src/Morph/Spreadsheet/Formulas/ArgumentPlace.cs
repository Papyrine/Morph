/// <summary>
/// What Excel does with something of more than one value in the place of an argument, which it tells from the formula
/// alone. Every function was asked over COM with a range, a list and what is worked out of them in each place, and the
/// thirteen hundred places came to these; the letters are those of <c>ExcelFunctions.txt</c>.
/// </summary>
enum ArgumentPlace
{
    /// <summary><c>v</c>: one value of it is taken, but all of a list where the function is within one that takes lists.</summary>
    Value = 'v',

    /// <summary><c>x</c>: the same, but for a range, which is taken as it is and is an error there: EOMONTH's.</summary>
    ValueOrRange = 'x',

    /// <summary><c>r</c>: all of it, and one value of each range that something is worked out of in it: SUM's.</summary>
    Whole = 'r',

    /// <summary><c>a</c>: all of it, worked out cell by cell: SUMPRODUCT's.</summary>
    Array = 'a',

    /// <summary><c>f</c>: the same, but for the lists in an OFFSET there: INDEX's first.</summary>
    Source = 'f',

    /// <summary><c>l</c>: the same, the lists in an OFFSET there taken as they are around the function: ROWS'.</summary>
    Counted = 'l',

    /// <summary><c>o</c>: one value, whatever the function is within: a lookup's.</summary>
    One = 'o',

    /// <summary><c>k</c>: one value of a range, and all of a list: IF's first.</summary>
    Choice = 'k',

    /// <summary><c>w</c>: all of it, and one value of what is worked out in it: IF's second.</summary>
    Chosen = 'w',

    /// <summary><c>g</c>: a range, and one value of anything else: the last two of LINEST.</summary>
    RangeOrOne = 'g',

    /// <summary><c>t</c>: one value of a range, and all of a list, but within what works ranges out cell by cell: TYPE's.</summary>
    Kind = 't',

    /// <summary><c>h</c>: one value, but within what works ranges out cell by cell: which column VLOOKUP answers with.</summary>
    Column = 'h',

    /// <summary><c>m</c>: how far OFFSET goes, and what INDIRECT reads.</summary>
    Move = 'm'
}
