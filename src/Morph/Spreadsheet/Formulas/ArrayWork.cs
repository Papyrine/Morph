/// <summary>What is worked out cell by cell where it is given a range, in the part of a formula being worked out.</summary>
enum ArrayWork
{
    /// <summary>Nothing: a range is narrowed to the cell in the formula's own row or column.</summary>
    None,

    /// <summary>
    /// Operators, but no function: <c>SUMPRODUCT(MAX(A1:A9*2))</c> is worked cell by cell, and
    /// <c>SUMPRODUCT(MAX(LEN(A1:A9)))</c> is <c>#VALUE!</c>.
    /// </summary>
    Operators,

    /// <summary>All there is, as in an array formula.</summary>
    All
}
