/// <summary>What a number format shows, by its section for positive numbers (<see cref="NumberFormat.Kind"/>).</summary>
enum NumberFormatKind
{
    /// <summary>A plain number: <c>0</c>, <c>#,##0.00</c>.</summary>
    Number,
    Percent,
    Scientific,
    Fraction,

    /// <summary>A date, or one with a time after it.</summary>
    Date,

    /// <summary>A time, or one with a date after it.</summary>
    Time,

    /// <summary>A sum of money, an accountant's column, text, and General with something beside it.</summary>
    Other
}
