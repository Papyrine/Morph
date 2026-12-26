/// <summary>
/// What a date written as text is read by: the day the workbook counts its serials from, and the year that a day
/// written without one is in (<c>1/2</c>, <c>2-Jan</c>), which is the year it is read in.
/// </summary>
readonly record struct DateReading(DateSystem System, int Year);
