/// <summary>Where a range starts and how wide it is: what the ranges of a running total have in common.</summary>
readonly record struct RangeStart(int Sheet, int FirstRow, int FirstColumn, int LastColumn, RangeFilter Filter);
