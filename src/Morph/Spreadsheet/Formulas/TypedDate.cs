/// <summary>
/// A date, a time or both read from text: its serial, and the number of the built-in format that Excel gives a cell it
/// is typed in, 0 where it gives none.
/// </summary>
readonly record struct TypedDate(double Serial, int Format);
