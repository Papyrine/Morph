/// <summary>
/// A category's label as it is drawn (<see cref="CategoryLabels"/>): its text, less what was cut from it, and
/// its size before it is turned.
/// </summary>
readonly record struct CategoryLabel(int Category, string Text, float Width, float Height);
