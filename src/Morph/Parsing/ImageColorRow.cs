/// <summary>
/// One output channel of an <see cref="ImageColorMatrix"/>: the weights applied to the source red, green
/// and blue, plus a constant. All four are in 0-1 sRGB, and alpha always passes through untouched.
/// </summary>
readonly record struct ImageColorRow(float Red, float Green, float Blue, float Offset);
