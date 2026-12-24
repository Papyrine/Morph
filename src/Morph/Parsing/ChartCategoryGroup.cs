/// <summary>
/// A name of an outer level of a chart's categories (<c>c:multiLvlStrCache/c:lvl</c>): the categories it is over
/// run from its own place to the next name of its level.
/// </summary>
readonly record struct ChartCategoryGroup(int Start, string Text);
