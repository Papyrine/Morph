/// <summary>
/// What a chart draws where a cell is blank (<c>c:dispBlanksAs</c>): its point at 0, a gap in the line or
/// area, or a line joining the points either side. A chart that does not say draws 0, the schema's default,
/// as PowerPoint 16 does; Office writes <c>gap</c> into every chart it makes, so only another program's
/// leaves it out.
/// </summary>
enum ChartBlanks
{
    Zero,
    Gap,
    Span
}
