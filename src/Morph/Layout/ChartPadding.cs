/// <summary>The room an automatic axis leaves past its data, before it is rounded to a unit.</summary>
enum ChartPadding
{
    /// <summary>A twentieth of the axis at the end away from 0: a flat chart of bars, lines or areas.</summary>
    Far,

    /// <summary>None: a 3-D chart and a radar.</summary>
    None,

    /// <summary>The same, and at both ends of one that starts away from 0: a scatter.</summary>
    Both
}
