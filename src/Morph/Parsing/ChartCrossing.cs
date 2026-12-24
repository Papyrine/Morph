/// <summary>Where on the other axis an axis stands (<c>c:crosses</c>).</summary>
enum ChartCrossing
{
    /// <summary>At its 0, or the end of it nearest 0; along categories, before the first (<c>autoZero</c>).</summary>
    Zero,

    /// <summary>At its least value.</summary>
    Minimum,

    /// <summary>At its greatest value, or past the last category.</summary>
    Maximum
}
