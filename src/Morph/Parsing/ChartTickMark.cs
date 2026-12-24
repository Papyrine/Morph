/// <summary>Which way the marks on an axis go from its line (<c>c:majorTickMark</c>, <c>c:minorTickMark</c>).</summary>
enum ChartTickMark
{
    None,

    /// <summary>Away from where its labels usually stand.</summary>
    Inside,

    /// <summary>Towards where its labels usually stand.</summary>
    Outside,

    Cross
}
