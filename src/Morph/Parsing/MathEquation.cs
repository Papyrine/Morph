/// <summary>
/// An equation (<c>m:oMath</c>, or an <c>m:oMathPara</c> of them) as MathML, held by every run layout
/// draws it as (<see cref="Run.Math"/>): the same instance for them all, which is how the HTML export
/// writes the MathML once in their place (<see cref="HtmlExportOptions.WriteMathMl"/>).
/// </summary>
sealed record MathEquation(string MathMl);
