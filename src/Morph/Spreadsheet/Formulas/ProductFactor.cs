/// <summary>
/// One value that a SUMPRODUCT multiplies by, <c>D2</c> in <c>(A2:A9&gt;A2)*C2:C9*D2</c>, from one of the parts the
/// formula has been read into until another, and with how many other parts what it comes to is multiplied. A
/// comparison is not counted, being 1 or 0.
/// </summary>
readonly record struct ProductFactor(FormulaNode Node, int From, int To, int Others);
