public partial class FormulaResultTests
{
    // A logical is text to TEXT: the word it is, through the format's section for text.
    [Test]
    [Arguments("TEXT(TRUE,\"0\")", "\"TRUE\"")]
    [Arguments("TEXT(FALSE,\"0.00\")", "\"FALSE\"")]
    [Arguments("TEXT(1=1,\"yyyy\")", "\"TRUE\"")]
    [Arguments("TEXT(TRUE,\"\")", "\"TRUE\"")]
    [Arguments("TEXT(TRUE,\"0;0;0;\"\"<\"\"@\"\">\"\"\")", "\"<TRUE>\"")]
    [Arguments("TEXT(\"abc\",\"0\")", "\"abc\"")]
    [Arguments("TEXT(\"5\",\"0.00\")", "\"5.00\"")]
    [Arguments("TEXT(--TRUE,\"0\")", "\"1\"")]
    [Arguments("TEXT(D50,\"0\")", "\"0\"")]
    public async Task TextOfALogical(string formula, string expected) =>
        await Assert.That(Result(formula, [])).IsEqualTo(expected);
}
