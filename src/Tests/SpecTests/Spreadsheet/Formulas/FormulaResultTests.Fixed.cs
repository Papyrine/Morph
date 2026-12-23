public partial class FormulaResultTests
{
    // Rounded to nothing a number loses its sign.
    [Test]
    [Arguments("FIXED(-0.4,0)", "\"0\"")]
    [Arguments("FIXED(-0.04,1)", "\"0.0\"")]
    [Arguments("FIXED(-0.001)", "\"0.00\"")]
    [Arguments("FIXED(-12,-2)", "\"0\"")]
    [Arguments("FIXED(-0.5,0)", "\"-1\"")]
    [Arguments("FIXED(-0.4,1)", "\"-0.4\"")]
    [Arguments("FIXED(-1234.5,0)", "\"-1,235\"")]
    [Arguments("FIXED(1234.567,-2)", "\"1,200\"")]
    [Arguments("FIXED(1234567.891,2,TRUE)", "\"1234567.89\"")]
    [Arguments("LEN(FIXED(1,127))", "129")]
    [Arguments("FIXED(1,128)", "#VALUE!")]
    public async Task Fixed(string formula, string expected) =>
        await Assert.That(Result(formula, [])).IsEqualTo(expected);
}
