public partial class FormulaResultTests
{
    // A cell holds 32,767 characters. & and CONCATENATE leave out the rest, so that text doubled down a column stops
    // growing, and what works in arrays or puts text in the place of other gives an error.
    [Test]
    [Arguments("LEN(A5)", "32016")]
    [Arguments("LEN(A6)", "32767")]
    [Arguments("RIGHT(A6,3)", "\"aba\"")]
    [Arguments("LEN(A60)", "32767")]
    [Arguments("LEN(B1&\"y\")", "32767")]
    [Arguments("RIGHT(B1&\"y\",1)", "\"x\"")]
    [Arguments("LEN(\"y\"&B1)", "32767")]
    [Arguments("LEFT(\"y\"&B1,1)", "\"y\"")]
    [Arguments("LEN(CONCATENATE(B1,\"y\"))", "32767")]
    [Arguments("CONCAT(B1,\"y\")", "#CALC!")]
    [Arguments("TEXTJOIN(\"\",TRUE,B1,\"y\")", "#CALC!")]
    [Arguments("LEN(TEXTJOIN(\"\",TRUE,B1))", "32767")]
    [Arguments("SUBSTITUTE(B1,\"x\",\"yy\",1)", "#VALUE!")]
    [Arguments("REPLACE(B1,1,0,\"y\")", "#VALUE!")]
    [Arguments("LEN(REPLACE(B1,1,1,\"y\"))", "32767")]
    [Arguments("LEN(UPPER(B1))", "32767")]
    public async Task LongText(string formula, string expected)
    {
        var cells = new List<(string, object)>
        {
            ("A1", "=REPT(\"ab\",999)&\"abc\""),
            ("B1", "=REPT(\"x\",32767)")
        };
        for (var row = 2; row <= 60; row++)
        {
            cells.Add(($"A{row}", $"=A{row - 1}&A{row - 1}"));
        }

        await Assert.That(Result(formula, cells)).IsEqualTo(expected);
    }
}
