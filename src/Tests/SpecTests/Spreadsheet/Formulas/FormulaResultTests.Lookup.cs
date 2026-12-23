public partial class FormulaResultTests
{
    // VLOOKUP and MATCH look for 0 when what is to be looked for is a blank cell, where XLOOKUP finds a
    // blank one; and they take text letter by letter, where XLOOKUP takes it as = does.
    [Test]
    [Arguments("MATCH(H1,G1:G3,0)", "1")]
    [Arguments("MATCH(H1,G2:G3,0)", "#N/A")]
    [Arguments("MATCH(H1,G1:G3,1)", "1")]
    [Arguments("VLOOKUP(H1,G1:G3,1,FALSE)", "0")]
    [Arguments("VLOOKUP(H1,G2:G3,1,FALSE)", "#N/A")]
    [Arguments("VLOOKUP(H1,G1:G3,1)", "0")]
    [Arguments("XLOOKUP(H1,G1:G3,{\"zero\";\"blank\";\"seven\"},\"none\")", "\"blank\"")]
    [Arguments("MATCH(\"cafe\u0301\",E1:E4,0)", "3")]
    [Arguments("MATCH(\"CAF\u00C9\",E1:E4,0)", "1")]
    [Arguments("MATCH(\"cafe\",E1:E4,0)", "4")]
    [Arguments("XLOOKUP(\"cafe\u0301\",E1:E4,{1;2;3;4})", "1")]
    public async Task Lookups(string formula, string expected) =>
        await Assert.That(Result(
                formula,
                [
                    ("E1", "caf\u00E9"),
                    ("E2", "CAF\u00C9"),
                    ("E3", "cafe\u0301"),
                    ("E4", "cafe"),
                    ("G1", 0),
                    ("G3", 7)
                ]))
            .IsEqualTo(expected);
}
