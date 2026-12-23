public partial class FormulaResultTests
{
    // Two numbers are the same to = when they read the same to fifteen digits.
    [Test]
    [Arguments("(1+22*2^-52)=1", "TRUE")]
    [Arguments("(1+23*2^-52)=1", "FALSE")]
    [Arguments("(1.9+22*2^-52)=1.9", "TRUE")]
    [Arguments("(1.9+23*2^-52)=1.9", "FALSE")]
    [Arguments("(9.9+2*2^-49)=9.9", "TRUE")]
    [Arguments("(9.9+3*2^-49)=9.9", "FALSE")]
    [Arguments("0.1+0.2=0.3", "TRUE")]
    [Arguments("4.35*100=435", "TRUE")]
    [Arguments("COUNTIF(F1:F7,1)", "4")]
    [Arguments("COUNTIF(F1:F7,\">1\")", "1")]
    [Arguments("COUNTIF(F1:F7,\">=1\")", "5")]
    [Arguments("COUNTIF(F1:F7,\"<=1\")", "6")]
    [Arguments("COUNTIF(F1:F2,\">0.3\")", "0")]
    [Arguments("COUNTIF(F1:F2,0.3)", "2")]
    // A lookup and RANK want the very same number.
    [Arguments("MATCH(0.3,F1:F2,0)", "2")]
    [Arguments("MATCH(1,F4:F6,0)", "#N/A")]
    [Arguments("MATCH(1,F3:F6,1)", "1")]
    [Arguments("VLOOKUP(0.3,F1:F2,1,FALSE)", "0.3")]
    [Arguments("XLOOKUP(0.3,F1:F2,F1:F2)", "0.3")]
    [Arguments("XLOOKUP(1,F4:F6,F4:F6,\"none\")", "\"none\"")]
    [Arguments("RANK(1,F1:F6)", "4")]
    [Arguments("RANK(F5,F1:F6)", "2")]
    [Arguments("RANK(0.3,F1:F2)", "2")]
    [Arguments("RANK.AVG(1,F1:F6)", "4")]
    public async Task NearlyTheSame(string formula, string expected) =>
        await Assert.That(Result(
                formula,
                [
                    ("F1", "=0.1+0.2"),
                    ("F2", 0.3),
                    ("F3", 1),
                    ("F4", "=1+2^-52"),
                    ("F5", "=1+2^-50"),
                    ("F6", "=1+2^-49"),
                    ("F7", "=1+30*2^-52")
                ]))
            .IsEqualTo(expected);
}
