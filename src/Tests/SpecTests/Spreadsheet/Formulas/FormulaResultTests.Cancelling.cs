public partial class FormulaResultTests
{
    static readonly (string, object)[] tenths =
    [
        ("A1", 0.1),
        ("A2", 0.2),
        ("A3", 0.3),
        ("A4", -0.3),
        ("A5", "=A1+A2"),
        ("A6", 0),
        ("B1", 0.1),
        ("B2", 0.2),
        ("B3", -0.3),
        ("B4", 0)
    ];

    // The + or - a formula ends on is 0 when what is left is under 2^-49 of what went into it. Nothing
    // else is: not the same sum in brackets, in a function, or with anything done to it after.
    [Test]
    [Arguments("0.1+0.2-0.3", "0")]
    [Arguments("0.3-(0.1+0.2)", "0")]
    [Arguments("0.1+(0.2-0.3)", "0")]
    [Arguments("1.1-1-0.1", "0")]
    [Arguments("1-0.9-0.1", "0")]
    [Arguments("1.333+1.225-1.333-1.225", "0")]
    [Arguments("A1+A2-A3", "0")]
    [Arguments("A5-A3", "0")]
    [Arguments("SUM(A1:A2)-0.3", "0")]
    [Arguments("4.1-4-0.1", "-3.608224830031759E-16")]
    [Arguments("(0.1+0.2-0.3)", "5.551115123125783E-17")]
    [Arguments("(A5-A3)", "5.551115123125783E-17")]
    [Arguments("0.1+0.2-0.3+0", "5.551115123125783E-17")]
    [Arguments("-(0.1+0.2-0.3)", "-5.551115123125783E-17")]
    [Arguments("(0.1+0.2-0.3)*1", "5.551115123125783E-17")]
    [Arguments("ABS(0.1+0.2-0.3)", "5.551115123125783E-17")]
    [Arguments("IF(TRUE,0.1+0.2-0.3)", "5.551115123125783E-17")]
    [Arguments("0.1+0.2-0.3=0", "FALSE")]
    [Arguments("SUMPRODUCT(A1:A1+A2:A2-A3:A3)", "5.551115123125783E-17")]
    [Arguments("(1+7*2^-52)-1", "0")]
    [Arguments("(1+8*2^-52)-1", "1.7763568394002505E-15")]
    [Arguments("1-(1+7*2^-52)", "0")]
    [Arguments("1-(1-15*2^-53)", "0")]
    [Arguments("1-(1-16*2^-53)", "1.7763568394002505E-15")]
    [Arguments("2-(2-15*2^-52)", "0")]
    [Arguments("2-(2-16*2^-52)", "3.552713678800501E-15")]
    [Arguments("3-(3-7*2^-51)", "0")]
    [Arguments("3-(3-8*2^-51)", "3.552713678800501E-15")]
    [Arguments("(1.9+8*2^-52)-1.9", "1.7763568394002505E-15")]
    // SUM's own last addition is the same, wherever the SUM stands, and so are AVERAGE's and SUBTOTAL's;
    // SUMPRODUCT and SUMIF add plainly.
    [Arguments("SUM(B1:B3)", "0")]
    [Arguments("SUM(B1:B3)*1E+17", "0")]
    [Arguments("SUM(B1:B4)*1E+17", "5.551115123125783")]
    [Arguments("SUM(0.1,0.2,-0.3)*1E+17", "0")]
    [Arguments("SUM(B1:B3,B1)", "0.10000000000000006")]
    [Arguments("SUM(4.1,-4,-0.1)", "-3.608224830031759E-16")]
    [Arguments("AVERAGE(B1:B3)*1E+17", "0")]
    [Arguments("SUBTOTAL(9,B1:B3)*1E+17", "0")]
    [Arguments("SUMPRODUCT(B1:B3)*1E+17", "5.551115123125783")]
    [Arguments("SUMIF(B1:B3,\"<>9\")*1E+17", "5.551115123125783")]
    [Arguments("SUMIFS(B1:B3,B1:B3,\"<>9\")*1E+17", "5.551115123125783")]
    public async Task SumsThatCancel(string formula, string expected) =>
        await Assert.That(Result(formula, tenths)).IsEqualTo(expected);
}
