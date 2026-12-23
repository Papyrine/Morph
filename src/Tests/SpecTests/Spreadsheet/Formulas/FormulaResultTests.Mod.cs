public partial class FormulaResultTests
{
    // The remainder of the two numbers as they are held, so a tenth goes into 1 nine times and very
    // nearly a tenth is left over. Past a quotient of 1.1259E+12 Excel gives up with #NUM!.
    [Test]
    [Arguments("MOD(1,0.1)", "0.09999999999999995")]
    [Arguments("MOD(6.3,0.7)", "2.220446049250313E-16")]
    [Arguments("MOD(-1,0.1)", "5.551115123125783E-17")]
    [Arguments("MOD(1,-0.1)", "-5.551115123125783E-17")]
    [Arguments("MOD(0.3,0.1)", "0.09999999999999998")]
    [Arguments("MOD(0.9,0.3)", "5.551115123125783E-17")]
    [Arguments("MOD(5.5,1.1)", "1.0999999999999996")]
    [Arguments("MOD(10,0.1)", "0.09999999999999945")]
    [Arguments("MOD(-6.3,0.7)", "0.6999999999999997")]
    [Arguments("MOD(6.3,-0.7)", "-0.6999999999999997")]
    [Arguments("MOD(2.4,1.2)", "0")]
    [Arguments("MOD(100,33.333)", "0.0010000000000047748")]
    [Arguments("MOD(12345.678,0.001)", "0.0009999999996265886")]
    [Arguments("MOD(-3,2)", "1")]
    [Arguments("MOD(3,-2)", "-1")]
    [Arguments("MOD(10.5,-3)", "-1.5")]
    [Arguments("MOD(-10.5,3)", "1.5")]
    [Arguments("MOD(45322.75,1)", "0.75")]
    [Arguments("MOD(7,0)", "#DIV/0!")]
    [Arguments("MOD(1E+12,7)", "1")]
    [Arguments("MOD(1125899999999,1)", "0")]
    [Arguments("MOD(1125900000000,1)", "#NUM!")]
    [Arguments("MOD(1125900000000*2-1,2)", "1")]
    [Arguments("MOD(1125900000000*2,2)", "#NUM!")]
    [Arguments("MOD(-1125900000000,1)", "#NUM!")]
    [Arguments("MOD(1E+15,7)", "#NUM!")]
    [Arguments("MOD(5,1E-12)", "#NUM!")]
    public async Task Mod(string formula, string expected) =>
        await Assert.That(Result(formula, [])).IsEqualTo(expected);
}
