public partial class FormulaResultTests
{
    // A whole power is the number's squares multiplied, and not what pow gives, which parts from it in the last
    // digits: 1.0125^360 is 87.54099513567402 by it. One that is not whole is pow's, and so is a power of 10
    // the number it is written as.
    [Test]
    [Arguments("(-1995.6)^2", "3982419.36")]
    [Arguments("SUMPRODUCT((A1:A3)^2)", "3982419.36")]
    [Arguments("1.1^4", "1.4641000000000004")]
    [Arguments("1.07^10", "1.9671513572895656")]
    [Arguments("POWER(1.07,10)", "1.9671513572895656")]
    [Arguments("99.99^5", "9995000999.900003")]
    [Arguments("1.0125^360", "87.54099513567427")]
    [Arguments("1.0125^-24", "0.7421970686054462")]
    [Arguments("7^-4", "0.00041649312786339027")]
    [Arguments("(-2)^-3", "-0.125")]
    [Arguments("10^-3", "0.001")]
    [Arguments("2^1023", "8.98846567431158E+307")]
    [Arguments("10^33", "1E+33")]
    [Arguments("(-10)^308", "1.0000000000000006E+308")]
    [Arguments("10^308", "1E+308")]
    [Arguments("10^309", "#NUM!")]
    [Arguments("1^4294967296", "1")]
    [Arguments("3^0", "1")]
    [Arguments("0^0", "#NUM!")]
    [Arguments("0^-1", "#DIV/0!")]
    [Arguments("0^3", "0")]
    public async Task Power(string formula, string expected) =>
        await Assert.That(Result(formula, [("A1", -1995.6)])).IsEqualTo(expected);
}
