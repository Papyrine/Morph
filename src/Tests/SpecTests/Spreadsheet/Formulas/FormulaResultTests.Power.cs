public partial class FormulaResultTests
{
    // A whole power is the number's squares multiplied, and not what pow gives, which parts from it in the last
    // digits: 1.0125^360 is 87.54099513567402 by it. A power of 10 is the number it is written as.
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

    // One that is not whole is e to the logarithm times the power, and to the half the square root. A number under
    // nothing has odd roots, and a number that is an odd root's power to fifteen digits is one.
    [Test]
    [Arguments("(-8)^(1/3)", "-1.9999999999999998")]
    [Arguments("POWER(-8,1/3)", "-1.9999999999999998")]
    [Arguments("(-8)^0.5", "#NUM!")]
    [Arguments("(-8)^(2/3)", "#NUM!")]
    [Arguments("2^(1/3)", "1.2599210498948732")]
    [Arguments("10^(-0.5)", "0.31622776601683794")]
    [Arguments("7.3^(2/3)", "3.763124383598877")]
    [Arguments("8^(1/3)", "1.9999999999999998")]
    [Arguments("64^(1/3)", "3.999999999999999")]
    [Arguments("2^0.5", "1.4142135623730951")]
    [Arguments("1.05^(1/3)", "1.0163963568148535")]
    [Arguments("0.001^(-1/3)", "9.999999999999998")]
    [Arguments("(-8)^(1/3+16*2^-54)", "#NUM!")]
    [Arguments("(-2)^(1/(2^20+1))", "-1.0000006610362517")]
    [Arguments("(-27)^(1/11)", "-1.3493480275940617")]
    [Arguments("(-0.5)^(1/99)", "-0.9930229666323774")]
    [Arguments("POWER(31.4978371836379,5.27358370535915)", "79672576.802988")]
    [Arguments("POWER(6.35710977949681,-1.19380336838883)", "0.10991724917201015")]
    [Arguments("POWER(1.04986731093213,57.5665029760643)", "16.46775062937933")]
    [Arguments("POWER(1.32844613190387e-75,-1.91959307569048)", "5.403939611049264E+143")]
    [Arguments("POWER(3.0,1023.0)", "#NUM!")]
    [Arguments("POWER(1.05,-100.0)", "0.007604489997873501")]
    public async Task PowerThatIsNotWhole(string formula, string expected) =>
        await Assert.That(Result(formula, [])).IsEqualTo(expected);
}
