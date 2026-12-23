public partial class FormulaResultTests
{
    // INT takes the number as it reads to fifteen digits, as ROUND and TRUNC do.
    [Test]
    [Arguments("INT(4.35*100)", "435")]
    [Arguments("INT(8.2*100)", "820")]
    [Arguments("INT((0.1+0.7)*10)", "8")]
    [Arguments("INT(0.29*100)", "29")]
    [Arguments("INT(0.3/0.1)", "3")]
    [Arguments("INT(1-4*2^-53)", "1")]
    [Arguments("INT(1-8*2^-53)", "0")]
    [Arguments("INT(435-8*2^-44)", "435")]
    [Arguments("INT(435-9*2^-44)", "434")]
    [Arguments("INT(100-2^-46)", "100")]
    [Arguments("INT(100-7*2^-46)", "99")]
    [Arguments("INT(-4.35*100)", "-435")]
    [Arguments("INT(-(1+2^-52))", "-1")]
    [Arguments("INT(-1.5)", "-2")]
    [Arguments("INT(1E+300)", "1E+300")]
    [Arguments("INT(1234567890*1000000+123456.5)-1234567890*1000000", "123456")]
    [Arguments("INT(123456789012*1000+456.9)-123456789012*1000", "457")]
    [Arguments("TRUNC(4.35*100)", "435")]
    [Arguments("ROUNDDOWN(1-2^-53,0)", "1")]
    [Arguments("QUOTIENT(4.35*100,1)", "434")]
    [Arguments("QUOTIENT(0.3,0.1)", "2")]
    public async Task Whole(string formula, string expected) =>
        await Assert.That(Result(formula, [])).IsEqualTo(expected);
}
