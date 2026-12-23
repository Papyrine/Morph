public partial class FormulaResultTests
{
    // A number in text is written out in full while that takes no more than twenty characters, its sign
    // aside, and in E notation past that.
    [Test]
    [Arguments("1E+20&\"\"", "\"1E+20\"")]
    [Arguments("-1E+20&\"\"", "\"-1E+20\"")]
    [Arguments("1.5E+20&\"\"", "\"1.5E+20\"")]
    [Arguments("1E+21&\"\"", "\"1E+21\"")]
    [Arguments("1E+100&\"\"", "\"1E+100\"")]
    [Arguments("1E+19&\"\"", "\"10000000000000000000\"")]
    [Arguments("99999999999999900000&\"\"", "\"99999999999999900000\"")]
    [Arguments("1E+15&\"\"", "\"1000000000000000\"")]
    [Arguments("LEN(1E+20)", "5")]
    [Arguments("CONCATENATE(1E+20)", "\"1E+20\"")]
    [Arguments("1E-5&\"\"", "\"0.00001\"")]
    [Arguments("0.00001234&\"\"", "\"0.00001234\"")]
    [Arguments("1.5E-9&\"\"", "\"0.0000000015\"")]
    [Arguments("1.23456789E-10&\"\"", "\"0.000000000123456789\"")]
    [Arguments("1E-18&\"\"", "\"0.000000000000000001\"")]
    [Arguments("1E-19&\"\"", "\"1E-19\"")]
    [Arguments("1.5E-18&\"\"", "\"1.5E-18\"")]
    [Arguments("1.5E-300&\"\"", "\"1.5E-300\"")]
    [Arguments("1.23456789012345E-5&\"\"", "\"1.23456789012345E-05\"")]
    [Arguments("0.000123456789012345&\"\"", "\"0.000123456789012345\"")]
    [Arguments("-0.000123456789012345&\"\"", "\"-0.000123456789012345\"")]
    [Arguments("0.0000123456789012&\"\"", "\"0.0000123456789012\"")]
    [Arguments("1/3&\"\"", "\"0.333333333333333\"")]
    [Arguments("1/3000&\"\"", "\"0.000333333333333333\"")]
    [Arguments("1/30000&\"\"", "\"3.33333333333333E-05\"")]
    [Arguments("0.1+0.2&\"\"", "\"0.3\"")]
    public async Task NumbersAsText(string formula, string expected) =>
        await Assert.That(Result(formula, [])).IsEqualTo(expected);

    // The formula bar goes a character further than text does.
    [Test]
    [Arguments(1E+19, "10000000000000000000")]
    [Arguments(1E+20, "100000000000000000000")]
    [Arguments(-1E+20, "-100000000000000000000")]
    [Arguments(123456789012345000000d, "123456789012345000000")]
    [Arguments(1E+21, "1E+21")]
    [Arguments(1E-5, "0.00001")]
    [Arguments(1.5E-9, "0.0000000015")]
    [Arguments(1.23456789012345E-5, "0.0000123456789012345")]
    [Arguments(1E-19, "0.0000000000000000001")]
    [Arguments(-1.5E-18, "-0.0000000000000000015")]
    [Arguments(1E-20, "1E-20")]
    [Arguments(1.5E-300, "1.5E-300")]
    public async Task NumbersInTheFormulaBar(double number, string expected) =>
        await Assert.That(FormulaCoercion.NumberInputText(number)).IsEqualTo(expected);
}
