public partial class FormulaResultTests
{
    // Between two places SMALL takes the one before and LARGE the one after, and under 1 there is none.
    [Test]
    [Arguments("SMALL(E1:E7,0.5)", "#NUM!")]
    [Arguments("SMALL(E1:E7,1)", "10")]
    [Arguments("SMALL(E1:E7,1.1)", "10")]
    [Arguments("SMALL(E1:E7,1.9)", "10")]
    [Arguments("SMALL(E1:E7,2)", "20")]
    [Arguments("SMALL(E1:E7,6.9)", "50")]
    [Arguments("SMALL(E1:E7,7)", "70")]
    [Arguments("SMALL(E1:E7,7.1)", "#NUM!")]
    [Arguments("SMALL({3,1,2},1.5)", "1")]
    [Arguments("SMALL(F1:F7,1)", "#NUM!")]
    [Arguments("LARGE(E1:E7,0.5)", "#NUM!")]
    [Arguments("LARGE(E1:E7,0.99999999999)", "#NUM!")]
    [Arguments("LARGE(E1:E7,1)", "70")]
    [Arguments("LARGE(E1:E7,1.1)", "50")]
    [Arguments("LARGE(E1:E7,1.9)", "50")]
    [Arguments("LARGE(E1:E7,2.1)", "30")]
    [Arguments("LARGE(E1:E7,6.1)", "10")]
    [Arguments("LARGE(E1:E7,7.1)", "#NUM!")]
    [Arguments("LARGE({3,1,2},1.5)", "2")]
    public async Task Kth(string formula, string expected) =>
        await Assert.That(Result(
                formula,
                [
                    ("E1", 10),
                    ("E2", 20),
                    ("E3", 30),
                    ("E4", 30),
                    ("E5", 30),
                    ("E6", 50),
                    ("E7", 70)
                ]))
            .IsEqualTo(expected);
}
