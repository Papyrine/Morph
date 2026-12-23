public partial class FormulaResultTests
{
    // Of no numbers at all the product is 0, not the 1 an empty product is in arithmetic.
    [Test]
    [Arguments("PRODUCT(B1:B2)", "0")]
    [Arguments("PRODUCT(D1:D5)", "0")]
    [Arguments("PRODUCT(D1)", "0")]
    [Arguments("PRODUCT(C1)", "0")]
    [Arguments("PRODUCT(B1:B2,D1:D2)", "0")]
    [Arguments("PRODUCT(B1:B2,3)", "3")]
    [Arguments("PRODUCT(B1:B2,A1:A2)", "12")]
    [Arguments("PRODUCT(TRUE)", "1")]
    [Arguments("SUBTOTAL(6,B1:B2)", "0")]
    [Arguments("SUBTOTAL(6,A1:B2)", "12")]
    public async Task Product(string formula, string expected) =>
        await Assert.That(Result(
                formula,
                [
                    ("A1", 3),
                    ("A2", 4),
                    ("B1", "one"),
                    ("B2", "two"),
                    ("C1", true)
                ]))
            .IsEqualTo(expected);
}
