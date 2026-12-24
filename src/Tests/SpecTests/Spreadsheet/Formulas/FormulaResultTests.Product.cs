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

    // As many cells are not enough: the ranges have to be as high and as wide as one another.
    [Test]
    [Arguments("SUMPRODUCT(A1:A4,A1:A4)", "30")]
    [Arguments("SUMPRODUCT(A1:A4,A1:D1)", "#VALUE!")]
    [Arguments("SUMPRODUCT(A1:D1,A1:A4)", "#VALUE!")]
    [Arguments("SUMPRODUCT(--(A1:A4>1),A1:D1)", "#VALUE!")]
    [Arguments("SUMPRODUCT(A1:B2,A1:D1)", "#VALUE!")]
    [Arguments("SUMPRODUCT(A1:B2,A1:B2)", "30")]
    public async Task SumProductOfOtherShapes(string formula, string expected) =>
        await Assert.That(Result(
                formula,
                [
                    ("A1", 1),
                    ("A2", 2),
                    ("A3", 3),
                    ("A4", 4),
                    ("B1", 5),
                    ("C1", 6),
                    ("D1", 7)
                ]))
            .IsEqualTo(expected);
}
