public partial class FormulaResultTests
{
    static readonly (string, object)[] mixed =
    [
        ("G1", "5"),
        ("G2", 5),
        ("G3", "=\"\""),
        ("G5", true),
        ("G6", FormulaError.NotAvailable),
        ("G7", 0),
        ("G8", "abc"),
        ("G9", "0")
    ];

    // A blank cell as the criterion is 0, in a cell or as text. Asked for what is not 5, only the number 5
    // is left out: the text "5", which the criterion 5 matches, counts.
    [Test]
    [Arguments("COUNTIF(G1:G9,H1)", "2")]
    [Arguments("COUNTIF(G4:G4,G4)", "0")]
    [Arguments("COUNTIF(G7:G7,G4)", "1")]
    [Arguments("COUNTIF(G9:G9,G4)", "1")]
    [Arguments("COUNTIF(G3:G3,G4)", "0")]
    [Arguments("COUNTIF(G1:G9,INDEX(H1:H2,1))", "2")]
    [Arguments("COUNTIF(G1:G9,)", "2")]
    [Arguments("COUNTIFS(G1:G9,H1)", "2")]
    [Arguments("SUMPRODUCT(COUNTIF(G1:G9,H1:H2))", "4")]
    [Arguments("AVERAGEIF(G1:G9,H1)", "0")]
    [Arguments("COUNTIF(G1:G9,H1&\"\")", "2")]
    [Arguments("COUNTIF(G1:G9,G3)", "2")]
    [Arguments("COUNTIF(G1:G9,\"\")", "2")]
    [Arguments("COUNTIF(G1:G9,\"=\")", "1")]
    [Arguments("COUNTIF(G1:G9,\"<>\")", "8")]
    [Arguments("COUNTIF(G1:G9,\"<>5\")", "8")]
    [Arguments("COUNTIF(G1:G1,\"<>5\")", "1")]
    [Arguments("COUNTIF(G2:G2,\"<>5\")", "0")]
    [Arguments("COUNTIF(G1:G9,\"<>4\")", "9")]
    [Arguments("COUNTIF(G1:G9,\"<>0\")", "8")]
    [Arguments("COUNTIFS(G1:G9,\"<>5\")", "8")]
    [Arguments("SUMIFS(G1:G2,G1:G2,\"<>5\")", "0")]
    [Arguments("COUNTIF(G1:G9,\"5\")", "2")]
    [Arguments("COUNTIF(G1:G9,5)", "2")]
    [Arguments("COUNTIF(G1:G9,\"$5\")", "2")]
    [Arguments("COUNTIF(G1:G9,0)", "2")]
    [Arguments("COUNTIF(G1:G9,\"<5\")", "1")]
    [Arguments("COUNTIF(G1:G9,\">=5\")", "1")]
    [Arguments("COUNTIF(G1:G9,\"<>abc\")", "8")]
    [Arguments("COUNTIF(G1:G9,\"<>a*\")", "8")]
    [Arguments("COUNTIF(G1:G9,\"<>TRUE\")", "8")]
    [Arguments("COUNTIF(G1:G9,\"<>#N/A\")", "8")]
    // An order with nothing to come before or after matches nothing.
    [Arguments("COUNTIF(G1:G9,\">\")", "0")]
    [Arguments("COUNTIF(G1:G9,\">=\")", "0")]
    [Arguments("COUNTIF(G1:G9,\"<\")", "0")]
    public async Task Criteria(string formula, string expected) =>
        await Assert.That(Result(formula, mixed)).IsEqualTo(expected);

    // Text is the same as = has it, a letter and its accent written apart included, but not with a line
    // break after it.
    [Test]
    [Arguments("COUNTIF(E1:E6,\"caf\u00E9\")", "3")]
    [Arguments("COUNTIF(E1:E6,\"cafe\u0301\")", "3")]
    [Arguments("COUNTIF(E1:E6,\"cafe\")", "1")]
    [Arguments("COUNTIF(E1:E6,\"AB\")", "1")]
    [Arguments("COUNTIF(E1:E6,\"<>ab\")", "5")]
    [Arguments("COUNTIF(E1:E6,\"ab*\")", "2")]
    public async Task Criteria_Text(string formula, string expected) =>
        await Assert.That(Result(
                formula,
                [
                    ("E1", "caf\u00E9"),
                    ("E2", "CAF\u00C9"),
                    ("E3", "cafe\u0301"),
                    ("E4", "cafe"),
                    ("E5", "ab"),
                    ("E6", "ab\n")
                ]))
            .IsEqualTo(expected);
}
