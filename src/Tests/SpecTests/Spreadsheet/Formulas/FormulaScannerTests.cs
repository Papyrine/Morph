/// <summary>
/// What <see cref="FormulaScanner"/> takes for a number, a name or a reference, held to the regular expressions
/// it says the same as, and what <see cref="FormulaReference"/> then makes of it.
/// </summary>
public class FormulaScannerTests
{
    const string cell = @"\$?[A-Za-z]{1,3}\$?[0-9]{1,7}";
    const string column = @"\$?[A-Za-z]{1,3}";
    const string row = @"\$?[0-9]{1,7}";
    const string end = @"(?![\p{L}\p{N}_.\\?(\[!])";
    const string endAfterSheet = @"(?![\p{L}\p{N}_.\\?(\[])";

    static readonly (string Name, Regex Expected, Func<string, int> Length)[] scans =
    [
        ("number", new(@"\A([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?"), _ => FormulaScanner.Number(_, 0)),
        ("name", new(@"\A[\p{L}_\\][\p{L}\p{N}_.\\?]*"), _ => FormulaScanner.Name(_, 0)),
        ("cells", new($@"\A{cell}(:{cell})?{end}"), _ => FormulaScanner.Cells(_, 0)),
        ("columns", new($@"\A{column}:{column}{end}"), _ => FormulaScanner.Columns(_, 0)),
        ("rows", new($@"\A{row}:{row}{end}"), _ => FormulaScanner.Rows(_, 0)),
        ("after a sheet", new($@"\A({cell}(:{cell})?|{column}:{column}|{row}:{row}|(?i:#REF!)){endAfterSheet}"), _ => FormulaScanner.AfterSheet(_, 0))
    ];

    static readonly string[] pieces =
    [
        "A", "b", "ABC", "ABCD", "e", "E", "LOG", "_", "\\", "?", "é", "漢", "Ⅷ", "½", "\u0663", "\uD83D\uDE00",
        "0", "1", "12", "1234567", "12345678", ".", "$", "$", ":", ":", "!", "(", "[", "+", "-", " ", "#REF!", "#ref!", "#"
    ];

    // Put together at random, the same each time, after all there are of up to three.
    static IEnumerable<string> Texts()
    {
        foreach (var first in pieces)
        {
            yield return first;
            foreach (var second in pieces)
            {
                yield return first + second;
                foreach (var third in pieces)
                {
                    yield return first + second + third;
                }
            }
        }

        var random = new Random(1);
        for (var count = 0; count < 50_000; count++)
        {
            yield return string.Concat(Enumerable.Range(0, random.Next(4, 10)).Select(_ => pieces[random.Next(pieces.Length)]));
        }
    }

    [Test]
    public async Task WhatIsTaken_IsWhatTheExpressionsTake()
    {
        var wrong = new List<string>();
        foreach (var text in Texts())
        {
            foreach (var (name, expected, length) in scans)
            {
                var taken = length(text);
                if (taken != expected.Match(text).Length)
                {
                    wrong.Add($"{name} in {text}: {taken}, not {expected.Match(text).Length}");
                }
            }
        }

        await Assert.That(wrong).IsEmpty();
    }

    [Test]
    [Arguments("B2")]
    [Arguments("$B$2")]
    [Arguments("B$2")]
    [Arguments("XFD1048576")]
    [Arguments("$A1:C$9")]
    [Arguments("A:$C")]
    [Arguments("3:$5")]
    [Arguments("#REF!")]
    public async Task AReference_IsWrittenAsItWasRead(string text) =>
        await Assert.That(FormulaReference.Parse(null, text)?.Write()).IsEqualTo(text);

    [Test]
    [Arguments("")]
    [Arguments("$")]
    [Arguments("A")]
    [Arguments("1")]
    [Arguments("A0")]
    [Arguments("A1048577")]
    [Arguments("A00000001")]
    [Arguments("XFE1")]
    [Arguments("$$A1")]
    [Arguments("A$$1")]
    [Arguments("A1$")]
    [Arguments("A-1")]
    [Arguments("A 1")]
    [Arguments("A1:")]
    [Arguments(":A1")]
    [Arguments("A1:B")]
    [Arguments("A:1")]
    [Arguments("A1:B2:C3")]
    [Arguments("0:5")]
    public async Task WhatNoSheetHas_IsNoReference(string text) =>
        await Assert.That(FormulaReference.Parse(null, text)).IsNull();

    // The digits of another script are digits to \d and not to double.Parse, which threw what nothing caught.
    [Test]
    [Arguments("1\u0663")]
    [Arguments("1.\u0663")]
    [Arguments("1\uFF12")]
    public async Task ANumberWithDigitsOfAnotherScript_CannotBeRead(string formula) =>
        await Assert.That(() => FormulaParser.Parse(formula)).Throws<FormulaSyntaxException>();
}
