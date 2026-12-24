/// <summary>
/// Numbers in letters and in Roman numerals. The expectations are Word 16's list numbers and PowerPoint 16's
/// automatic numbers, which agree at every one of these (2026-12-24). Word's lists went from "aa" to "ab" here,
/// and both kinds of number went over to figures past 3,999.
/// </summary>
public class NumeralsTests
{
    [Test]
    [Arguments(1, "A")]
    [Arguments(26, "Z")]
    [Arguments(27, "AA")]
    [Arguments(28, "BB")]
    [Arguments(52, "ZZ")]
    [Arguments(53, "AAA")]
    [Arguments(78, "ZZZ")]
    [Arguments(79, "AAAA")]
    [Arguments(780, "ZZZZZZZZZZZZZZZZZZZZZZZZZZZZZZ")]
    [Arguments(781, "A")]
    [Arguments(807, "AA")]
    [Arguments(1000, "LLLLLLLLL")]
    [Arguments(3999, "UUUU")]
    [Arguments(32767, "G")]
    [Arguments(0, "0")]
    public async Task ALetter_IsRepeatedEachTimeTheAlphabetRunsOut(int number, string expected) =>
        await Assert.That(Numerals.Letters(number)).IsEqualTo(expected);

    [Test]
    [Arguments(4, "IV")]
    [Arguments(3999, "MMMCMXCIX")]
    [Arguments(4000, "MMMM")]
    [Arguments(4999, "MMMMCMXCIX")]
    [Arguments(5000, "MMMMM")]
    [Arguments(32767, "MMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMDCCLXVII")]
    [Arguments(0, "0")]
    [Arguments(int.MaxValue, "2147483647")]
    public async Task ARomanNumeral_HasAnMForEveryThousand(int number, string expected) =>
        await Assert.That(Numerals.Roman(number)).IsEqualTo(expected);

    [Test]
    public async Task TheLetters_AreReadBack()
    {
        for (var number = 1; number <= 780; number++)
        {
            var letters = Numerals.Letters(number);
            await Assert.That(Numerals.LettersValue(letters)).IsEqualTo(number);
            await Assert.That(Numerals.LettersValue(letters.ToLowerInvariant())).IsEqualTo(number);
        }
    }

    [Test]
    [Arguments("")]
    [Arguments("ab")]
    [Arguments("Appendix")]
    [Arguments("..")]
    [Arguments("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")]
    public async Task WhatNoNumberIsWrittenAs_IsNotRead(string letters) =>
        await Assert.That(Numerals.LettersValue(letters)).IsNull();

    // A page number and a list's are counted alike.
    [Test]
    [Arguments(28, "alphabetic", "bb")]
    [Arguments(28, "Alphabetic", "BB")]
    [Arguments(4000, "roman", "mmmm")]
    [Arguments(4000, "ROMAN", "MMMM")]
    public async Task APageNumber_IsCountedTheSameWay(int number, string format, string expected) =>
        await Assert.That(PageNumberFormatting.Format(number, format)).IsEqualTo(expected);
}
