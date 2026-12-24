/// <summary>
/// A list level's counter in its <c>w:numFmt</c> (ECMA-376 17.18.59). Only roman and letters were
/// written as such; every other format came out as plain decimal, so a "01." list read "1." and a
/// Hebrew one read in Western digits, on the pages and in every export.
/// </summary>
public class ListNumberFormatTests
{
    [Test]
    [Arguments("decimal", 7, "7")]
    [Arguments("decimalZero", 7, "07")]
    [Arguments("decimalZero", 12, "12")]
    [Arguments("ordinal", 1, "1st")]
    [Arguments("ordinal", 12, "12th")]
    [Arguments("ordinal", 23, "23rd")]
    [Arguments("cardinalText", 21, "Twenty-one")]
    [Arguments("cardinalText", 105, "One hundred and five")]
    [Arguments("ordinalText", 3, "Third")]
    [Arguments("ordinalText", 40, "Fortieth")]
    [Arguments("ordinalText", 21, "Twenty-first")]
    [Arguments("decimalEnclosedCircle", 3, "③")]
    [Arguments("decimalEnclosedCircle", 21, "21")]
    [Arguments("decimalFullWidth", 12, "１２")]
    [Arguments("hebrew1", 1, "א")]
    [Arguments("hebrew1", 15, "טו")]
    [Arguments("hebrew1", 16, "טז")]
    [Arguments("hebrew1", 123, "קכג")]
    [Arguments("hebrew2", 23, "אא")]
    [Arguments("arabicAlpha", 3, "ت")]
    [Arguments("arabicAbjad", 3, "ج")]
    [Arguments("aiueoFullWidth", 2, "イ")]
    [Arguments("irohaFullWidth", 3, "ハ")]
    [Arguments("chicago", 2, "†")]
    [Arguments("chicago", 5, "**")]
    [Arguments("none", 4, "")]
    [Arguments("upperRoman", 4, "IV")]
    [Arguments("upperRoman", 4000, "MMMM")]
    [Arguments("lowerRoman", 4000, "mmmm")]
    [Arguments("lowerLetter", 2, "b")]
    [Arguments("lowerLetter", 28, "bb")]
    [Arguments("upperLetter", 53, "AAA")]
    public async Task TheCounter_IsWrittenInItsFormat(string format, int number, string expected) =>
        await Assert.That(NumberingParser.FormatNumber(number, new(format))).IsEqualTo(expected);
}
