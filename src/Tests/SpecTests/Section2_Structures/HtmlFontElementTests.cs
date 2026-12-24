/// <summary>
/// What a <c>&lt;font&gt;</c>, a <c>&lt;big&gt;</c> and a <c>&lt;small&gt;</c> set their text at. A size of 1 stood at
/// 8pt and one of 4 at 14, one relative to the text's was read as one of the seven, and <c>&lt;big&gt;</c> as nothing.
/// What each case expects is what Word 16 makes of the same markup (2026-12-24, docs/html-import.md) but where a
/// comment says otherwise.
/// </summary>
public class HtmlFontElementTests
{
    static RunProperties Look(string html) =>
        HtmlParser.Parse(html).Paragraphs().Runs().First(_ => _.Text == "x").Properties;

    static double Sized(string size) =>
        Look($"<p><font size=\"{size}\">x</font></p>").FontSizePoints;

    [Test]
    [Arguments("1", 7.5)]
    [Arguments("2", 10)]
    [Arguments("3", 12)]
    [Arguments("4", 13.5)]
    [Arguments("5", 18)]
    [Arguments("6", 24)]
    [Arguments("7", 36)]
    [Arguments("0", 7.5)]
    [Arguments("8", 36)]
    [Arguments("100", 36)]
    [Arguments("4.9", 13.5)]
    [Arguments(" 5 ", 18)]
    public async Task ASize_IsOneOfSeven(string size, double expected) =>
        await Assert.That(Sized(size)).IsEqualTo(expected);

    [Test]
    [Arguments("+1", 13.5)]
    [Arguments("+2", 18)]
    [Arguments("+3", 24)]
    [Arguments("+4", 36)]
    [Arguments("+5", 36)]
    [Arguments("+0", 12)]
    [Arguments("-0", 12)]
    [Arguments("-1", 10)]
    [Arguments("-2", 7.5)]
    [Arguments("-3", 7.5)]
    [Arguments("+2147483647", 36)]
    [Arguments("-2147483647", 7.5)]
    public async Task ASignedSize_IsFromTheThird(string size, double expected) =>
        await Assert.That(Sized(size)).IsEqualTo(expected);

    // It is from the third wherever it stands, not from the size around it.
    [Test]
    [Arguments("<p style=\"font-size:24pt\"><font size=\"+1\">x</font></p>", 13.5)]
    [Arguments("<p style=\"font-size:24pt\"><font size=\"3\">x</font></p>", 12)]
    [Arguments("<p><font size=\"5\">a<font size=\"-1\">x</font></font></p>", 10)]
    [Arguments("<h1><font size=\"+1\">x</font></h1>", 13.5)]
    [Arguments("<font size=\"4\">x</font>", 13.5)]
    [Arguments("<p><font size=\"4\" style=\"font-size:40pt\">x</font></p>", 40)]
    public async Task ASizesPlace_ChangesNothing(string html, double expected) =>
        await Assert.That(Look(html).FontSizePoints).IsEqualTo(expected);

    // HTML reads the number a size begins with, as every browser does; Word takes no notice of one with anything but
    // white space or a fraction after it.
    [Test]
    [Arguments("5px", 18)]
    [Arguments("junk", 12)]
    [Arguments("", 12)]
    [Arguments("+", 12)]
    public async Task WhatIsNoSize_ChangesNothing(string size, double expected) =>
        await Assert.That(Sized(size)).IsEqualTo(expected);

    [Test]
    [Arguments("<p><big>x</big></p>", 13.5)]
    [Arguments("<p><big><big>x</big></big></p>", 18)]
    [Arguments("<p style=\"font-size:24pt\"><big>x</big></p>", 36)]
    [Arguments("<p><small>x</small></p>", 10)]
    [Arguments("<p><small><small>x</small></small></p>", 7.5)]
    [Arguments("<p style=\"font-size:24pt\"><small>x</small></p>", 18)]
    [Arguments("<p style=\"font-size:30pt\"><small>x</small></p>", 24)]
    [Arguments("<p><big style=\"font-size:40pt\">x</big></p>", 40)]
    public async Task BigAndSmall_AreTheNextSize(string html, double expected) =>
        await Assert.That(Look(html).FontSizePoints).IsEqualTo(expected);

    [Test]
    [Arguments("Arial, Helvetica", "Arial")]
    [Arguments("'Courier New', monospace", "Courier New")]
    [Arguments("monospace", "Courier New")]
    [Arguments("", "Times New Roman")]
    public async Task AFace_IsTheFirstOfItsList(string face, string expected) =>
        await Assert.That(Look($"<p><font face=\"{face}\">x</font></p>").FontFamily).IsEqualTo(expected);

    [Test]
    [Arguments("red", "FF0000")]
    [Arguments("#336699", "336699")]
    [Arguments("336699", "336699")]
    [Arguments("junk", "0000FF")]
    public async Task AColour_NeedsNoHash(string color, string expected) =>
        await Assert.That(Look($"<p style=\"color:blue\"><font color=\"{color}\">x</font></p>").ColorHex).IsEqualTo(expected);
}
