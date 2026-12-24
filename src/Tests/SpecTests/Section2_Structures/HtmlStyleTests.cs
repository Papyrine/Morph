/// <summary>
/// What the declarations of an element's <c>style</c> come to: which of two counts, what is no value, and the
/// shorthands. What each case expects is what Word 16 makes of the same markup (2026-12-24, docs/html-import.md) but
/// where a comment says otherwise.
/// </summary>
public class HtmlStyleTests
{
    static ParagraphElement Styled(string style, string tag = "p") =>
        HtmlParser.Parse($"<{tag} style=\"{style}\">x</{tag}>").Paragraph();

    // A run's look as its size, its family, and b, i, u, s and c for bold, italic, underlined, struck and small caps.
    static string Look(RunProperties properties)
    {
        var look = $"{properties.FontSizePoints:0.##} {properties.FontFamily}";
        foreach (var (letter, isSet) in new[]
                 {
                     ("b", properties.Bold),
                     ("i", properties.Italic),
                     ("u", properties.Underline),
                     ("s", properties.Strikethrough),
                     ("c", properties.SmallCaps)
                 })
        {
            look += isSet ? $" {letter}" : "";
        }

        return look;
    }

    static string Look(string style, string tag = "p") =>
        Look(Styled(style, tag).Runs[0].Properties);

    [Test]
    [Arguments("font:30pt Arial", "30 Arial")]
    [Arguments("font:italic 30pt Arial", "30 Arial i")]
    [Arguments("font:oblique 30pt Arial", "30 Arial i")]
    [Arguments("font:bold italic 40px/60px 'Courier New', monospace", "30 Courier New b i")]
    [Arguments("font:small-caps 700 30pt Arial", "30 Arial b c")]
    [Arguments("font:600 30pt Arial", "30 Arial b")]
    [Arguments("font:500 30pt Arial", "30 Arial")]
    [Arguments("font:normal normal bold 30pt Arial", "30 Arial b")]
    [Arguments("font:x-large Arial", "24 Arial")]
    [Arguments("font:2em Arial", "24 Arial")]
    [Arguments("font:200% Arial", "24 Arial")]
    [Arguments("font:30pt Arial Black", "30 Arial Black")]
    [Arguments("font:30pt", "30 Times New Roman")]
    [Arguments("font:bold 30pt", "30 Times New Roman b")]
    [Arguments("font:italic", "12 Times New Roman i")]
    [Arguments("font:30pt Arial;font-weight:bold;font-size:40pt", "40 Arial b")]
    [Arguments("font:30pt Arial !important;font-size:40pt", "30 Arial")]
    public async Task TheFontShorthand_IsTakenApart(string style, string expected) =>
        await Assert.That(Look(style)).IsEqualTo(expected);

    // A browser puts back what the shorthand leaves out, and Word leaves it as it was.
    [Test]
    public async Task TheFontShorthand_LeavesWhatItDoesNotName()
    {
        await Assert.That(Look("font-weight:bold;font-style:italic;font:30pt Arial")).IsEqualTo("30 Arial b i");
        await Assert.That(Look("font:30pt Arial", "h1")).IsEqualTo("30 Arial b");
        await Assert.That(Look("font:normal 30pt Arial", "h1")).IsEqualTo("30 Arial b");
        await Assert.That(Styled("line-height:60pt;font:30pt Arial").Properties.LineSpacingPoints).IsEqualTo(60);
    }

    [Test]
    [Arguments("font:Arial 30pt")]
    [Arguments("font:Arial")]
    [Arguments("font:bold Arial")]
    [Arguments("font:condensed 30pt Arial")]
    [Arguments("font:30 Arial")]
    [Arguments("font:0 Arial")]
    [Arguments("font:inherit")]
    [Arguments("font:caption")]
    [Arguments("font:")]
    public async Task WhatIsNoFont_ChangesNothing(string style) =>
        await Assert.That(Look(style)).IsEqualTo("12 Times New Roman");

    // Word sets 1.5 on single lines, taking the fraction off as it does in a line-height, and Morph keeps it there.
    [Test]
    [Arguments("font:30pt/200% Arial", 2)]
    [Arguments("font:30pt / 2 Arial", 2)]
    [Arguments("font:30pt/ 2 Arial", 2)]
    [Arguments("font:30pt /2 Arial", 2)]
    [Arguments("font:30pt/1.5 Arial", 1.5)]
    public async Task TheFontShorthand_HasALineHeight(string style, double expected)
    {
        var paragraph = Styled(style);
        await Assert.That(paragraph.Properties.LineSpacingMultiplier).IsEqualTo(expected);
        await Assert.That(Look(paragraph.Runs[0].Properties)).IsEqualTo("30 Arial");
    }

    [Test]
    [Arguments("p", "font:40px/60px Arial")]
    [Arguments("div", "font:40px/60px Arial")]
    [Arguments("h1", "font:40px/60px Arial")]
    [Arguments("pre", "font:40px/60px Arial")]
    public async Task TheFontShorthand_IsReadOnEveryBlock(string tag, string style)
    {
        var paragraph = Styled(style, tag);
        await Assert.That(paragraph.Properties.LineSpacingPoints).IsEqualTo(45);
        await Assert.That(paragraph.Runs[0].Properties.FontSizePoints).IsEqualTo(30);
        await Assert.That(paragraph.Runs[0].Properties.FontFamily).IsEqualTo("Arial");
    }

    [Test]
    [Arguments("<h1 style=\"font-weight:normal\">x</h1>", false)]
    [Arguments("<h1 style=\"font-weight:400\">x</h1>", false)]
    [Arguments("<h1 style=\"font-weight:lighter\">x</h1>", false)]
    [Arguments("<b><span style=\"font-weight:normal\">x</span></b>", false)]
    [Arguments("<p style=\"font-weight:600\">x</p>", true)]
    [Arguments("<p style=\"font-weight:800\">x</p>", true)]
    [Arguments("<p style=\"font-weight:bolder\">x</p>", true)]
    [Arguments("<p style=\"font-weight:500\">x</p>", false)]
    [Arguments("<h1 style=\"font-weight:junk\">x</h1>", true)]
    public async Task AWeight_IsBoldOrNot(string html, bool expected) =>
        await Assert.That(HtmlParser.Parse(html).Paragraph().Runs[0].Properties.Bold).IsEqualTo(expected);

    [Test]
    public async Task AHeaderCell_IsNotBoldWhereItsStyleSaysSo()
    {
        var table = (TableElement) HtmlParser.Parse("<table><tr><th style=\"font-weight:normal\">x</th></tr></table>")[0];
        await Assert.That(table.Rows[0].Cells[0].Content.Paragraph().Runs[0].Properties.Bold).IsFalse();
    }

    [Test]
    [Arguments("<i><span style=\"font-style:normal\">x</span></i>", "12 Times New Roman")]
    [Arguments("<p style=\"font-style:oblique\">x</p>", "12 Times New Roman i")]
    [Arguments("<u><span style=\"text-decoration:none\">x</span></u>", "12 Times New Roman")]
    [Arguments("<s><span style=\"text-decoration:none\">x</span></s>", "12 Times New Roman")]
    [Arguments("<p style=\"text-decoration:underline\"><span style=\"text-decoration:line-through\">x</span></p>", "12 Times New Roman u s")]
    [Arguments("<p style=\"text-decoration:underline line-through\">x</p>", "12 Times New Roman u s")]
    [Arguments("<p style=\"text-decoration:underline;text-decoration:overline\">x</p>", "12 Times New Roman")]
    [Arguments("<p style=\"font-variant:small-caps\"><span style=\"font-variant:normal\">x</span></p>", "12 Times New Roman")]
    public async Task TextIsPlainAgain_WhereItsStyleSaysSo(string html, string expected) =>
        await Assert.That(Look(HtmlParser.Parse(html).Paragraph().Runs[0].Properties)).IsEqualTo(expected);

    // Word takes the first that is installed, which is not known here: the first that is a font's name.
    [Test]
    [Arguments("Georgia, serif", "Georgia")]
    [Arguments("'Courier New', monospace", "Courier New")]
    [Arguments("sans-serif", "Arial")]
    [Arguments("serif", "Times New Roman")]
    [Arguments("MONOSPACE", "Courier New")]
    [Arguments("-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif", "Segoe UI")]
    [Arguments("system-ui, sans-serif", "Arial")]
    [Arguments("inherit", "Times New Roman")]
    [Arguments("Franklin Gothic Medium Condensed", "Franklin Gothic Medium Condensed")]
    public async Task AFamily_IsTheFirstThatIsAFont(string families, string expected) =>
        await Assert.That(Styled($"font-family:{families}").Runs[0].Properties.FontFamily).IsEqualTo(expected);

    [Test]
    [Arguments("background:yellow", "FFFF00")]
    [Arguments("background:#ff0", "FFFF00")]
    [Arguments("background:rgb(255, 255, 0)", "FFFF00")]
    [Arguments("background:yellow url(a.png) no-repeat", "FFFF00")]
    [Arguments("background:url('data:image/png;base64,AA==') #00FF00", "00FF00")]
    [Arguments("background:yellow;background-color:aqua", "00FFFF")]
    [Arguments("background-color:aqua;background:yellow", "FFFF00")]
    [Arguments("background-color:yellow;background:none", "FFFF00")]
    [Arguments("background:none", null)]
    [Arguments("background:junk", null)]
    [Arguments("background:FFFF00", null)]
    [Arguments("background:linear-gradient(red, blue)", null)]
    [Arguments("background:rgba(255,255,0,0.5)", null)]
    [Arguments("background:#FFFF00FF", null)]
    public async Task ABackground_IsShadingBehindTheParagraph(string style, string? expected)
    {
        foreach (var tag in new[] {"p", "h1", "div", "center", "blockquote", "pre"})
        {
            var paragraph = Styled(style, tag);
            await Assert.That(paragraph.Properties.BackgroundColorHex).IsEqualTo(expected);
            await Assert.That(paragraph.Runs[0].Properties.BackgroundColorHex).IsNull();
        }
    }

    [Test]
    public async Task ABackground_IsAnItemsOwnOrItsLists()
    {
        var items = HtmlParser.Parse("<ul style=\"background:yellow\"><li>a</li><li style=\"background:aqua\">b</li></ul>").Paragraphs();
        await Assert.That(string.Join(' ', items.Select(_ => _.Properties.BackgroundColorHex))).IsEqualTo("FFFF00 00FFFF");
    }

    [Test]
    [Arguments("<span style=\"background:yellow\">x</span>", "FFFF00")]
    [Arguments("<b style=\"background:yellow url(a.png)\">x</b>", "FFFF00")]
    [Arguments("<a href=\"y\" style=\"background:lime\">x</a>", "00FF00")]
    [Arguments("<font style=\"background:yellow\">x</font>", "FFFF00")]
    [Arguments("<span style=\"background:yellow\"><i style=\"background:transparent\">x</i></span>", null)]
    [Arguments("<span style=\"background:yellow\"><i style=\"background:none\">x</i></span>", "FFFF00")]
    public async Task ABackground_IsBehindTheTextOfAnInlineElement(string html, string? expected)
    {
        var paragraph = HtmlParser.Parse($"<p>{html}</p>").Paragraph();
        await Assert.That(paragraph.Runs[0].Properties.BackgroundColorHex).IsEqualTo(expected);
        await Assert.That(paragraph.Properties.BackgroundColorHex).IsNull();
    }

    // A value that is none leaves the one before it, and so does one that asks for the element's around.
    [Test]
    [Arguments("color:blue;color:junk", "0000FF")]
    [Arguments("color:blue;color:inherit", "0000FF")]
    [Arguments("color:blue;color:transparent", "0000FF")]
    [Arguments("color:blue;color:#12345", "0000FF")]
    [Arguments("color:blue;color:#12345G", "0000FF")]
    [Arguments("color:blue;color:FF0000", "0000FF")]
    [Arguments("color:red;COLOR:BLUE", "0000FF")]
    [Arguments("color:blue !important;color:red", "0000FF")]
    [Arguments("color:blue ! IMPORTANT;color:red", "0000FF")]
    [Arguments("color:red !important;color:blue !important", "0000FF")]
    [Arguments("color:rgb(300, -5, 0)", "FF0000")]
    [Arguments(";;:red;color;color:blue;", "0000FF")]
    public async Task TheLastValueThatIsOne_Counts(string style, string expected) =>
        await Assert.That(Styled(style).Runs[0].Properties.ColorHex).IsEqualTo(expected);

    static string Lines(CellBorders? borders)
    {
        if (borders == null)
        {
            return "none";
        }

        return string.Join(' ', new[] {borders.Top, borders.Right, borders.Bottom, borders.Left}.Select(_ => _.IsVisible ? $"{_.WidthPoints}/{_.Style}/{_.ColorHex}" : "-"));
    }

    // A border without a style is none: `border:0` had drawn a line.
    [Test]
    [Arguments("border:0")]
    [Arguments("border:1px")]
    [Arguments("border:3pt red")]
    [Arguments("border:none 3pt")]
    [Arguments("border:0 none")]
    [Arguments("border:1px solid junk")]
    [Arguments("border:1px solid;border:0")]
    [Arguments("border-width:3pt;border-color:red")]
    public async Task ABorderWithoutAStyle_IsNone(string style)
    {
        await Assert.That(Lines(Styled(style).Properties.Borders)).IsEqualTo("none");
        var table = (TableElement) HtmlParser.Parse($"<table style=\"{style}\"><tr><td style=\"{style}\">x</td></tr></table>")[0];
        await Assert.That(table.Properties.DefaultBorders!.HasAnyBorder).IsFalse();
        await Assert.That(table.Rows[0].Cells[0].Properties.Borders?.HasAnyBorder ?? false).IsFalse();
    }

    [Test]
    [Arguments("border:solid", "3/Single/000000")]
    [Arguments("border:medium solid red", "3/Single/FF0000")]
    [Arguments("border:thin solid", "0.75/Single/000000")]
    [Arguments("border:thick SOLID", "4.5/Single/000000")]
    [Arguments("border:solid windowtext 1.0pt", "1/Single/000000")]
    [Arguments("border:3pt solid rgb(255, 0, 0)", "3/Single/FF0000")]
    [Arguments("border-style:solid;border-width:6pt;border-color:red", "6/Single/FF0000")]
    [Arguments("border:6pt solid red;border-width:3pt", "3/Single/FF0000")]
    public async Task ABorder_HasAWidthAndAColor(string style, string expected) =>
        await Assert.That(Lines(Styled(style).Properties.Borders)).IsEqualTo($"{expected} {expected} {expected} {expected}");

    [Test]
    [Arguments("border:6pt solid red;border-top:none", "- 6/Single/FF0000 6/Single/FF0000 6/Single/FF0000")]
    [Arguments("border:6pt solid red;border-top-color:blue", "6/Single/0000FF 6/Single/FF0000 6/Single/FF0000 6/Single/FF0000")]
    [Arguments("border-style:solid;border-width:6pt;border-color:red green", "6/Single/FF0000 6/Single/008000 6/Single/FF0000 6/Single/008000")]
    [Arguments("border-left:3pt dotted", "- - - 3/Dotted/000000")]
    public async Task ABorder_IsEachSidesOwn(string style, string expected) =>
        await Assert.That(Lines(Styled(style).Properties.Borders)).IsEqualTo(expected);

    static TableElement Table(string html) =>
        (TableElement) HtmlParser.Parse(html)[0];

    // The sides a cell's style says nothing of keep the table's.
    [Test]
    public async Task ACellsBorder_IsOverTheTablesASideAtATime()
    {
        var ruled = Table("<table border=\"1\"><tr><td style=\"border-bottom:3pt solid red\">x</td><td style=\"border-left:none\">y</td></tr></table>").Rows[0].Cells;
        const string rule = "0.75/Single/B2B2B2";
        await Assert.That(Lines(ruled[0].Properties.Borders)).IsEqualTo($"{rule} {rule} 3/Single/FF0000 {rule}");
        await Assert.That(Lines(ruled[1].Properties.Borders)).IsEqualTo($"{rule} {rule} {rule} -");

        var plain = Table("<table style=\"border-collapse:collapse\"><tr><td style=\"border-bottom:3pt solid red\">x</td></tr></table>").Rows[0].Cells[0].Properties.Borders!;
        await Assert.That(plain.Declared).IsEqualTo(BorderSides.Bottom);
        await Assert.That(Lines(plain)).IsEqualTo("- - 3/Single/FF0000 -");
    }

    [Test]
    public async Task ATablesBorder_IsOverItsAttributeASideAtATime()
    {
        var table = Table("<table border=\"1\" style=\"border:3pt solid red;border-bottom:none\"><tr><td>x</td></tr></table>");
        await Assert.That(Lines(table.Properties.DefaultBorders)).IsEqualTo("3/Single/FF0000 3/Single/FF0000 - 3/Single/FF0000");

        var frameless = Table("<table border=\"1\" style=\"border:0\"><tr><td>x</td></tr></table>");
        await Assert.That(frameless.Properties.DefaultBorders!.HasAnyBorder).IsFalse();
        await Assert.That(frameless.Rows[0].Cells[0].Properties.Borders!.HasAnyBorder).IsTrue();
    }

    // `cellpadding` is 0.6pt a pixel.
    [Test]
    [Arguments("padding-left:50pt", "12 12 12 50")]
    [Arguments("padding:30pt;padding-left:50pt", "30 30 30 50")]
    [Arguments("padding-left:50pt;padding:30pt", "30 30 30 30")]
    [Arguments("padding:10pt 20pt 30pt", "10 20 30 20")]
    [Arguments("padding:auto 50pt", "12 12 12 12")]
    public async Task ACellsPadding_IsOverTheTablesASideAtATime(string style, string expected)
    {
        var table = Table($"<table cellpadding=\"20\"><tr><td style=\"{style}\">x</td></tr></table>");
        var padding = table.Rows[0].Cells[0].Properties.Padding ?? table.Properties.DefaultCellPadding!;
        await Assert.That($"{padding.Top} {padding.Right} {padding.Bottom} {padding.Left}").IsEqualTo(expected);
    }

    // Word holds a border off its text by 31pt at the most, and pads nothing that has no border.
    [Test]
    [Arguments("border:1pt solid;padding:20pt", 20)]
    [Arguments("border:1pt solid;padding:50pt", 31)]
    [Arguments("border:1pt solid;padding:5px", 4)]
    [Arguments("padding:20pt", 0)]
    public async Task Padding_HoldsABorderOffTheText(string style, double expected)
    {
        var properties = Styled(style).Properties;
        await Assert.That(properties.BorderTopSpacePoints).IsEqualTo(expected);
        await Assert.That(properties.BorderLeftSpacePoints).IsEqualTo(expected);
    }
}
