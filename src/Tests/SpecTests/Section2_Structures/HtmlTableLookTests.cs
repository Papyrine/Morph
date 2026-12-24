/// <summary>
/// What a table, a group of its rows, a row and a cell say of the text in them, which only a cell's own size and look
/// reached. What each case expects is what Word 16 makes of the same markup (2026-12-24, docs/html-import.md), in a
/// document whose Normal is 16pt red Calibri.
/// </summary>
public class HtmlTableLookTests
{
    static HtmlTextDefaults Document { get; } = MakeDocument();

    static HtmlTextDefaults MakeDocument()
    {
        var normal = new RunProperties
        {
            FontFamily = "Calibri",
            FontSizePoints = 16,
            ColorHex = "C00000"
        };
        return new()
        {
            Text = new()
            {
                FontFamily = "Times New Roman",
                FontSizePoints = 12
            },
            Normal = normal,
            Cell = normal
        };
    }

    static IEnumerable<ParagraphElement> Paragraphs(IEnumerable<DocumentElement> elements)
    {
        foreach (var element in elements)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    yield return paragraph;
                    break;

                case TableElement table:
                    foreach (var paragraph in Paragraphs(table.Rows.SelectMany(_ => _.Cells).SelectMany(_ => _.Content)))
                    {
                        yield return paragraph;
                    }

                    break;
            }
        }
    }

    // Each run of every cell as its text, face, size, colour and emphasis.
    static string Looks(string html) =>
        string.Join(' ', Paragraphs(HtmlParser.Parse(html, Document)).SelectMany(_ => _.Runs).Select(Look));

    static string Look(Run run)
    {
        var properties = run.Properties;
        var emphasis = string.Concat(
            properties.Bold ? "b" : "",
            properties.Italic ? "i" : "",
            properties.Underline ? "u" : "",
            properties.Strikethrough ? "s" : "");
        var face = properties.FontFamily == "Times New Roman" ? "TNR" : properties.FontFamily;
        return string.Create(
            CultureInfo.InvariantCulture,
            $"{run.Text}:{face}/{properties.FontSizePoints:0.##}/{properties.ColorHex ?? "auto"}/{emphasis}");
    }

    const string everything = "font-size:30pt;color:blue;font-family:Arial;font-weight:bold;font-style:italic;text-decoration:underline";
    const string content = "c<p>p</p><h1>h</h1><ul><li>i</li></ul>";

    // A heading keeps its own size, and everything else is taken by all that is in the cell.
    [Test]
    [Arguments($"<table style=\"{everything}\"><tr><td>{content}</td></tr></table>")]
    [Arguments($"<table><tbody style=\"{everything}\"><tr><td>{content}</td></tr></tbody></table>")]
    [Arguments($"<table><tr style=\"{everything}\"><td>{content}</td></tr></table>")]
    [Arguments($"<table><tr><td style=\"{everything}\">{content}</td></tr></table>")]
    public async Task EveryPartsLook_IsItsText(string html) =>
        await Assert.That(Looks(html)).IsEqualTo("c:Arial/30/0000FF/biu p:Arial/30/0000FF/biu h:Arial/24/0000FF/biu i:Arial/30/0000FF/biu");

    [Test]
    public async Task APartWithNoLook_LeavesNormals() =>
        await Assert.That(Looks($"<table><tr><td>{content}</td></tr></table>"))
            .IsEqualTo("c:Calibri/16/C00000/ p:TNR/12/auto/ h:TNR/24/auto/b i:Calibri/16/C00000/");

    // The size of HTML's text is 12pt whatever Normal's is, and each part's is of the one around it.
    [Test]
    [Arguments("<table style=\"font-size:200%\"><tr style=\"font-size:200%\"><td style=\"font-size:50%\">c<p>p</p></td><td>d</td></tr></table>", "c:Calibri/24/C00000/ p:TNR/24/auto/ d:Calibri/48/C00000/")]
    [Arguments("<table style=\"font-size:2em\"><tr><td>c<p>p</p><p style=\"font-size:2em\">q</p></td></tr></table>", "c:Calibri/24/C00000/ p:TNR/24/auto/ q:TNR/48/auto/")]
    [Arguments("<table><tr><td>c<span style=\"font-size:200%\">d</span></td></tr></table>", "c:Calibri/16/C00000/ d:Calibri/24/C00000/")]
    [Arguments("<table style=\"font-size:30pt\"><tr><td>c<span style=\"font-size:50%\">d</span></td></tr></table>", "c:Calibri/30/C00000/ d:Calibri/15/C00000/")]
    [Arguments("<table style=\"font:italic bold 30pt Arial\"><tr><td>c<p>p</p></td></tr></table>", "c:Arial/30/C00000/bi p:Arial/30/auto/bi")]
    public async Task APartsSize_IsOfTheOneAroundIt(string html, string expected) =>
        await Assert.That(Looks(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<table style=\"color:blue\"><tr style=\"color:green\"><td>c</td><td style=\"color:red\">d</td></tr><tr><td>e</td></tr></table>", "c:Calibri/16/008000/ d:Calibri/16/FF0000/ e:Calibri/16/0000FF/")]
    [Arguments("<table style=\"color:blue\"><tr><td style=\"color:junk\">c</td></tr></table>", "c:Calibri/16/0000FF/")]
    [Arguments("<table style=\"font-weight:bold\"><tr><td>c</td><td style=\"font-weight:normal\">d</td></tr></table>", "c:Calibri/16/C00000/b d:Calibri/16/C00000/")]
    [Arguments("<table style=\"color:blue\"><tr><td>c<a href=\"http://a.b/\">l</a></td></tr></table>", "c:Calibri/16/0000FF/ l:Calibri/16/0000FF/u")]
    [Arguments("<table><thead style=\"color:blue\"><tr><th>h</th></tr></thead><tbody><tr><td>c</td></tr></tbody></table>", "h:Calibri/16/0000FF/b c:Calibri/16/C00000/")]
    [Arguments("<table style=\"font-size:30pt;font-family:Arial\"><tr><td><pre>q</pre><address>a</address></td></tr></table>", "q:Courier New/10/auto/ a:Arial/30/auto/i")]
    public async Task TheNearestPart_IsTheOneThatCounts(string html, string expected) =>
        await Assert.That(Looks(html)).IsEqualTo(expected);

    // Nothing around the table reaches it, the cell of the table it stands in included.
    [Test]
    [Arguments("<div style=\"font-size:30pt;color:blue\"><table style=\"color:green\"><tr><td>c<p>p</p></td></tr></table></div>", "c:Calibri/16/008000/ p:TNR/12/008000/")]
    [Arguments("<b><table><tr><td>c</td></tr></table></b>", "c:Calibri/16/C00000/")]
    [Arguments("<font color=\"blue\" size=\"7\"><table><tr><td>c</td></tr></table></font>", "c:Calibri/16/C00000/")]
    [Arguments("<table style=\"font-size:30pt\"><tr><td>c<table><tr><td>in<p>p</p></td></tr></table></td></tr></table>", "c:Calibri/30/C00000/ in:Calibri/16/C00000/ p:TNR/12/auto/")]
    public async Task WhatIsAroundATable_IsNotItsLook(string html, string expected) =>
        await Assert.That(Looks(html)).IsEqualTo(expected);

    static string Alignments(string html) =>
        string.Join(' ', Paragraphs(HtmlParser.Parse(html, Document)).Select(_ => $"{_.Runs.Text()}:{_.Properties.Alignment}"));

    [Test]
    [Arguments("<table style=\"text-align:right\"><tr><td>c<p>p</p></td><td align=\"center\">d</td></tr></table>", "c:Right p:Right d:Center")]
    [Arguments("<table><tbody align=\"right\"><tr><td>c</td></tr></tbody></table>", "c:Right")]
    [Arguments("<table align=\"right\"><tr><td>c</td></tr></table>", "c:Left")]
    // A header cell is centred whatever is around it, and a caption as well.
    [Arguments("<table style=\"text-align:right\"><caption>a</caption><tr><th>h</th><th style=\"text-align:left\">i</th></tr></table>", "a:Center h:Center i:Left")]
    [Arguments("<table><tr align=\"right\"><th>h</th><th align=\"right\">i</th></tr></table>", "h:Center i:Right")]
    public async Task ThePlaceOfTheText_IsTheNearestParts(string html, string expected) =>
        await Assert.That(Alignments(html)).IsEqualTo(expected);

    [Test]
    [Arguments("<table style=\"font-weight:normal\"><tr><th>h</th></tr></table>", "h:Calibri/16/C00000/b")]
    [Arguments("<table><tr><th style=\"font-weight:normal\">h</th></tr></table>", "h:Calibri/16/C00000/")]
    [Arguments("<table style=\"color:blue;font-size:30pt\"><caption>a</caption><tr><th>h</th></tr></table>", "a:Calibri/30/0000FF/ h:Calibri/30/0000FF/b")]
    public async Task AHeaderCell_IsBoldUnlessItSaysNot(string html, string expected) =>
        await Assert.That(Looks(html)).IsEqualTo(expected);

    static string Lines(string html) =>
        string.Join(
            ' ',
            Paragraphs(HtmlParser.Parse(html, Document)).Select(_ =>
                string.Create(CultureInfo.InvariantCulture, $"{_.Runs.Text()}:{_.Properties.FirstLineIndentPoints:0.##}/{_.Properties.LineSpacingPoints:0.##}")));

    // A list's items stand where their markers put them.
    [Test]
    [Arguments("<table style=\"text-indent:40pt\"><tr><td>c<p>p</p></td></tr></table>", "c:40/0 p:40/0")]
    [Arguments("<table><tr><td style=\"text-indent:40pt\">c<p>p</p></td></tr></table>", "c:40/0 p:40/0")]
    [Arguments("<div style=\"text-indent:40pt\">d<p>p</p><p style=\"text-indent:10pt\">q</p></div>", "d:40/0 p:40/0 q:10/0")]
    [Arguments("<table style=\"line-height:40pt;font-size:30pt\"><tr><td>c</td></tr></table>", "c:0/40")]
    public async Task TheLinesOfTheText_AreTheNearestParts(string html, string expected) =>
        await Assert.That(Lines(html)).IsEqualTo(expected);

    [Test]
    public async Task ATextIndent_IsNotAListItems()
    {
        var plain = HtmlParser.Parse("<ul><li>i</li></ul>", Document).Paragraph();
        var item = HtmlParser.Parse("<div style=\"text-indent:40pt\"><ul><li>i</li></ul></div>", Document).Paragraph();
        await Assert.That(item.Properties).IsEqualTo(plain.Properties);
    }

    [Test]
    public async Task WhiteSpace_IsKeptWhereTheTableSaysSo() =>
        await Assert.That(Looks("<table style=\"white-space:pre\"><tr><td>a   b</td></tr></table>")).IsEqualTo("a   b:Calibri/16/C00000/");

    // Text above and below the line is of the text's own size, at the share it is drawn at.
    [Test]
    [Arguments("<p>a<sup>b</sup><sup style=\"font-size:200%\">c</sup></p>", "a:TNR/12/auto/ b:TNR/8.4/auto/ c:TNR/16.8/auto/")]
    [Arguments("a<sup>b</sup><sup style=\"font-size:200%\">c</sup>", "a:Calibri/16/C00000/ b:Calibri/11.2/C00000/ c:Calibri/16.8/C00000/")]
    [Arguments("<p><sup>b<span style=\"font-size:20pt\">c</span></sup></p>", "b:TNR/8.4/auto/ c:TNR/14/auto/")]
    public async Task RaisedText_IsAShareOfItsSize(string html, string expected) =>
        await Assert.That(Looks(html)).IsEqualTo(expected);

    // In loose text, as in a cell, a size in percent is of 12pt.
    [Test]
    public async Task LooseTextsSize_IsOfHtmlsOwn() =>
        await Assert.That(Looks("a<span style=\"font-size:200%\">b</span><div style=\"font-size:2em\">c<p>d</p></div>"))
            .IsEqualTo("a:Calibri/16/C00000/ b:Calibri/24/C00000/ c:Calibri/24/C00000/ d:TNR/24/auto/");
}
