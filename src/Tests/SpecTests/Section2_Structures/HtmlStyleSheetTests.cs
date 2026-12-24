using System.Net;
using System.Net.Sockets;
using static HtmlLooks;

/// <summary>
/// The <c>&lt;style&gt;</c> elements of a page, which were not read: which elements a rule is of, and which of two that
/// say the same thing counts. What each case expects is what Word 16 makes of the same markup (2026-12-24,
/// docs/html-import.md) but where a comment says otherwise.
/// </summary>
public class HtmlStyleSheetTests
{
    const string blue = "0000FF";
    const string green = "008000";

    static string Page(string sheet, string body) =>
        $"<html><head><style>{sheet}</style></head><body>{body}</body></html>";

    // Each run as its text and colour, those of the text's own left out.
    static string Colours(string html) =>
        string.Join(
            ' ',
            HtmlParser.Parse(html).Paragraphs().Runs().Select(_ => _.Properties.ColorHex is { } color ? $"{_.Text}:{color}" : _.Text));

    [Test]
    [Arguments("<html><head><style>p{color:blue}</style></head><body><p>x</p><div>y</div></body></html>")]
    [Arguments("<style>p{color:blue}</style><p>x</p><div>y</div>")]
    // One in the body is of what stands above it too.
    [Arguments("<p>x</p><div>y</div><style>p{color:blue}</style>")]
    [Arguments("<style type=\"text/css\">p{color:blue}</style><p>x</p><div>y</div>")]
    [Arguments("<style media=\"print\">p{color:blue}</style><p>x</p><div>y</div>")]
    [Arguments("<style media=\"screen\">p{color:blue}</style><p>x</p><div>y</div>")]
    [Arguments("<style>p{color:green}</style><style>p{color:blue}</style><p>x</p><div>y</div>")]
    public async Task ASheet_IsOfTheWholePage(string html) =>
        await Assert.That(Colours(html)).IsEqualTo($"x:{blue} y");

    // Word reads a sheet of any type and for any medium. One that is no CSS, or for a screen of some width, says
    // nothing of a page on paper.
    [Test]
    [Arguments("<style type=\"text/less\">p{color:blue}</style><p>x</p>")]
    [Arguments("<style media=\"only screen and (max-width:480px)\">p{color:blue}</style><p>x</p>")]
    [Arguments("<style media=\"speech\">p{color:blue}</style><p>x</p>")]
    public async Task ASheetOfAnotherKind_IsLeft(string html) =>
        await Assert.That(Colours(html)).IsEqualTo("x");

    const string marked = "<p class=\"Big c\" id=\"One\">x</p><p>y</p><div class=\"box\"><p>z</p><blockquote><p class=\"c\">w</p></blockquote></div>";

    [Test]
    [Arguments("p{color:blue}", $"x:{blue} y:{blue} z:{blue} w:{blue}")]
    [Arguments("P{COLOR:Blue}", $"x:{blue} y:{blue} z:{blue} w:{blue}")]
    [Arguments(".Big{color:blue}", $"x:{blue} y z w")]
    [Arguments(".big{color:blue}", $"x:{blue} y z w")]
    [Arguments("p.big{color:blue} div.c{color:green}", $"x:{blue} y z w")]
    [Arguments("#one{color:blue}", $"x:{blue} y z w")]
    [Arguments("p#one{color:blue} div#one{color:green}", $"x:{blue} y z w")]
    [Arguments("div p{color:blue}", $"x y z:{blue} w:{blue}")]
    [Arguments(".box .c{color:blue}", $"x y z w:{blue}")]
    [Arguments("body blockquote p{color:blue}", $"x y z w:{blue}")]
    [Arguments("div div p{color:blue} blockquote div p{color:green}", "x y z w")]
    [Arguments("p, h1, .d{color:blue}", $"x:{blue} y:{blue} z:{blue} w:{blue}")]
    [Arguments("h1,\n#one\n,.box   p{color:blue}", $"x:{blue} y z:{blue} w:{blue}")]
    [Arguments("html{color:blue}", $"x:{blue} y:{blue} z:{blue} w:{blue}")]
    [Arguments(".nothing{color:blue} nothing{color:blue} #nothing{color:blue}", "x y z w")]
    public async Task ASelector_IsOfWhatItNames(string sheet, string expected) =>
        await Assert.That(Colours(Page(sheet, marked))).IsEqualTo(expected);

    // Word counts an element's first class alone and knows no selector of two names; both are as every browser has them.
    [Test]
    [Arguments(".c{color:blue}", $"x:{blue} y z w:{blue}")]
    [Arguments(".c.big{color:blue}", $"x:{blue} y z w")]
    [Arguments("p.c#one{color:blue}", $"x:{blue} y z w")]
    [Arguments("div.box p.c{color:blue}", $"x y z w:{blue}")]
    public async Task EveryClassOfAnElement_Counts(string sheet, string expected) =>
        await Assert.That(Colours(Page(sheet, marked))).IsEqualTo(expected);

    // A selector Word does not know takes with it the ones that stand beside it.
    [Test]
    [Arguments("*")]
    [Arguments("div > p")]
    [Arguments("h1 + p")]
    [Arguments("h1 ~ p")]
    [Arguments("p[title]")]
    [Arguments("p:first-child")]
    [Arguments("p:nth-child(2)")]
    [Arguments("p:not(.c)")]
    [Arguments(":root")]
    [Arguments("a:focus")]
    [Arguments("p::before")]
    [Arguments("p::first-line")]
    [Arguments("* p")]
    [Arguments("div > ")]
    [Arguments("")]
    [Arguments("p.")]
    [Arguments("p\\:x")]
    public async Task ASelectorNotKnown_LosesItsRule(string selector)
    {
        await Assert.That(Colours(Page($"{selector}{{color:blue}}", "<p title=\"t\">x</p>"))).IsEqualTo("x");
        await Assert.That(Colours(Page($"p,{selector}{{color:blue}}", "<p title=\"t\">x</p>"))).IsEqualTo("x");
    }

    // What nothing on paper is, Word knows, and it takes nothing with it.
    [Test]
    [Arguments("p, a:hover{color:green}", $"x:{green} y:{blue}")]
    [Arguments("p, .c:active, a:visited b{color:green}", $"x:{green} y:{blue}")]
    [Arguments("p, h1:first-letter{color:green}", $"x:{green} y:{blue}")]
    [Arguments("a:hover{color:green} a:visited{color:green}", $"x y:{blue}")]
    [Arguments("a:link{color:green} p:link{color:green}", $"x y:{green}")]
    [Arguments("a{color:green}", $"x y:{green}")]
    [Arguments(":link{color:green}", $"x y:{green}")]
    public async Task ALink_IsOneNotYetFollowed(string sheet, string expected) =>
        await Assert.That(Colours(Page(sheet, "<p>x</p><p><a href=\"http://a.b/\">y</a></p>"))).IsEqualTo(expected);

    [Test]
    [Arguments(".c{color:blue} p{color:green}", "")]
    [Arguments("#i{color:blue} .c{color:green} p{color:red}", "")]
    [Arguments("p.c{color:blue} .c{color:green}", "")]
    [Arguments(".c{color:green} .c{color:blue}", "")]
    [Arguments("div p{color:blue} p{color:green}", "")]
    [Arguments("#i{color:blue} div div div p{color:red} div .c.c{color:red}", "")]
    [Arguments("p{color:green}", "color:blue")]
    [Arguments("#i{color:green}", "color:blue")]
    [Arguments("p{color:blue !important}", "color:green")]
    [Arguments("p{color:blue !IMPORTANT}", "color:green")]
    [Arguments("p{color:blue ! important}", "color:green")]
    [Arguments("p{color:blue !important} #i{color:green}", "")]
    [Arguments("p{color:blue !important; color:green}", "")]
    [Arguments("p{color:green}", "color:blue !important; color:red")]
    [Arguments("#i{color:red !important}", "color:blue !important")]
    [Arguments("p{color:blue} p{color:junk}", "")]
    [Arguments("p{color:blue} .c{color:inherit}", "")]
    public async Task TheClosestRule_IsTheOneThatCounts(string sheet, string style) =>
        await Assert.That(Colours(Page(sheet, $"<div><div><div><p class=\"c\" id=\"i\" style=\"{style}\">x</p></div></div></div>")))
            .IsEqualTo($"x:{blue}");

    // Each rule adds what the others say nothing of, a side of a border and a half of a font included.
    [Test]
    public async Task RulesOfOneElement_AddUp()
    {
        var html = Page(
            "p{border:3pt solid red;font:bold 30pt Arial;margin:10pt} .c{border-left:none;color:blue;margin-left:50pt}",
            "<p class=\"c\" style=\"font-style:italic;margin-top:0\">x</p>");
        await Assert.That(Looks(html)).IsEqualTo("x:Arial/30/0000FF/bi");
        await Assert.That(Lines(html)).IsEqualTo("x:50/10 0/10 x1");

        var borders = Paragraphs(html).Single().Properties.Borders!;
        await Assert.That(borders.Left.IsVisible).IsFalse();
        await Assert.That(borders.Right.ColorHex).IsEqualTo("FF0000");
    }

    // What a rule says of an element is inherited as what its own style does, and an element's own rules are over that.
    [Test]
    [Arguments("p{color:blue}", "<div style=\"color:red\"><p>x</p></div>")]
    [Arguments("div{color:blue}", "<div><p><b>x</b></p></div>")]
    [Arguments("div{color:red} b{color:blue}", "<div><p><b>x</b></p></div>")]
    [Arguments("ul{color:blue}", "<ul><li>x</li></ul>")]
    [Arguments("font{color:blue}", "<p><font color=\"red\">x</font></p>")]
    [Arguments("td{color:blue}", "<table><tr><td>x</td></tr></table>")]
    [Arguments("table.t td{color:blue} td{color:green}", "<table class=\"t\"><tr><td>x</td></tr></table>")]
    public async Task ARulesLook_IsInherited(string sheet, string body) =>
        await Assert.That(string.Join(' ', Paragraphs(Page(sheet, body)).Runs().Select(_ => _.Properties.ColorHex))).IsEqualTo(blue);

    [Test]
    [Arguments("@media print{p{color:green}} @media screen{p{color:green}} @media all{p{color:green}} p{color:blue}")]
    [Arguments("p{color:blue} @media print{h1{color:red} p{color:green}}")]
    [Arguments("@font-face{font-family:Foo;src:url(foo.ttf)} @charset \"utf-8\"; p{color:blue}")]
    [Arguments("@page WordSection1{size:612.0pt 792.0pt;margin:72.0pt} div.WordSection1{page:WordSection1} p{color:blue}")]
    [Arguments("@import url(\"a;b.css\"); @import 'c{.css'; p{color:blue}")]
    [Arguments("<!-- p{color:blue} -->")]
    [Arguments("/* p{color:red} */ p{color:blue /* don't { */} /* h1 */")]
    [Arguments("p{color:blue;font-size 30pt;}")]
    [Arguments("p{color:blue} } h1{color:green}")]
    [Arguments("h1{} p{content:\"a;b}\";color:blue}")]
    [Arguments("h1{content:\"\\n} p{color:blue}")]
    [Arguments("p{color:blue;h1{color:red;color:green}}")]
    // Word loses the whole page to a rule left open, which CSS ends with the sheet.
    [Arguments("p{color:blue")]
    public async Task WhatIsNoRule_IsLeft(string sheet) =>
        await Assert.That(Colours(Page(sheet.Replace("\\n", "\n"), "<p>x</p>"))).IsEqualTo($"x:{blue}");

    [Test]
    [Arguments("p{color:blue")]
    [Arguments("p")]
    [Arguments("@media print{")]
    [Arguments("@")]
    [Arguments("/*")]
    [Arguments("p{content:\"")]
    [Arguments("{}{}}}{")]
    [Arguments(",{color:blue}")]
    public async Task ASheetCutShort_IsReadAsFarAsItGoes(string sheet) =>
        await Assert.That(HtmlParser.Parse(Page(sheet, "<p>x</p>")).Paragraph().Runs.Text()).IsEqualTo("x");

    // Hidden by a class or by a rule of any other kind, an element is as gone as by its own style, which can show it
    // again. Word prints what is visibility:hidden.
    [Test]
    [Arguments(".c{display:none}", "<p>x</p><p class=\"c\">y</p><p>a<span class=\"c\">b</span></p><div class=\"c\"><p>q</p></div>", "x a")]
    [Arguments(".c{mso-hide:all}", "<p>x</p><p class=\"c\">y</p>", "x")]
    [Arguments(".c{visibility:hidden}", "<p>x</p><p class=\"c\">y</p>", "x y")]
    [Arguments(".c{display:none}", "<p>x</p><p class=\"c\" style=\"display:block\">y</p>", "x y")]
    [Arguments(".c{display:none} p.c{display:block}", "<p>x</p><p class=\"c\">y</p>", "x y")]
    [Arguments(".c{display:none !important}", "<p>x</p><p class=\"c\" style=\"display:block\">y</p>", "x")]
    [Arguments(".c{display:block !important}", "<p>x</p><p class=\"c\" style=\"display:none\">y</p>", "x y")]
    [Arguments(".c{color:red}", "<p>x</p><p style=\"display:none\">y</p>", "x")]
    [Arguments(".c{display:none}", "<table><tr class=\"c\"><td>a</td></tr><tr><td>b</td><td class=\"c\">c</td></tr></table><ul><li class=\"c\">x</li><li>y</li></ul>", "b y")]
    [Arguments("body{display:none}", "<p>x</p>", "x")]
    public async Task WhatARuleHides_IsNotShown(string sheet, string body, string expected) =>
        await Assert.That(string.Join(' ', Paragraphs(Page(sheet, body)).Select(_ => _.Runs.Text()))).IsEqualTo(expected);

    const string cells = "l<table><tr><td>c<p>p</p><table><tr><td>n</td></tr></table></td></tr></table>";

    // A rule of the body by its name reaches the text of every cell, which nothing else that is said around a table does.
    [Test]
    [Arguments("body{color:blue}", "", "l:0000FF c:0000FF p:0000FF n:0000FF")]
    [Arguments("body, td, p{color:blue}", "", "l:0000FF c:0000FF p:0000FF n:0000FF")]
    [Arguments("html{color:blue}", "", "l:0000FF c:C00000 p: n:C00000")]
    [Arguments("body.k{color:blue}", " class=\"k\"", "l:0000FF c:C00000 p: n:C00000")]
    [Arguments("#b{color:blue}", " id=\"b\"", "l:0000FF c:C00000 p: n:C00000")]
    [Arguments("", " style=\"color:blue\"", "l:0000FF c:C00000 p: n:C00000")]
    [Arguments("body{color:green}", " style=\"color:blue\"", "l:0000FF c:008000 p:008000 n:008000")]
    public async Task ARuleOfTheBody_ReachesTheCells(string sheet, string attributes, string expected)
    {
        var html = $"<html><head><style>{sheet}</style></head><body{attributes}>{cells}</body></html>";
        await Assert.That(string.Join(' ', Paragraphs(html).Runs().Select(_ => $"{_.Text}:{_.Properties.ColorHex}"))).IsEqualTo(expected);
    }

    [Test]
    public async Task ARuleOfTheBody_IsOfEveryPartOfTheLook()
    {
        await Assert.That(Looks(Page("body{font:bold 30pt Arial;text-decoration:underline}", cells)))
            .IsEqualTo("l:Arial/30/C00000/bu c:Arial/30/C00000/bu p:Arial/30/auto/bu n:Arial/30/C00000/bu");
        await Assert.That(Looks(Page("body{font-size:200%} p{font-size:150%} td{font-size:200%}", "l<p>x</p><table><tr><td>c<p>p</p></td></tr></table>")))
            .IsEqualTo("l:Calibri/24/C00000/ x:TNR/36/auto/ c:Calibri/48/C00000/ p:TNR/72/auto/");

        var centred = Paragraphs(Page("body{text-align:center;line-height:40pt;text-indent:10pt}", "<table><tr><td>c</td></tr></table>")).Single().Properties;
        await Assert.That(centred.Alignment).IsEqualTo(TextAlignment.Center);
        await Assert.That(centred.LineSpacingPoints).IsEqualTo(40);
        await Assert.That(centred.FirstLineIndentPoints).IsEqualTo(10);
    }

    // What a rule names by its type alone, as standing in something else, Word makes the document's Normal of.
    [Test]
    [Arguments(".a p{color:blue}", "<div class=\"a\"><p>x</p></div><p>y</p>", "x:Calibri/16/0000FF/ y:TNR/12/auto/", "x:0/0 0/14 x2 y:0/0 0/14 x1")]
    [Arguments("#i p{font-family:Arial;font-size:20pt;margin:10pt}", "<div id=\"i\"><p>x</p></div>", "x:Arial/20/C00000/", "x:10/10 10/10 x2")]
    [Arguments("body p{color:blue} html p{font-size:20pt}", "<p>x</p>", "x:Calibri/20/0000FF/", "x:0/0 0/14 x2")]
    [Arguments(".a h1{color:blue}", "<div class=\"a\"><h1>x</h1></div>", "x:Calibri/24/0000FF/b", "x:0/0 0/14 x2")]
    [Arguments(".a h1{color:blue} .b{font-size:30pt}", "<div class=\"a\"><h1 class=\"b\">x</h1></div>", "x:Calibri/30/0000FF/b", "x:0/0 0/14 x2")]
    [Arguments(".a p{color:blue} #b{font-size:30pt}", "<div class=\"a\"><p id=\"b\">x</p></div>", "x:Calibri/30/0000FF/", "x:0/0 0/14 x2")]
    [Arguments(".a p{text-align:left}", "<div class=\"a\" style=\"font:20pt Arial;color:green\"><p>x</p></div>", "x:Arial/20/008000/", "x:0/0 0/14 x2")]
    [Arguments("td p{color:blue}", "<table><tr><td>c<p>x</p></td></tr></table>", "c:Calibri/16/C00000/ x:Calibri/16/0000FF/", "c:0/0 0/14 x2 x:0/0 0/0 x2")]
    [Arguments("li p{color:blue}", "<ul><li><p>x</p></li><li>y<p>z</p></li></ul>", "x:Calibri/16/0000FF/ y:Calibri/16/C00000/ z:Calibri/16/0000FF/", "x:36/0 0/0 x1 y:36/0 0/14 x1 z:36/0 0/14 x2")]
    // One of its own class is a paragraph of HTML's still, and one that the rule is not of.
    [Arguments(".a p.b{color:blue}", "<div class=\"a\"><p class=\"b\">x</p></div>", "x:TNR/12/0000FF/", "x:0/0 0/14 x1")]
    [Arguments(".a p{color:blue} .b{font-size:30pt}", "<div class=\"a\"><p class=\"b\">x</p></div>", "x:TNR/30/0000FF/", "x:0/0 0/14 x1")]
    [Arguments("div div p{color:blue}", "<div><p>x</p></div>", "x:TNR/12/auto/", "x:0/0 0/14 x1")]
    [Arguments(".a span{color:blue}", "<div class=\"a\"><p>x<span>s</span></p></div>", "x:TNR/12/auto/ s:TNR/12/0000FF/", "xs:0/0 0/14 x1")]
    public async Task AParagraphNamedByWhatIsAroundIt_IsNormal(string sheet, string body, string looks, string lines)
    {
        await Assert.That(Looks(Page(sheet, body))).IsEqualTo(looks);
        await Assert.That(Lines(Page(sheet, body))).IsEqualTo(lines);
    }

    [Test]
    [Arguments("margin:0", "x:0/0 0/5 x2 y:0/0 0/5 x2")]
    [Arguments("margin:0 0 10pt 0", "x:0/0 0/10 x2 y:0/0 0/10 x2")]
    [Arguments("margin:3pt 0", "x:0/0 3/3 x2 y:0/0 3/3 x2")]
    public async Task ANormalsMarginOfNothing_LeavesItsSpace(string style, string expected) =>
        await Assert.That(Lines(Page($".a p{{{style}}}", "<div class=\"a\"><p>x</p><p>y</p></div>"))).IsEqualTo(expected);

    // HTML that goes into no document has no Normal to be set in.
    [Test]
    public async Task HtmlOnItsOwn_HasTheOneLook()
    {
        var paragraph = HtmlParser.Parse(Page("div p{margin:0;color:blue}", "<div><p>x</p></div>")).Paragraph();
        await Assert.That(paragraph.Runs[0].Properties.FontSizePoints).IsEqualTo(12);
        await Assert.That(paragraph.Properties.SpacingAfterPoints).IsEqualTo(0);
        await Assert.That(paragraph.Properties.LineSpacingMultiplier).IsEqualTo(1);
    }

    // What Word's own "Save as Web Page" writes at the top of a page.
    [Test]
    public async Task TheSheetWordWrites_IsRead()
    {
        const string sheet =
            """
            <!--
             /* Font Definitions */
             @font-face
             {font-family:"Cambria Math";
             panose-1:2 4 5 3 5 4 6 3 2 4;}
             /* Style Definitions */
             p.MsoNormal, li.MsoNormal, div.MsoNormal
             {margin-top:0cm;
             margin-right:0cm;
             margin-bottom:8.0pt;
             margin-left:0cm;
             line-height:107%;
             font-size:11.0pt;
             font-family:"Aptos",sans-serif;}
            a:link, span.MsoHyperlink
             {color:#467886;
             text-decoration:underline;}
            .MsoChpDefault
             {mso-style-type:export-only;}
             /* Page Definitions */
             @page WordSection1
             {size:595.3pt 841.9pt;
             margin:72.0pt 72.0pt 72.0pt 72.0pt;}
            div.WordSection1
             {page:WordSection1;}
             /* List Definitions */
             ol
             {margin-bottom:0cm;}
            -->
            """;
        var html = Page(sheet, "<div class=WordSection1><p class=MsoNormal>x <a href=\"http://a.b/\">y</a></p></div>");
        await Assert.That(Looks(html)).IsEqualTo("x :Aptos/11/auto/ y:Aptos/11/467886/u");
        await Assert.That(Paragraphs(html).Single().Properties.SpacingAfterPoints).IsEqualTo(8);
    }

    // Nothing a page links to is asked for, in a <link> or in a sheet.
    [Test]
    public async Task ALinkedSheet_IsNeverFetched()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        var address = $"http://127.0.0.1:{((IPEndPoint) listener.LocalEndpoint).Port}/s.css";
        var html =
            $"""
             <html><head><link rel="stylesheet" href="{address}"><style>
             @import url("{address}");
             @import "{address}";
             @font-face {"{"} font-family: Foo; src: url({address}) {"}"}
             p {"{"} color: blue; background: url({address}); font-family: Foo {"}"}
             </style></head><body><p>x</p></body></html>
             """;
        await Assert.That(Colours(html)).IsEqualTo($"x:{blue}");
        await Task.Delay(200);
        await Assert.That(listener.Pending()).IsFalse();
    }
}
