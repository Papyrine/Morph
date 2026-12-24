/// <summary>
/// A page's style sheets are resolved in one going through it, however long and however deep it is: four times the page
/// takes four times as much, where asking each rule of each element, or looking for what a selector names round every
/// element, makes it sixteen. What is counted is how often a rule is looked at for an element and what is allocated,
/// which are the same on any machine however busy.
/// </summary>
public class HtmlStyleScaleTests
{
    const int few = 250;
    const int many = 1000;

    const string sheet =
        """
        body { font-family: Arial; color: #333 }
        h2 { margin: 12pt 0 4pt; font-size: 14pt }
        .report .total, .report .note { font-weight: bold }
        .report p { margin: 0 0 6pt; line-height: 1.4 }
        .report table td { padding: 3pt 8pt; border: 1px solid #ccc }
        #main .odd td { background: #eee }
        div div .deep { color: blue }
        .gone { display: none }
        """;

    static string Page(string kind, int count) =>
        $"<html><head><style>{sheet}{Rules(kind, count)}</style></head><body id=\"main\"><div class=\"report\">{Body(kind, count)}</div></body></html>";

    static string Rules(string kind, int count) =>
        kind == "rules" ? string.Concat(Enumerable.Range(0, count).Select(_ => $".c{_} p {{ margin-left: {_ % 9}pt }}\n")) : "";

    static string Body(string kind, int count) =>
        kind switch
        {
            "paragraphs" => string.Concat(Enumerable.Range(0, count).Select(_ => $"<h2>Part {_}</h2><p>Text <b class=\"total\">{_}</b></p><p class=\"gone\">x</p>")),
            "rows" => $"<table>{string.Concat(Enumerable.Range(0, count).Select(_ => $"<tr class=\"{(_ % 2 == 0 ? "even" : "odd")}\"><td>{_}</td><td class=\"total\">{_}</td></tr>"))}</table>",
            "styles" => string.Concat(Enumerable.Range(0, count).Select(_ => $"<p class=\"note\" style=\"margin-left:{_}pt\">{_}</p>")),
            "rules" => string.Concat(Enumerable.Range(0, count).Select(_ => $"<div class=\"c{_}\"><p>{_}</p></div>")),
            // As deep again for every four of the page, and no deeper than a page is read.
            _ => string.Concat(Enumerable.Repeat($"{string.Concat(Enumerable.Repeat("<div>", 100))}<p class=\"deep\">x</p>{string.Concat(Enumerable.Repeat("</div>", 100))}", count / 50))
        };

    [Test]
    [Arguments("paragraphs")]
    [Arguments("rows")]
    [Arguments("styles")]
    [Arguments("rules")]
    [Arguments("deep")]
    public async Task ALongerPage_TakesAsMuchMore(string kind)
    {
        // What is made once for the process is made here.
        HtmlParser.Parse(Page(kind, 50));

        var less = Allocated(kind, few);
        var more = Allocated(kind, many);
        await Assert.That((double) more / less).IsLessThan(5)
            .Because($"{few} {kind} allocated {less:N0} bytes and {many} allocated {more:N0}");

        await Assert.That((double) Steps(Page(kind, many)) / Steps(Page(kind, few))).IsLessThan(5);
    }

    static long Allocated(string kind, int count)
    {
        var html = Page(kind, count);
        var before = GC.GetAllocatedBytesForCurrentThread();
        HtmlParser.Parse(html);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    static long Steps(string html) =>
        new HtmlStyles(new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html)).Steps;

    // Rules that are all of every element are the square of the page's length: past a number that no page comes near,
    // what is left of it is read without its sheets.
    [Test]
    public async Task APageMadeToBeSlow_IsReadToItsEnd()
    {
        var html = $"<style>{string.Concat(Enumerable.Repeat("p{color:red}", 40_000))}</style>{string.Concat(Enumerable.Repeat("<p>x", 40_000))}";
        var paragraphs = HtmlParser.Parse(html).Paragraphs().ToList();
        await Assert.That(paragraphs.Count).IsEqualTo(40_000);
        await Assert.That(paragraphs[0].Runs[0].Properties.ColorHex).IsEqualTo("FF0000");
        await Assert.That(paragraphs[^1].Runs[0].Properties.ColorHex).IsNull();
    }

    // Each paragraph has a rule more than the one it stands under, set among the others', so that every one of them has
    // styles no other has. What is kept of them had no end: a page of a megabyte came to a gigabyte.
    [Test]
    public async Task APageOfNoTwoStylesAlike_KeepsFewOfThem()
    {
        const int depth = 400;
        var rules = string.Concat(Enumerable.Range(0, depth).Select(_ => $".c{_ * 171 % depth} p{{color:red}}"));
        var html = $"<style>{rules}</style>{string.Concat(Enumerable.Range(0, depth).Select(_ => $"<div class=c{_}><p>x</p>"))}";
        var styles = new HtmlStyles(new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html));
        await Assert.That(styles.Steps).IsGreaterThan(depth * depth / 2);
        await Assert.That(styles.Merges).IsLessThanOrEqualTo(10_000);
    }

    // Elements in one another without end, which are gone through without going deeper on the stack.
    [Test]
    public async Task ADeepPage_IsGoneThrough()
    {
        var html = $"<style>i i b{{color:red}}</style>{string.Concat(Enumerable.Repeat("<i>", 100_000))}<b>x";
        var document = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
        var styles = new HtmlStyles(document);
        await Assert.That(styles.Of(document.QuerySelector("b")!)[HtmlProperty.Color]).IsEqualTo("FF0000");
    }
}
