using AngleSharp.Html.Dom;

namespace Morph;

/// <summary>
/// The pages Word and Outlook write, whose paragraphs name the style they were in: <c>&lt;p class=MsoNormal&gt;</c>.
/// </summary>
static class WordPage
{
    /// <summary>
    /// Makes such a paragraph loose text, which is set in the document's own Normal as one in that style is: neither
    /// a page's own look for the class nor the browser's serif is over it, whoever wrote the page. Its own
    /// <c>style</c> stays (probed over COM, Word 16, 2026-12-24, with the class given 20pt green Georgia and with
    /// nothing said of it).
    /// </summary>
    public static void TakeNormal(IHtmlDocument page)
    {
        foreach (var paragraph in page.QuerySelectorAll("p.MsoNormal"))
        {
            var line = page.CreateElement("div");
            foreach (var name in new[] {"style", "align", "dir"})
            {
                if (paragraph.GetAttribute(name) is { } value)
                {
                    line.SetAttribute(name, value);
                }
            }

            while (paragraph.FirstChild is { } child)
            {
                line.AppendChild(child);
            }

            paragraph.Replace(line);
        }
    }
}
