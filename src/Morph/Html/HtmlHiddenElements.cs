/// <summary>
/// The elements of a page that are never shown, which are taken out of it before it is read, so that no reader
/// of an element's text has to know of them.
/// </summary>
static class HtmlHiddenElements
{
    // What the HTML standard's own style sheet hides (its "Hidden elements"), and an iframe, which shows
    // another page and never what it holds. noscript is not one: no script is run here, so what stands in
    // for it is shown.
    const string neverShown = "script, style, template, head, title, meta, link, base, param, datalist, noembed, noframes, iframe, [hidden]";

    public static void Remove(IElement body, HtmlStyles styles)
    {
        foreach (var element in body.QuerySelectorAll(neverShown))
        {
            element.Remove();
        }

        foreach (var element in body.QuerySelectorAll("[style]"))
        {
            if (styles.Of(element).IsHidden)
            {
                element.Remove();
            }
        }

        foreach (var element in styles.Hidden)
        {
            element.Remove();
        }
    }
}
