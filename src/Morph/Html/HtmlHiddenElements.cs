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

    public static void Remove(IElement body)
    {
        foreach (var element in body.QuerySelectorAll(neverShown))
        {
            element.Remove();
        }

        foreach (var element in body.QuerySelectorAll("[style]"))
        {
            if (IsHidden(element.GetAttribute("style")!))
            {
                element.Remove();
            }
        }
    }

    // Word hides text by either of these (mso-hide is its own, which mail puts beside display:none on the
    // preview line it opens with), and prints what is visibility:hidden.
    static bool IsHidden(string style)
    {
        if (!style.Contains("none", StringComparison.OrdinalIgnoreCase) &&
            !style.Contains("mso-hide", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var styles = HtmlParser.ParseStyleAttribute(style);
        return Says("display", "none") ||
               Says("mso-hide", "all");

        // A value may go on to !important.
        bool Says(string property, string value) =>
            styles.TryGetValue(property, out var said) &&
            said.StartsWith(value, StringComparison.OrdinalIgnoreCase);
    }
}
